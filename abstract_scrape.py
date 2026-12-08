#!/usr/bin/env python3
"""
Springer Abstract Scraper (Upgraded for 1,000+ articles, CSV & Excel .xlsx)

Compatible with the original Gist CLI (and accepts both .csv and .xlsx!):
    python3 abstract_scrape.py SearchResults.csv output.csv
    python3 abstract_scrape.py SearchResults.xlsx output.xlsx
    python3 abstract_scrape.py SearchResults.xlsx output.csv --both

Key features:
1. Auto-uses local .venv so `python3 abstract_scrape.py ...` works without activating venv.
2. Reads BOTH `.csv` and `.xlsx` (auto-detecting Excel `.xlsx` ZIP magic bytes even if named `.csv`),
   and automatically repairs Excel single-column packed Springer CSVs, semicolon-split HTML entities
   (`&#xa0;`, `&amp;`), and MacRoman UTF-8 mojibake (`≈Å` -> `Ł`, `‚Äì` -> `–`, `√§` -> `ä`).
3. Multi-tier fetching built for 1,000+ articles:
   - Tier 1 (optional): Official Springer Nature Metadata API (`SPRINGER_API_KEY` / `--springer-api-key`).
   - Tier 2 (default): OpenAlex batch DOI pre-fetch (40 DOIs/request, no API key needed).
   - Tier 3: Modernized 2026 `link.springer.com` scraper (`#Abs1-content`, structured abstracts,
     LaTeX/MathML deduplication, chapters, books, protocols, and reference work entries).
4. Writes UTF-8-BOM `.csv` (so Excel opens accents & columns cleanly), `.xlsx`, or `--both`,
   with crash-safe row-by-row resume.
"""

from __future__ import annotations

import argparse
import csv
import html as html_lib
import os
import random
import re
import sys
import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple
from urllib.parse import quote, unquote

# Automatically switch into the project's .venv if invoked via system python3
_VENV_PYTHON = Path(__file__).resolve().parent / ".venv" / "bin" / "python"
if _VENV_PYTHON.exists() and Path(sys.executable).resolve() != _VENV_PYTHON.resolve():
    os.execv(str(_VENV_PYTHON), [str(_VENV_PYTHON), *sys.argv])

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
import requests
from bs4 import BeautifulSoup, NavigableString, Tag

NO_ABSTRACT_MARKER = "[NO ABSTRACT AVAILABLE]"
LEGACY_ERROR_MARKERS = {"ABSTRACT NOT FOUND ERROR"}

SPRINGER_NATIVE_HEADERS = [
    "Item Title",
    "Publication Title",
    "Book Series Title",
    "Journal Volume",
    "Journal Issue",
    "Item DOI",
    "Authors",
    "Publication Year",
    "URL",
    "Content Type",
]

URL_COLUMN_CANDIDATES = (
    "url",
    "link",
    "article url",
    "item url",
    "springer url",
    "doi link",
    "pdf link",
    "href",
)
DOI_COLUMN_CANDIDATES = (
    "item doi",
    "doi",
    "article doi",
    "digital object identifier",
)

DOI_REGEX = re.compile(r"(10\.\d{4,9}/[^\s\"'<>?#]+)", re.IGNORECASE)

DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/125.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}


class RateLimitBlockedError(RuntimeError):
    """Raised when Springer continues rate-limiting or gating requests after backoff retries."""


def normalize_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").replace("\xa0", " ")).strip()


def fix_macroman_mojibake(text: str) -> str:
    """Repair UTF-8 text that Excel on macOS mis-decoded as MacRoman (e.g., '≈Å' -> 'Ł', '‚Äì' -> '–')."""
    if not text or text.isascii():
        return text
    try:
        repaired = text.encode("mac_roman").decode("utf-8")
        return repaired
    except (UnicodeEncodeError, UnicodeDecodeError):
        return text


def clean_cell_text(text: str) -> str:
    if not text:
        return ""
    repaired = fix_macroman_mojibake(text)
    unescaped = html_lib.unescape(repaired)
    return normalize_whitespace(unescaped)


def extract_doi(raw_doi: str = "", raw_url: str = "") -> str:
    """Extract a clean lowercase DOI from either a DOI column or a Springer/DOI URL."""
    for candidate in (raw_doi, unquote(raw_url or "")):
        if not candidate:
            continue
        cleaned = candidate.strip()
        cleaned = re.sub(r"^https?://(?:dx\.)?doi\.org/", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"^doi:\s*", "", cleaned, flags=re.IGNORECASE)
        match = DOI_REGEX.search(cleaned)
        if match:
            return match.group(1).rstrip(".,;/)").lower()
    return ""


def normalize_target_url(raw_url: str, doi: str) -> str:
    """Normalize HTTP Springer/DOI links to HTTPS to avoid extra 301 redirect hops."""
    url = (raw_url or "").strip()
    if not url and doi:
        return f"https://doi.org/{doi}"
    if url.startswith("http://link.springer.com/"):
        url = "https://" + url[len("http://") :]
    elif url.startswith("http://dx.doi.org/") or url.startswith("http://doi.org/"):
        url = "https://doi.org/" + url.split("/", 3)[-1]
    elif url.startswith("link.springer.com/"):
        url = "https://" + url
    return url


# ---------------------------------------------------------------------------
# Input & Output Table I/O (.csv and .xlsx, including packed-Excel auto-repair)
# ---------------------------------------------------------------------------

def _is_xlsx_file(path: Path) -> bool:
    try:
        with open(path, "rb") as fh:
            return fh.read(4) == b"PK\x03\x04"
    except OSError:
        return False


def _unpack_packed_springer_lines(raw_lines: List[str]) -> Optional[Tuple[List[str], List[Dict[str, str]]]]:
    """
    Detect and repair Springer CSV exports that Excel packed into Column A (or split on ';'
    inside HTML entities like '&#xa0;' / '&amp;') and stripped outer quotes from Item Title.
    """
    if not raw_lines:
        return None
    first_clean = fix_macroman_mojibake(re.sub(r"[\r\n]+", " ", raw_lines[0])).strip()
    try:
        header_fields = [clean_cell_text(h) for h in next(csv.reader([first_clean]))]
    except csv.Error:
        return None

    if len(header_fields) < 5:
        return None

    ncols = len(header_fields)
    tail_count = ncols - 1
    rows: List[Dict[str, str]] = []

    for raw_line in raw_lines[1:]:
        line = fix_macroman_mojibake(re.sub(r"[\r\n]+", " ", raw_line)).strip()
        if not line:
            continue
        fields = next(csv.reader([line]))
        if len(fields) >= ncols:
            # Excel strips leading/trailing quotes on column 0 when packing a whole CSV row into cell A
            merged = [",".join(fields[:-tail_count])] + fields[-tail_count:]
        else:
            merged = fields + [""] * (ncols - len(fields))
        cleaned_vals = [clean_cell_text(v) for v in merged[:ncols]]
        row_dict = dict(zip(header_fields, cleaned_vals))
        if any(row_dict.values()):
            rows.append(row_dict)

    return header_fields, rows


def _read_xlsx_rows(path: Path) -> Tuple[List[str], List[Dict[str, str]]]:
    """Read an .xlsx workbook (handling both normal multi-column tables and Excel-packed CSV rows)."""
    with zipfile.ZipFile(path) as zf:
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        sst: List[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", ns):
                sst.append("".join(t.text or "" for t in si.findall(".//m:t", ns)))

        sheet_names = sorted(
            name for name in zf.namelist() if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
        )
        if not sheet_names:
            raise ValueError(f"No worksheet found in Excel file: {path}")

        sheet = ET.fromstring(zf.read(sheet_names[0]))
        xml_rows = sheet.findall(".//m:sheetData/m:row", ns)

    def col_to_idx(cell_ref: str) -> int:
        letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
        idx = 0
        for ch in letters:
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
        return max(idx - 1, 0)

    matrix: List[List[str]] = []
    for r in xml_rows:
        cells = r.findall("m:c", ns)
        if not cells:
            continue
        row_map: Dict[int, str] = {}
        max_col = 0
        for c in cells:
            c_idx = col_to_idx(c.attrib.get("r", "A1"))
            max_col = max(max_col, c_idx)
            c_type = c.attrib.get("t")
            v_el = c.find("m:v", ns)
            if v_el is not None and v_el.text is not None:
                val = sst[int(v_el.text)] if c_type == "s" else v_el.text
            else:
                t_el = c.find(".//m:t", ns)
                val = t_el.text if t_el is not None and t_el.text else ""
            row_map[c_idx] = val
        matrix.append([row_map.get(i, "") for i in range(max_col + 1)])

    if not matrix:
        return [], []

    # Check if row 0 is a packed CSV header inside cell A1 (e.g., "Item Title,Publication Title,...")
    first_cell = fix_macroman_mojibake(matrix[0][0]).strip() if matrix[0] else ""
    if "," in first_cell and sum(1 for x in matrix[0] if x.strip()) <= 2:
        joined_lines: List[str] = []
        for row_cells in matrix:
            # Trim trailing empty cells and rejoin semicolon-split HTML entities
            last_non_empty = len(row_cells)
            while last_non_empty > 0 and row_cells[last_non_empty - 1] == "":
                last_non_empty -= 1
            if last_non_empty > 0:
                joined_lines.append(";".join(row_cells[:last_non_empty]))
        unpacked = _unpack_packed_springer_lines(joined_lines)
        if unpacked is not None:
            return unpacked

    # Normal multi-column Excel sheet
    headers = [clean_cell_text(h) for h in matrix[0]]
    while headers and not headers[-1]:
        headers.pop()
    ncols = len(headers)
    out_rows: List[Dict[str, str]] = []
    for raw_r in matrix[1:]:
        padded = list(raw_r[:ncols]) + [""] * max(0, ncols - len(raw_r))
        cleaned = [clean_cell_text(x) for x in padded]
        if any(cleaned):
            out_rows.append(dict(zip(headers, cleaned)))
    return headers, out_rows


def read_input_table(path: Path) -> Tuple[List[str], List[Dict[str, str]]]:
    """Read .xlsx, .csv, or Zotero .ris (including Excel-packed CSV exports and MacRoman mojibake)."""
    if _is_xlsx_file(path):
        return _read_xlsx_rows(path)

    import convert_ris

    if convert_ris.is_ris_file(path):
        ris_text = path.read_text(encoding="utf-8-sig", errors="replace")
        return convert_ris.ris_text_to_table(ris_text)

    raw_bytes = path.read_bytes()
    text: Optional[str] = None
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    lines = [ln for ln in text.splitlines() if ln.strip()]
    if not lines:
        return [], []

    sample = "\n".join(lines[:15])
    delimiter = ","
    try:
        sniffed = csv.Sniffer().sniff(sample, delimiters=",;\t")
        delimiter = sniffed.delimiter
    except csv.Error:
        pass

    reader = csv.DictReader(lines, delimiter=delimiter)
    raw_fields = [f.strip() for f in (reader.fieldnames or []) if f is not None]

    # Check if Excel exported a CSV where column 0 contains the entire comma-separated header
    if raw_fields and "," in raw_fields[0] and sum(1 for f in raw_fields if f) <= 2:
        rejoined: List[str] = []
        for row_cells in csv.reader(lines, delimiter=delimiter):
            last_non_empty = len(row_cells)
            while last_non_empty > 0 and row_cells[last_non_empty - 1] == "":
                last_non_empty -= 1
            if last_non_empty > 0:
                rejoined.append(";".join(row_cells[:last_non_empty]))
        unpacked = _unpack_packed_springer_lines(rejoined)
        if unpacked is not None:
            return unpacked

    fieldnames = [clean_cell_text(f) for f in raw_fields]
    rows: List[Dict[str, str]] = []
    for raw_row in reader:
        clean_row = {
            clean_cell_text(k): clean_cell_text(v if v is not None else "")
            for k, v in raw_row.items()
            if k is not None and clean_cell_text(k)
        }
        if any(clean_row.values()):
            rows.append(clean_row)
    return fieldnames, rows


def write_xlsx_table(path: Path, fieldnames: List[str], rows: List[Dict[str, str]]) -> None:
    """Write a clean, formatted Excel .xlsx workbook."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Springer Abstracts"

    ws.append(fieldnames)
    header_font = Font(bold=True)
    for col_idx in range(1, len(fieldnames) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font

    # Strip any illegal XML control chars before writing to openpyxl
    illegal_xml_re = re.compile(r"[\x00-\x08\x0b-\x0c\x0e-\x1f]")
    for r in rows:
        ws.append([illegal_xml_re.sub("", r.get(f, "") or "") for f in fieldnames])

    ws.freeze_panes = "A2"
    for col_idx, fname in enumerate(fieldnames, 1):
        col_letter = get_column_letter(col_idx)
        fl = fname.lower()
        if "abstract" in fl:
            ws.column_dimensions[col_letter].width = 75
        elif "title" in fl:
            ws.column_dimensions[col_letter].width = 45
        elif "url" in fl or "link" in fl or "author" in fl:
            ws.column_dimensions[col_letter].width = 35
        elif "doi" in fl:
            ws.column_dimensions[col_letter].width = 28
        else:
            ws.column_dimensions[col_letter].width = 16

    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(fieldnames)):
        for c in row_cells:
            c.alignment = Alignment(vertical="top", wrap_text=False)

    tmp_xlsx = path.with_suffix(".tmp.xlsx")
    wb.save(tmp_xlsx)
    os.replace(tmp_xlsx, path)


def find_column(fieldnames: Iterable[str], candidates: Tuple[str, ...], explicit: Optional[str] = None) -> Optional[str]:
    fields = list(fieldnames)
    if explicit:
        for f in fields:
            if f == explicit or f.lower() == explicit.lower():
                return f
        raise ValueError(f"Column '{explicit}' not found in headers: {fields}")
    lower_map = {f.lower(): f for f in fields}
    for cand in candidates:
        if cand in lower_map:
            return lower_map[cand]
    return None


def build_output_schema(
    in_fields: List[str],
    gist_columns: bool = False,
) -> Tuple[List[str], str]:
    """Determine output fieldnames and the abstract column name."""
    if gist_columns:
        return ["title", "author", "abstract", "year", "publication", "link"], "abstract"

    lower_map = {f.lower(): f for f in in_fields}
    if "abstract" in lower_map:
        return list(in_fields), lower_map["abstract"]

    is_lowercase_schema = all(f == f.lower() for f in in_fields if f)
    abs_col = "abstract" if is_lowercase_schema else "Abstract"

    out_fields = list(in_fields)
    if "author" in lower_map and is_lowercase_schema:
        idx = out_fields.index(lower_map["author"]) + 1
        out_fields.insert(idx, abs_col)
    else:
        out_fields.append(abs_col)
    return out_fields, abs_col


def map_row_to_gist(row: Dict[str, str], abstract_text: str) -> Dict[str, str]:
    def pick(*names: str) -> str:
        lower = {k.lower(): v for k, v in row.items()}
        for n in names:
            if n in lower and lower[n]:
                return lower[n]
        return ""

    doi = extract_doi(pick("item doi", "doi"), pick("url", "link"))
    link = pick("link", "url") or (f"https://doi.org/{doi}" if doi else "")
    return {
        "title": pick("title", "item title"),
        "author": pick("author", "authors"),
        "abstract": abstract_text,
        "year": pick("year", "publication year"),
        "publication": pick("publication", "publication title", "book series title"),
        "link": link,
    }


def is_completed_abstract(value: str, retry_missing: bool = False) -> bool:
    val = (value or "").strip()
    if not val:
        return False
    if val in LEGACY_ERROR_MARKERS or val.startswith("[ERROR:"):
        return False
    if val == NO_ABSTRACT_MARKER:
        return not retry_missing
    return True


# ---------------------------------------------------------------------------
# Tier 1: Optional Official Springer Nature Meta v2 API
# ---------------------------------------------------------------------------

def _parse_springer_api_abstract(raw_abs: object) -> str:
    if isinstance(raw_abs, str):
        return normalize_whitespace(re.sub(r"^Abstract\s*:?\s*", "", raw_abs, flags=re.IGNORECASE))
    if isinstance(raw_abs, dict):
        parts: List[str] = []
        p_val = raw_abs.get("p")
        if isinstance(p_val, list):
            parts.extend(str(x) for x in p_val if x)
        elif isinstance(p_val, str):
            parts.append(p_val)
        return normalize_whitespace(" ".join(parts))
    return ""


def prefetch_springer_api(dois: List[str], api_key: str, timeout: float = 20.0) -> Dict[str, str]:
    unique_dois = sorted({d for d in dois if d})
    if not unique_dois or not api_key:
        return {}

    found: Dict[str, str] = {}
    batch_size = 20
    session = requests.Session()
    print(f"[Tier 1] Querying Springer Nature Metadata API for {len(unique_dois)} unique DOIs...")

    for i in range(0, len(unique_dois), batch_size):
        chunk = unique_dois[i : i + batch_size]
        query = " OR ".join(f'doi:"{d}"' for d in chunk)
        try:
            resp = session.get(
                "https://api.springernature.com/meta/v2/json",
                params={"q": query, "p": len(chunk) + 5, "api_key": api_key},
                timeout=timeout,
            )
            if resp.status_code in (401, 403, 429):
                print(f"  [Springer API] HTTP {resp.status_code} - falling back to OpenAlex / web.")
                break
            resp.raise_for_status()
            payload = resp.json()
            for rec in payload.get("records", []) or []:
                rec_doi = (rec.get("doi") or "").strip().lower()
                if not rec_doi and rec.get("identifier"):
                    rec_doi = extract_doi(str(rec.get("identifier")))
                abs_text = _parse_springer_api_abstract(rec.get("abstract"))
                if rec_doi and len(abs_text) >= 40:
                    found[rec_doi] = abs_text
        except Exception as exc:
            print(f"  [Springer API] Warning on batch {i // batch_size + 1}: {exc}")
            break
        time.sleep(0.25)

    print(f"[Tier 1] Resolved {len(found)}/{len(unique_dois)} abstracts via Springer Nature API.")
    return found


# ---------------------------------------------------------------------------
# Tier 2: OpenAlex Batch DOI Pre-Fetch (No API Key Required)
# ---------------------------------------------------------------------------

def reconstruct_openalex_abstract(inverted_index: Optional[Dict[str, List[int]]]) -> str:
    if not inverted_index or not isinstance(inverted_index, dict):
        return ""
    positions: Dict[int, str] = {}
    for token, pos_list in inverted_index.items():
        if not isinstance(pos_list, list):
            continue
        for pos in pos_list:
            if isinstance(pos, int):
                positions[pos] = token
    if not positions:
        return ""
    text = " ".join(positions[idx] for idx in sorted(positions))
    text = normalize_whitespace(text)
    text = re.sub(r"^Abstract\s+(?=[A-Z])", "", text)
    return text


def prefetch_openalex(dois: List[str], timeout: float = 20.0) -> Dict[str, str]:
    unique_dois = sorted({d for d in dois if d})
    if not unique_dois:
        return {}

    found: Dict[str, str] = {}
    batch_size = 40
    session = requests.Session()
    session.headers.update({"User-Agent": "SpringerAbstractScraper/2.0 (Academic Literature Review)"})
    print(f"[Tier 2] Pre-fetching indexed abstracts from OpenAlex for {len(unique_dois)} DOIs...")

    for i in range(0, len(unique_dois), batch_size):
        chunk = unique_dois[i : i + batch_size]
        doi_filter = "|".join(quote(d, safe="/:") for d in chunk)
        url = (
            f"https://api.openalex.org/works?per-page=50"
            f"&select=doi,abstract_inverted_index&filter=doi:{doi_filter}"
        )
        try:
            resp = session.get(url, timeout=timeout)
            if resp.status_code == 429:
                time.sleep(2.0)
                resp = session.get(url, timeout=timeout)
            if not resp.ok:
                continue
            results = resp.json().get("results", []) or []
            for work in results:
                w_doi = extract_doi(work.get("doi") or "")
                text = reconstruct_openalex_abstract(work.get("abstract_inverted_index"))
                if w_doi and len(text) >= 80 and not text.endswith(("...", "…")):
                    found[w_doi] = text
        except Exception as exc:
            print(f"  [OpenAlex] Warning on batch {i // batch_size + 1}: {exc}")
        time.sleep(0.12)

    print(f"[Tier 2] Resolved {len(found)}/{len(unique_dois)} abstracts via OpenAlex batch lookup.")
    return found


# ---------------------------------------------------------------------------
# Tier 3: Modernized 2026 Springer Nature Link HTML Parser & Polite Fetcher
# ---------------------------------------------------------------------------

def _extract_clean_text_from_container(container: Tag) -> str:
    soup_copy = BeautifulSoup(str(container), "html.parser")
    root = soup_copy.find() or soup_copy

    for h2 in root.find_all(["h1", "h2"]):
        heading_txt = normalize_whitespace(h2.get_text(" ", strip=True)).lower()
        if heading_txt in ("abstract", "summary", "about this book", "zusammenfassung", "résumé"):
            h2.decompose()

    for eq in root.select(".c-article-equation, .InlineEquation, span.mathjax-tex"):
        tex = eq.find("script", attrs={"type": re.compile(r"math/tex", re.I)})
        if tex and tex.string:
            for m in eq.find_all("math"):
                m.decompose()
            tex.replace_with(NavigableString(f" {tex.string.strip()} "))
    for math_tag in root.find_all("math"):
        parent = math_tag.parent
        if parent and parent.select_one(".mathjax-tex"):
            math_tag.decompose()

    segments: List[str] = []
    block_tags = ("h3", "h4", "p", "div", "ul", "ol", "dl")
    pending_heading: Optional[str] = None
    inline_buffer: List[str] = []

    def flush_inline_buffer() -> None:
        nonlocal pending_heading
        if not inline_buffer:
            return
        body_text = normalize_whitespace(" ".join(inline_buffer))
        inline_buffer.clear()
        if not body_text:
            return
        if pending_heading:
            segments.append(f"{pending_heading}: {body_text}")
            pending_heading = None
        else:
            segments.append(body_text)

    for child in root.children:
        if isinstance(child, Tag) and child.name in block_tags:
            flush_inline_buffer()
            if child.name in ("h3", "h4"):
                h_text = normalize_whitespace(child.get_text(" ", strip=True)).rstrip(":")
                if h_text:
                    pending_heading = h_text
            else:
                body_text = normalize_whitespace(child.get_text(" ", strip=True))
                if not body_text:
                    continue
                if pending_heading:
                    segments.append(f"{pending_heading}: {body_text}")
                    pending_heading = None
                else:
                    segments.append(body_text)
        elif isinstance(child, NavigableString):
            txt = normalize_whitespace(str(child))
            if txt:
                inline_buffer.append(txt)
        elif isinstance(child, Tag):
            txt = normalize_whitespace(child.get_text(" ", strip=True))
            if txt:
                inline_buffer.append(txt)

    flush_inline_buffer()
    if pending_heading:
        segments.append(pending_heading)

    if not segments:
        return normalize_whitespace(root.get_text(" ", strip=True))

    return normalize_whitespace(" ".join(segments))


def parse_springer_html(html: str) -> Tuple[str, str]:
    try:
        soup = BeautifulSoup(html, "html5lib")
    except Exception:
        soup = BeautifulSoup(html, "html.parser")

    candidates: List[Tag] = []
    en_section = soup.select_one('section[data-title="Abstract"][lang="en"] .c-article-section__content')
    if en_section:
        candidates.append(en_section)

    for selector in (
        "#Abs1-content",
        'section[data-title="Abstract"] .c-article-section__content',
        'section[aria-labelledby^="Abs"] .c-article-section__content',
        'div[id^="Abs"][id$="-content"]',
        "section#Abs1",
        "section.Abstract",
        "div.Abstract",
        "#Ab1-content",
        "section#Ab1",
    ):
        el = soup.select_one(selector)
        if el and el not in candidates:
            candidates.append(el)

    about_heading = soup.find(id="about-this-book")
    if about_heading:
        book_div = about_heading.find_next_sibling("div", class_=re.compile(r"c-book-section"))
        if book_div:
            candidates.append(book_div)
    book_section = soup.select_one('section[data-title="About this book"], #book-description')
    if book_section and book_section not in candidates:
        candidates.append(book_section)

    for cand in candidates:
        text = _extract_clean_text_from_container(cand)
        if text:
            return "ok", text

    for meta_name in ("citation_abstract", "dc.description", "DC.Description"):
        meta = soup.find("meta", attrs={"name": meta_name})
        if meta and meta.get("content"):
            m_text = normalize_whitespace(BeautifulSoup(meta["content"], "html.parser").get_text(" "))
            if len(m_text) >= 80 and not m_text.endswith(("...", "…")):
                return "ok", m_text

    is_authentic_springer_page = bool(
        soup.find("meta", attrs={"name": re.compile(r"^(citation_title|dc\.title|citation_doi)$", re.I)})
        or soup.select_one(
            "h1.c-article-title, .c-article-header, [data-test='book-title'], "
            "article.c-article-body, .MainTitleSection"
        )
    )
    if is_authentic_springer_page:
        return "no_abstract", NO_ABSTRACT_MARKER

    return "blocked", ""


def fetch_abstract_from_web(
    session: requests.Session,
    url: str,
    timeout: float = 20.0,
    max_retries: int = 3,
) -> Tuple[str, str]:
    backoff_schedule = [20.0, 45.0, 90.0]

    for attempt in range(max_retries + 1):
        try:
            resp = session.get(url, timeout=timeout, allow_redirects=True)
        except requests.RequestException as exc:
            if attempt < max_retries:
                wait_s = min(10.0 * (attempt + 1), 30.0)
                print(f"    Network error ({exc}); retrying in {wait_s:.0f}s...")
                time.sleep(wait_s)
                continue
            return "error", f"[ERROR: Network failure - {type(exc).__name__}]"

        if resp.status_code == 404:
            return "error", "[ERROR: HTTP 404 Not Found]"

        if resp.status_code in (429, 403, 503):
            if attempt < max_retries:
                retry_after = resp.headers.get("Retry-After")
                if retry_after and retry_after.isdigit():
                    wait_s = max(float(retry_after), 15.0)
                else:
                    wait_s = backoff_schedule[min(attempt, len(backoff_schedule) - 1)]
                print(
                    f"    HTTP {resp.status_code} from server (attempt {attempt + 1}/{max_retries}); "
                    f"cooling down for {wait_s:.0f}s..."
                )
                time.sleep(wait_s)
                continue
            raise RateLimitBlockedError(
                f"Server returned HTTP {resp.status_code} after {max_retries} cooldown retries."
            )

        if resp.status_code >= 500:
            if attempt < max_retries:
                wait_s = 10.0 * (attempt + 1)
                print(f"    Server error HTTP {resp.status_code}; retrying in {wait_s:.0f}s...")
                time.sleep(wait_s)
                continue
            return "error", f"[ERROR: HTTP {resp.status_code}]"

        html = resp.content.decode(resp.encoding or "utf-8", errors="replace")
        status, abstract_text = parse_springer_html(html)

        if status in ("ok", "no_abstract"):
            return status, abstract_text

        if attempt < max_retries:
            wait_s = backoff_schedule[min(attempt, len(backoff_schedule) - 1)]
            print(
                f"    Rate-limit / non-article response detected (attempt {attempt + 1}/{max_retries}); "
                f"cooling down for {wait_s:.0f}s..."
            )
            time.sleep(wait_s)
            continue

        raise RateLimitBlockedError(
            "Springer returned a rate-limit or verification page instead of article HTML."
        )

    raise RateLimitBlockedError("Exhausted retries due to rate limiting.")


def get_abstract(url: str) -> str:
    with requests.Session() as session:
        session.headers.update(DEFAULT_HEADERS)
        status, text = fetch_abstract_from_web(session, normalize_target_url(url, extract_doi("", url)))
        if status == "ok":
            return text
        if status == "no_abstract":
            return NO_ABSTRACT_MARKER
        raise RuntimeError(text or "Failed to extract abstract")


# ---------------------------------------------------------------------------
# Main CLI & Crash-Safe Resume Runner
# ---------------------------------------------------------------------------

def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Fetch abstracts & convert between Springer CSV, Excel (.xlsx), and Zotero RIS (.ris)."
    )
    parser.add_argument("infile", help="Path to input .csv, .xlsx, or .ris file")
    parser.add_argument("outfile", help="Path where output .csv, .xlsx, or .ris file will be saved")
    parser.add_argument(
        "--both",
        action="store_true",
        help="Save BOTH .csv and .xlsx outputs side-by-side",
    )
    parser.add_argument(
        "--ris",
        action="store_true",
        help="Also export a Zotero-ready .ris file side-by-side",
    )
    parser.add_argument(
        "--all-formats",
        action="store_true",
        help="Export .csv, .xlsx, AND Zotero .ris side-by-side",
    )
    parser.add_argument(
        "--convert-only",
        action="store_true",
        help="Convert between .csv / .xlsx / .ris without fetching new abstracts from the web",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=1.5,
        help="Polite base delay in seconds between direct link.springer.com requests (default: 1.5)",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=45,
        help="Take a short breather every N direct Springer requests (default: 45)",
    )
    parser.add_argument(
        "--batch-pause",
        type=float,
        default=12.0,
        help="Seconds to pause after every --batch-size direct Springer requests (default: 12.0)",
    )
    parser.add_argument(
        "--max-retries",
        type=int,
        default=3,
        help="Cooldown retry attempts on HTTP 429/503 rate limits before pausing safely (default: 3)",
    )
    parser.add_argument(
        "--springer-api-key",
        default=os.environ.get("SPRINGER_API_KEY", ""),
        help="Optional free Springer Nature API key (or set SPRINGER_API_KEY env var)",
    )
    parser.add_argument(
        "--no-openalex",
        action="store_true",
        help="Disable OpenAlex batch DOI pre-fetch and fetch solely from Springer",
    )
    parser.add_argument(
        "--gist-columns",
        action="store_true",
        help="Output strictly the 6 columns from the original Gist (title,author,abstract,year,publication,link)",
    )
    parser.add_argument(
        "--retry-missing",
        action="store_true",
        help=f"Re-check rows previously marked {NO_ABSTRACT_MARKER}",
    )
    parser.add_argument("--url-col", default=None, help="Explicit column name containing article URLs")
    parser.add_argument("--doi-col", default=None, help="Explicit column name containing article DOIs")
    return parser


def main() -> int:
    args = build_arg_parser().parse_args()
    in_path = Path(args.infile).expanduser().resolve()
    out_path = Path(args.outfile).expanduser().resolve()

    if not in_path.exists():
        print(f"Error: Input file not found: {in_path}", file=sys.stderr)
        return 1
    if in_path == out_path:
        print("Error: Input file and output file must be different paths.", file=sys.stderr)
        return 1

    import convert_ris

    out_ext = out_path.suffix.lower()
    wants_xlsx_primary = out_ext == ".xlsx"
    wants_ris_primary = out_ext == ".ris"

    csv_out_path = out_path.with_suffix(".csv") if (wants_xlsx_primary or wants_ris_primary) else out_path
    xlsx_out_path: Optional[Path] = (
        out_path
        if wants_xlsx_primary
        else (out_path.with_suffix(".xlsx") if (args.both or args.all_formats) else None)
    )
    ris_out_path: Optional[Path] = (
        out_path
        if wants_ris_primary
        else (out_path.with_suffix(".ris") if (args.ris or args.all_formats) else None)
    )
    keep_csv = (not wants_xlsx_primary and not wants_ris_primary) or args.both or args.all_formats

    in_fields, in_rows = read_input_table(in_path)
    total = len(in_rows)
    if total == 0:
        print(f"Error: No data rows found in {in_path}", file=sys.stderr)
        return 1

    if args.convert_only:
        saved_conv: List[str] = []
        if keep_csv:
            convert_ris.write_csv_file(csv_out_path, in_fields, in_rows)
            saved_conv.append(str(csv_out_path))
        if xlsx_out_path:
            write_xlsx_table(xlsx_out_path, in_fields, in_rows)
            saved_conv.append(str(xlsx_out_path))
        if ris_out_path:
            convert_ris.write_ris_file(ris_out_path, in_rows)
            saved_conv.append(str(ris_out_path))
        print(f"Converted {total} records ({len(in_fields)} fields) -> {', '.join(saved_conv)}")
        return 0

    url_col = find_column(in_fields, URL_COLUMN_CANDIDATES, args.url_col)
    doi_col = find_column(in_fields, DOI_COLUMN_CANDIDATES, args.doi_col)
    if not url_col and not doi_col:
        print(
            f"Error: Could not find a URL or DOI column in {in_fields}.\n"
            f"Pass --url-col <COLUMN> or --doi-col <COLUMN>.",
            file=sys.stderr,
        )
        return 1

    out_fields, abs_col = build_output_schema(in_fields, gist_columns=args.gist_columns)

    # Load any existing progress from CSV checkpoint, XLSX, or RIS output
    existing_abstracts: Dict[int, str] = {}
    resume_candidate: Optional[Path] = None
    for cand in (csv_out_path, xlsx_out_path, ris_out_path):
        if cand and cand.exists() and cand.stat().st_size > 0:
            resume_candidate = cand
            break
    if resume_candidate and resume_candidate.stat().st_size > 0:
        try:
            existing_fields, existing_rows = read_input_table(resume_candidate)
            ex_abs_col = find_column(existing_fields, ("abstract",), abs_col) or "Abstract"
            for idx, ex_row in enumerate(existing_rows):
                if idx >= total:
                    break
                val = ex_row.get(ex_abs_col, "")
                if is_completed_abstract(val, retry_missing=args.retry_missing):
                    existing_abstracts[idx] = val
            if existing_abstracts:
                print(
                    f"[Resume] Found {len(existing_abstracts)}/{total} already-completed rows in {resume_candidate.name}."
                )
        except Exception as exc:
            print(f"[Resume] Warning reading existing {resume_candidate.name} ({exc}); starting fresh.")

    row_targets: List[Tuple[str, str]] = []
    pending_dois: List[str] = []
    for idx, row in enumerate(in_rows):
        raw_url = row.get(url_col, "") if url_col else ""
        raw_doi = row.get(doi_col, "") if doi_col else ""
        doi = extract_doi(raw_doi, raw_url)
        norm_url = normalize_target_url(raw_url, doi)
        row_targets.append((norm_url, doi))
        if idx not in existing_abstracts and doi:
            pending_dois.append(doi)

    def format_output_row(idx: int, abstract_value: str) -> Dict[str, str]:
        src_row = in_rows[idx]
        if args.gist_columns:
            return map_row_to_gist(src_row, abstract_value)
        out_row = {f: src_row.get(f, "") for f in out_fields if f != abs_col}
        out_row[abs_col] = abstract_value
        return out_row

    def sync_companion_outputs() -> None:
        if not csv_out_path.exists():
            return
        _, current_rows = read_input_table(csv_out_path)
        if xlsx_out_path:
            write_xlsx_table(xlsx_out_path, out_fields, current_rows)
        if ris_out_path:
            convert_ris.write_ris_file(ris_out_path, current_rows)

    if len(existing_abstracts) == total:
        if (xlsx_out_path and not xlsx_out_path.exists()) or (ris_out_path and not ris_out_path.exists()):
            # Materialize missing companion formats from existing resume_candidate
            all_rows = [format_output_row(i, existing_abstracts[i]) for i in range(total)]
            if xlsx_out_path and not xlsx_out_path.exists():
                write_xlsx_table(xlsx_out_path, out_fields, all_rows)
            if ris_out_path and not ris_out_path.exists():
                convert_ris.write_ris_file(ris_out_path, all_rows)
        print(f"All {total} rows are already processed!")
        return 0

    api_cache: Dict[str, str] = {}
    if args.springer_api_key:
        api_cache.update(prefetch_springer_api(pending_dois, args.springer_api_key))

    if not args.no_openalex:
        remaining_for_oa = [d for d in pending_dois if d not in api_cache]
        oa_results = prefetch_openalex(remaining_for_oa)
        for k, v in oa_results.items():
            api_cache.setdefault(k, v)

    web_session = requests.Session()
    web_session.headers.update(DEFAULT_HEADERS)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_prefix_rows: List[Dict[str, str]] = []
    first_pending_idx = 0
    while first_pending_idx < total and first_pending_idx in existing_abstracts:
        tmp_prefix_rows.append(format_output_row(first_pending_idx, existing_abstracts[first_pending_idx]))
        first_pending_idx += 1

    # Write CSV with UTF-8 BOM (utf-8-sig) so Excel on Mac/Windows opens accents & columns properly
    temp_init = csv_out_path.with_suffix(csv_out_path.suffix + ".part")
    with open(temp_init, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=out_fields)
        writer.writeheader()
        for r in tmp_prefix_rows:
            writer.writerow(r)
    os.replace(temp_init, csv_out_path)

    stats = {"cached_resume": len(existing_abstracts), "api_or_openalex": 0, "springer_web": 0, "no_abstract": 0, "errors": 0}
    error_rows: List[int] = []
    web_requests_since_pause = 0
    start_time = time.time()

    try:
        with open(csv_out_path, "a", newline="", encoding="utf-8") as outfile:
            writer = csv.DictWriter(outfile, fieldnames=out_fields)

            for idx in range(first_pending_idx, total):
                row_num = idx + 1
                if idx in existing_abstracts:
                    writer.writerow(format_output_row(idx, existing_abstracts[idx]))
                    outfile.flush()
                    continue

                url, doi = row_targets[idx]
                if not url:
                    abstract_val = "[ERROR: Missing URL and DOI]"
                    stats["errors"] += 1
                    error_rows.append(row_num)
                    writer.writerow(format_output_row(idx, abstract_val))
                    outfile.flush()
                    print(f"[{row_num}/{total}] Missing URL/DOI -> skipped")
                    continue

                if doi and doi in api_cache:
                    abstract_val = api_cache[doi]
                    stats["api_or_openalex"] += 1
                    writer.writerow(format_output_row(idx, abstract_val))
                    outfile.flush()
                    if row_num % 100 == 0 or row_num == total:
                        print(f"[{row_num}/{total}] Progress update (batch API cache hit)")
                    continue

                if web_requests_since_pause > 0 and args.batch_size > 0 and web_requests_since_pause % args.batch_size == 0:
                    print(
                        f"  [Cooldown] Completed {web_requests_since_pause} direct Springer requests; "
                        f"pausing {args.batch_pause:.0f}s to stay under Springer rate limits..."
                    )
                    time.sleep(args.batch_pause)

                if web_requests_since_pause > 0 and args.delay > 0:
                    jitter = random.uniform(0.85, 1.2)
                    time.sleep(args.delay * jitter)

                status, abstract_val = fetch_abstract_from_web(
                    web_session,
                    url,
                    max_retries=args.max_retries,
                )
                web_requests_since_pause += 1

                if status == "ok":
                    stats["springer_web"] += 1
                    source_note = "Springer web"
                elif status == "no_abstract":
                    stats["no_abstract"] += 1
                    source_note = "No abstract on article page"
                else:
                    stats["errors"] += 1
                    error_rows.append(row_num)
                    source_note = abstract_val

                writer.writerow(format_output_row(idx, abstract_val))
                outfile.flush()

                elapsed = max(time.time() - start_time, 0.1)
                done_this_run = (idx - first_pending_idx) + 1
                remaining = total - (idx + 1)
                eta_min = (elapsed / done_this_run) * remaining / 60.0
                print(f"[{row_num}/{total}] {source_note} ({doi or url}) | ETA: {eta_min:.1f}m")

    except RateLimitBlockedError as exc:
        sync_companion_outputs()
        completed_now = count_output_rows(csv_out_path)
        print(
            f"\n[Paused Safely - Rate Limit] {exc}\n"
            f"Saved {completed_now}/{total} completed rows cleanly.\n"
            f"Wait 5-10 minutes (or set SPRINGER_API_KEY) and run the exact same command to resume!"
        )
        return 2
    except KeyboardInterrupt:
        sync_companion_outputs()
        completed_now = count_output_rows(csv_out_path)
        print(
            f"\n[Interrupted] Saved {completed_now}/{total} completed rows cleanly.\n"
            f"Re-run the exact same command anytime to resume from row {completed_now + 1}."
        )
        return 130

    sync_companion_outputs()
    if not keep_csv and csv_out_path.exists() and (
        (xlsx_out_path and xlsx_out_path.exists()) or (ris_out_path and ris_out_path.exists())
    ):
        csv_out_path.unlink()

    saved_targets = []
    if keep_csv and csv_out_path.exists():
        saved_targets.append(str(csv_out_path))
    if xlsx_out_path and xlsx_out_path.exists():
        saved_targets.append(str(xlsx_out_path))
    if ris_out_path and ris_out_path.exists():
        saved_targets.append(str(ris_out_path))

    print(
        f"\nDone! Processed {total}/{total} rows -> {', '.join(saved_targets)}\n"
        f"  - Pre-existing (resumed): {stats['cached_resume']}\n"
        f"  - Batch API (OpenAlex / Springer API): {stats['api_or_openalex']}\n"
        f"  - Direct Springer web scrape: {stats['springer_web']}\n"
        f"  - Pages without an abstract: {stats['no_abstract']}\n"
        f"  - Fetch errors: {stats['errors']}"
        + (f" (rows: {error_rows})" if error_rows else "")
    )
    return 0


def count_output_rows(path: Path) -> int:
    if not path.exists():
        return 0
    _, rows = read_input_table(path)
    return len(rows)


if __name__ == "__main__":
    sys.exit(main())
