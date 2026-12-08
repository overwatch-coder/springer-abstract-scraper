#!/usr/bin/env python3
"""
Bi-directional Zotero RIS <-> CSV / Excel (.xlsx) Converter

Supports lossless field preservation across:
  - CSV / Excel (.xlsx) -> Zotero RIS (.ris)
  - Zotero RIS (.ris)   -> CSV / Excel (.xlsx) (or --both)

Usage examples:
    # Convert Springer CSV or Excel to Zotero RIS:
    python3 convert_ris.py springer_1000_with_abstracts.csv springer_1000_with_abstracts.ris
    python3 convert_ris.py springer_1000_with_abstracts.xlsx springer_1000_with_abstracts.ris

    # Convert Zotero RIS back to CSV, Excel, or both:
    python3 convert_ris.py zotero_export.ris papers.csv
    python3 convert_ris.py zotero_export.ris papers.xlsx
    python3 convert_ris.py zotero_export.ris papers.csv --both
"""

from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Tuple

# Automatically switch into the project's .venv if invoked via system python3
_VENV_PYTHON = Path(__file__).resolve().parent / ".venv" / "bin" / "python"
if _VENV_PYTHON.exists() and Path(sys.executable).resolve() != _VENV_PYTHON.resolve():
    os.execv(str(_VENV_PYTHON), [str(_VENV_PYTHON), *sys.argv])

NO_ABSTRACT_MARKER = "[NO ABSTRACT AVAILABLE]"

CORE_SPRINGER_COLUMNS = [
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
    "Abstract",
]

# Extended standard Zotero RIS fields (ordered for clean spreadsheet export when present)
EXTENDED_COLUMN_ORDER = [
    "Conference Name",
    "Editors",
    "Series Editors",
    "Translators",
    "Date",
    "Start Page",
    "End Page",
    "ISSN/ISBN",
    "Publisher",
    "Place Published",
    "Language",
    "Keywords",
    "Short Title",
    "Journal Abbreviation",
    "Edition",
    "Section",
    "Number of Volumes",
    "Archive",
    "Archive Location",
    "Call Number",
    "Library Catalog",
    "Access Date",
    "Rights",
    "Extra",
    "Notes",
    "PDF Attachment",
    "HTML Attachment",
    "Other Attachment",
]

# Content Type <-> Zotero RIS TY mappings (aligned with Zotero's official RIS.js translator)
CONTENT_TYPE_TO_RIS_TY: Dict[str, str] = {
    "article": "JOUR",
    "journal article": "JOUR",
    "journalarticle": "JOUR",
    "research article": "JOUR",
    "review article": "JOUR",
    "review": "JOUR",
    "conference paper": "CONF",
    "conferencepaper": "CONF",
    "proceedings paper": "CONF",
    "conference proceedings": "CONF",
    "chapter": "CHAP",
    "book chapter": "CHAP",
    "book section": "CHAP",
    "booksection": "CHAP",
    "book": "BOOK",
    "reference work entry": "ENCYC",
    "referenceworkentry": "ENCYC",
    "encyclopedia article": "ENCYC",
    "encyclopediaarticle": "ENCYC",
    "dictionary entry": "DICT",
    "dictionaryentry": "DICT",
    "protocol": "RPRT",
    "report": "RPRT",
    "thesis": "THES",
    "dissertation": "THES",
    "dataset": "DATA",
    "manuscript": "MANSCPT",
    "preprint": "MANSCPT",
    "webpage": "ELEC",
    "magazine article": "MGZN",
    "magazinearticle": "MGZN",
    "newspaper article": "NEWS",
    "newspaperarticle": "NEWS",
    "patent": "PAT",
    "software": "COMP",
    "computer program": "COMP",
    "computerprogram": "COMP",
    "presentation": "SLIDE",
}

RIS_TY_TO_CONTENT_TYPE: Dict[str, str] = {
    "JOUR": "Article",
    "EJOUR": "Article",
    "JFULL": "Article",
    "ABST": "Article",
    "GEN": "Article",
    "CONF": "Conference paper",
    "CPAPER": "Conference paper",
    "CHAP": "Chapter",
    "ECHAP": "Chapter",
    "BOOK": "Book",
    "EBOOK": "Book",
    "EDBOOK": "Book",
    "SER": "Book",
    "ENCYC": "Reference work entry",
    "DICT": "Dictionary entry",
    "RPRT": "Report",
    "STAND": "Report",
    "GOVDOC": "Report",
    "THES": "Thesis",
    "DATA": "Dataset",
    "DBASE": "Dataset",
    "MANSCPT": "Manuscript",
    "INPR": "Manuscript",
    "UNPD": "Manuscript",
    "ELEC": "Webpage",
    "WEB": "Webpage",
    "MGZN": "Magazine Article",
    "NEWS": "Newspaper Article",
    "PAT": "Patent",
    "COMP": "Software",
    "SLIDE": "Presentation",
}

LOWERCASE_SURNAME_PARTICLES = {
    "van",
    "von",
    "de",
    "del",
    "della",
    "di",
    "da",
    "dos",
    "das",
    "du",
    "le",
    "la",
    "ten",
    "ter",
    "zu",
    "zur",
    "al",
    "el",
    "bin",
    "ibn",
    "der",
    "den",
}

NAME_SUFFIXES = {"jr", "jr.", "sr", "sr.", "ii", "iii", "iv"}

RIS_TAG_LINE_RE = re.compile(r"^([A-Z0-9]{2}) {1,2}- ?(.*)$")
CUSTOM_M2_FIELD_RE = re.compile(r"^\[Field:\s*([^\]]+)\]\s*(.*)$")
DOI_EXTRACT_RE = re.compile(r"(10\.\d{4,9}/[^\s\"'<>?#]+)", re.IGNORECASE)


# ---------------------------------------------------------------------------
# Author Splitting & Zotero Name Formatting ("Last, First")
# ---------------------------------------------------------------------------

def split_authors_string(raw_authors: str) -> List[str]:
    """
    Split an Authors field into individual author strings.
    Handles:
      1. Standard semicolon-separated lists ("Łach, Łukasz; Smith, John" or "John Smith; Jane Doe")
      2. Pipe or newline separated lists
      3. Springer's raw concatenated author exports ("Johan S. Obando-CeronVictor Romero-CanoSildomar Monteiro")
         while preserving internal-capital surnames like McVicker, MacCoun, DeVries, LeGrand, O'Connor, FitzGerald.
    """
    s = (raw_authors or "").strip()
    if not s:
        return []
    if ";" in s:
        return [p.strip() for p in s.split(";") if p.strip()]
    if " | " in s:
        return [p.strip() for p in s.split(" | ") if p.strip()]

    protected: List[str] = []

    def _protect(match: re.Match[str]) -> str:
        idx = len(protected)
        protected.append(match.group(0))
        return f"__PROT{idx}__"

    # Protect Mc..., Mac..., Fitz..., O'... anywhere at word start
    s_work = re.sub(r"\b(?:Mc|Mac|Fitz|O['\u2019])[^\W\d_]", _protect, s, flags=re.UNICODE)
    # Protect DeVries / LeGrand / VanDer... when at start of string or right after a middle initial ("D. DeVries")
    s_work = re.sub(
        r"(?:(?<=^)|(?<=\.\s))(?:De|Di|Du|La|Le|Van|Von)[^\W\d_]",
        _protect,
        s_work,
        flags=re.UNICODE,
    )

    # Split wherever any Unicode lowercase letter is immediately followed by any Unicode uppercase letter
    out_chars: List[str] = []
    for idx, ch in enumerate(s_work):
        out_chars.append(ch)
        if idx + 1 < len(s_work) and ch.islower() and s_work[idx + 1].isupper():
            out_chars.append("; ")
    s_work = "".join(out_chars)

    # Also split trailing double-initials glued to next author's first name (e.g., "Alias A.H.Nuzul Azam")
    s_work = re.sub(r"(\b[A-Z]\.[A-Z]\.)([A-Z][a-z]{2,})", r"\1; \2", s_work)

    for idx, orig in enumerate(protected):
        s_work = s_work.replace(f"__PROT{idx}__", orig)

    return [p.strip() for p in s_work.split(";") if p.strip()]


def to_zotero_ris_author(name: str) -> str:
    """
    Format a single author name as 'Last, First' for Zotero RIS import so Zotero
    populates clean two-field creators (lastName + firstName).
    """
    n = re.sub(r"\s+", " ", (name or "").strip())
    if not n:
        return ""
    if "," in n:
        return n

    # Fix missing space after middle initial like "Virupaxi B.Dalal" -> "Virupaxi B. Dalal"
    n = re.sub(r"\b([A-Z]\.)([A-Z][a-z])", r"\1 \2", n)
    tokens = n.split(" ")
    if len(tokens) == 1:
        return tokens[0]

    # Case like "Alias A.H." or "Bakar N.A." where trailing token is pure initials and first token is full word
    if (
        len(tokens) == 2
        and re.match(r"^(?:[A-Z]\.){1,3}$", tokens[1])
        and len(tokens[0]) > 2
        and not tokens[0].endswith(".")
    ):
        return f"{tokens[0]}, {tokens[1]}"

    suffix = ""
    if len(tokens) >= 3 and tokens[-1].lower() in NAME_SUFFIXES:
        suffix = tokens.pop()

    # Walk backward to include lowercase particles like "van der Waals"
    last_start = len(tokens) - 1
    while last_start > 1 and tokens[last_start - 1] in LOWERCASE_SURNAME_PARTICLES:
        last_start -= 1

    given = " ".join(tokens[:last_start]).strip()
    family = " ".join(tokens[last_start:]).strip()
    if not given:
        return n
    if suffix:
        return f"{family}, {given}, {suffix}"
    return f"{family}, {given}"


def format_ris_authors_for_table(authors: Sequence[str], author_style: str = "last-first") -> str:
    """Join RIS AU values into a clean semicolon-separated string for CSV/Excel."""
    cleaned = [re.sub(r"\s+", " ", a.strip()) for a in authors if a and a.strip()]
    if author_style == "first-last":
        converted: List[str] = []
        for a in cleaned:
            parts = [p.strip() for p in a.split(",")]
            if len(parts) == 2 and parts[0] and parts[1]:
                converted.append(f"{parts[1]} {parts[0]}")
            elif len(parts) == 3 and parts[0] and parts[1]:
                converted.append(f"{parts[1]} {parts[0]} {parts[2]}")
            else:
                converted.append(a)
        return "; ".join(converted)
    return "; ".join(cleaned)


# ---------------------------------------------------------------------------
# Table Rows (CSV / XLSX) -> Zotero RIS
# ---------------------------------------------------------------------------

def _ci_lookup(row: Dict[str, str]) -> Dict[str, Tuple[str, str]]:
    return {k.lower().strip(): (k, (v or "").strip()) for k, v in row.items() if k}


def _pop_ci(ci_map: Dict[str, Tuple[str, str]], *aliases: str) -> str:
    val = ""
    for a in aliases:
        key = a.lower()
        if key in ci_map:
            _, candidate = ci_map.pop(key)
            if not val and candidate:
                val = candidate
    return val


def content_type_to_ty(raw_content_type: str) -> Tuple[str, Optional[str]]:
    """
    Map Content Type string to RIS `TY`.
    Returns `(ris_ty, custom_label_if_nonstandard)`.
    """
    ct = (raw_content_type or "").strip()
    if not ct:
        return "JOUR", None
    lower = ct.lower()
    if lower in CONTENT_TYPE_TO_RIS_TY:
        ty = CONTENT_TYPE_TO_RIS_TY[lower]
        # Preserve exact label only if it wouldn't round-trip naturally (e.g., "Protocol")
        canonical = RIS_TY_TO_CONTENT_TYPE.get(ty, "")
        if lower == "protocol":
            return ty, ct
        return ty, None
    upper = ct.upper()
    if re.match(r"^[A-Z0-9]{2,7}$", upper) and upper in RIS_TY_TO_CONTENT_TYPE:
        return upper, None
    return "JOUR", ct


def rows_to_ris_text(rows: Sequence[Dict[str, str]]) -> str:
    """Convert CSV/XLSX row dicts into a UTF-8 Zotero-compatible RIS document preserving all fields."""
    records_out: List[str] = []

    for row in rows:
        ci = _ci_lookup(row)

        content_type = _pop_ci(ci, "content type", "item type", "document type", "publication type", "type", "document identifier")
        ty, custom_ct_label = content_type_to_ty(content_type)

        title = _pop_ci(ci, "item title", "title", "document title", "article title", "paper title", "primary title")
        pub_title = _pop_ci(
            ci,
            "publication title",
            "publication",
            "source title",
            "journal",
            "journal title",
            "journal/book",
            "venue",
            "proceedings title",
            "book title",
        )
        conf_name = _pop_ci(ci, "conference name", "conference title", "meeting name")
        series_title = _pop_ci(ci, "book series title", "series", "series title", "collection title")
        volume = _pop_ci(ci, "journal volume", "volume")
        issue = _pop_ci(ci, "journal issue", "issue", "number")
        doi = _pop_ci(ci, "item doi", "doi", "article doi", "digital object identifier")
        authors_raw = _pop_ci(ci, "authors", "author", "creator", "creators", "first author")
        year = _pop_ci(ci, "publication year", "year", "pub year")
        date_val = _pop_ci(ci, "date", "publication date", "create date")
        url = _pop_ci(ci, "url", "link", "article url", "item url", "doi link", "pdf link", "springer url", "href")
        abstract = _pop_ci(ci, "abstract", "abstract note", "summary", "description")

        # Extract DOI from URL if DOI column wasn't present (e.g. 6-column Gist CSVs or DOI links)
        if not doi and url:
            m_doi = DOI_EXTRACT_RE.search(url)
            if m_doi and ("springer.com/" in url.lower() or "doi.org/" in url.lower()):
                doi = m_doi.group(1).rstrip(".,;/)")

        editors_raw = _pop_ci(ci, "editors", "editor")
        series_editors_raw = _pop_ci(ci, "series editors", "series editor")
        translators_raw = _pop_ci(ci, "translators", "translator")
        start_page = _pop_ci(ci, "start page", "page start", "first page")
        end_page = _pop_ci(ci, "end page", "page end", "last page")
        pages = _pop_ci(ci, "pages", "page range")
        if pages and not start_page:
            if "-" in pages or "–" in pages:
                sp_ep = re.split(r"[-–]", pages, maxsplit=1)
                start_page, end_page = sp_ep[0].strip(), sp_ep[1].strip()
            else:
                start_page = pages

        issn_parts = [
            v
            for v in (
                _pop_ci(ci, "issn/isbn"),
                _pop_ci(ci, "issn"),
                _pop_ci(ci, "isbn", "isbns"),
            )
            if v
        ]
        issn_isbn = "; ".join(dict.fromkeys(issn_parts))
        publisher = _pop_ci(ci, "publisher")
        place = _pop_ci(ci, "place published", "place", "publisher address")
        language = _pop_ci(ci, "language", "language of original document")
        kw_parts = [
            v
            for v in (
                _pop_ci(ci, "keywords", "tags"),
                _pop_ci(ci, "author keywords"),
                _pop_ci(ci, "index keywords", "ieee terms"),
                _pop_ci(ci, "manual tags"),
                _pop_ci(ci, "automatic tags"),
            )
            if v
        ]
        keywords_raw = "; ".join(kw_parts)
        short_title = _pop_ci(ci, "short title")
        journal_abbrev = _pop_ci(ci, "journal abbreviation", "abbreviated source title", "isoabbreviation")
        edition = _pop_ci(ci, "edition")
        section = _pop_ci(ci, "section")
        num_volumes = _pop_ci(ci, "number of volumes")
        archive = _pop_ci(ci, "archive", "database")
        archive_loc = _pop_ci(ci, "archive location")
        call_num = _pop_ci(ci, "call number")
        lib_catalog = _pop_ci(ci, "library catalog")
        access_date = _pop_ci(ci, "access date")
        rights = _pop_ci(ci, "rights")
        extra = _pop_ci(ci, "extra")
        notes_raw = _pop_ci(ci, "notes", "note")
        pdf_att = _pop_ci(ci, "pdf attachment")
        html_att = _pop_ci(ci, "html attachment")
        other_att = _pop_ci(ci, "other attachment")

        lines: List[str] = [f"TY  - {ty}"]

        def emit(tag: str, val: str) -> None:
            v = re.sub(r"[\r\n]+", " ", (val or "").strip())
            if v:
                lines.append(f"{tag}  - {v}")

        emit("TI", title)

        for author in split_authors_string(authors_raw):
            formatted_au = to_zotero_ris_author(author)
            emit("AU", formatted_au)

        for ed in split_authors_string(editors_raw):
            emit("A2", to_zotero_ris_author(ed))
        for sed in split_authors_string(series_editors_raw):
            emit("A3", to_zotero_ris_author(sed))
        for tr in split_authors_string(translators_raw):
            emit("A4", to_zotero_ris_author(tr))

        # Container title mapping aligned with Zotero's RIS.js
        if ty == "CONF":
            # Zotero maps C3 -> proceedingsTitle and T2 -> conferenceName for CONF/CPAPER
            emit("C3", pub_title)
            emit("T2", conf_name)
            emit("T3", series_title)
        elif ty == "BOOK":
            if series_title:
                emit("T2", series_title)
            if pub_title and pub_title != title:
                emit("T3", pub_title)
        else:
            emit("T2", pub_title)
            emit("T3", series_title)

        emit("VL", volume)
        emit("IS", issue)
        emit("PY", year)
        emit("DA", date_val)
        emit("SP", start_page)
        emit("EP", end_page)
        emit("DO", doi)
        emit("UR", url)

        if abstract and abstract != NO_ABSTRACT_MARKER:
            emit("AB", abstract)

        emit("SN", issn_isbn)
        emit("PB", publisher)
        if place:
            emit("C1" if ty == "CONF" else "CY", place)
        emit("LA", language)

        if keywords_raw:
            kw_sep = ";" if ";" in keywords_raw else ","
            for kw in (k.strip() for k in keywords_raw.split(kw_sep)):
                emit("KW", kw)

        emit("ST", short_title)
        emit("J2", journal_abbrev)
        emit("ET", edition)
        emit("SE", section)
        emit("NV", num_volumes)
        emit("DB", archive)
        emit("AN", archive_loc)
        emit("CN", call_num)
        emit("DP", lib_catalog)
        emit("Y2", access_date)
        emit("CR", rights)
        emit("M2", extra)

        if custom_ct_label:
            emit("M2", f"[Field: Content Type] {custom_ct_label}")

        if notes_raw:
            for note_part in notes_raw.split(" || "):
                emit("N1", note_part)

        for att_tag, att_raw in (("L1", pdf_att), ("L2", html_att), ("L4", other_att)):
            if att_raw:
                for item in (x.strip() for x in att_raw.split(";")):
                    emit(att_tag, item)

        # Preserve 100% of any remaining custom user columns without data loss!
        for _, (orig_col_name, val) in ci.items():
            if not val:
                continue
            m_raw_ris = re.match(r"^RIS_([A-Z0-9]{2})$", orig_col_name.strip(), re.IGNORECASE)
            if m_raw_ris:
                for sub_v in val.split(" || "):
                    emit(m_raw_ris.group(1).upper(), sub_v)
            else:
                emit("M2", f"[Field: {orig_col_name}] {val}")

        lines.append("ER  - ")
        records_out.append("\n".join(lines))

    return "\n\n".join(records_out) + ("\n" if records_out else "")


# ---------------------------------------------------------------------------
# Zotero RIS -> Table Rows (CSV / XLSX)
# ---------------------------------------------------------------------------

def parse_ris_records(ris_text: str) -> List[List[Tuple[str, str]]]:
    """Parse a RIS file into a list of records, each a list of `(TAG, value)` pairs."""
    records: List[List[Tuple[str, str]]] = []
    current: List[Tuple[str, str]] = []

    for raw_line in ris_text.splitlines():
        line = raw_line.rstrip("\r")
        stripped = line.strip()
        if not stripped:
            continue

        m = RIS_TAG_LINE_RE.match(line.lstrip())
        if m:
            tag, val = m.group(1), m.group(2).strip()
            if tag == "TY":
                if current:
                    records.append(current)
                    current = []
                current.append((tag, val))
            elif tag == "ER":
                if current:
                    records.append(current)
                    current = []
            else:
                current.append((tag, val))
        elif current:
            # Multi-line continuation inside AB, N1, etc. (common in Zotero exports)
            prev_tag, prev_val = current[-1]
            sep = " " if prev_val else ""
            current[-1] = (prev_tag, f"{prev_val}{sep}{stripped}")

    if current:
        records.append(current)
    return records


def ris_text_to_table(
    ris_text: str,
    author_style: str = "last-first",
) -> Tuple[List[str], List[Dict[str, str]]]:
    """
    Convert RIS text into `(fieldnames, rows)` keeping all 11 standard Springer columns
    plus any additional Zotero / custom columns present in the RIS file.
    """
    parsed_records = parse_ris_records(ris_text)
    rows: List[Dict[str, str]] = []
    seen_extra_cols: List[str] = []

    def note_extra_col(col_name: str) -> None:
        if col_name not in CORE_SPRINGER_COLUMNS and col_name not in seen_extra_cols:
            seen_extra_cols.append(col_name)

    for rec in parsed_records:
        by_tag: Dict[str, List[str]] = {}
        for tag, val in rec:
            if val:
                by_tag.setdefault(tag, []).append(val)

        def first(*tags: str) -> str:
            for t in tags:
                vals = by_tag.get(t)
                if vals:
                    return vals[0]
            return ""

        ty = first("TY").upper() or "JOUR"
        content_type = RIS_TY_TO_CONTENT_TYPE.get(ty, ty)

        title = first("TI", "T1", "CT")
        if not title and ty in ("BOOK", "EBOOK", "EDBOOK", "MANSCPT"):
            title = first("BT")

        # Publication Title & Book Series Title resolution
        conf_name = ""
        if ty in ("CONF", "CPAPER"):
            pub_title = first("C3", "T2", "BT", "JF")
            if first("C3") and first("T2") and first("T2") != pub_title:
                conf_name = first("T2")
            series_title = first("T3")
        elif ty in ("BOOK", "EBOOK", "EDBOOK"):
            series_title = first("T2")
            pub_title = first("T3")
        else:
            pub_title = first("T2", "JF", "JO", "BT")
            series_title = first("T3")

        volume = first("VL")
        issue = first("IS")

        doi = first("DO")
        if not doi:
            m3_val = first("M3")
            if DOI_EXTRACT_RE.search(m3_val):
                doi = DOI_EXTRACT_RE.search(m3_val).group(1)

        authors_list = by_tag.get("AU") or by_tag.get("A1") or []
        authors_str = format_ris_authors_for_table(authors_list, author_style=author_style)

        raw_py = first("PY", "Y1")
        raw_da = first("DA")
        year = ""
        for cand_y in (raw_py, raw_da):
            m_yr = re.search(r"\b(1[89]\d{2}|20\d{2})\b", cand_y)
            if m_yr:
                year = m_yr.group(1)
                break
        if not year and raw_py:
            year = raw_py

        url = first("UR")
        abstract = first("AB", "N2")

        row: Dict[str, str] = {
            "Item Title": title,
            "Publication Title": pub_title,
            "Book Series Title": series_title,
            "Journal Volume": volume,
            "Journal Issue": issue,
            "Item DOI": doi,
            "Authors": authors_str,
            "Publication Year": year,
            "URL": url,
            "Content Type": content_type,
            "Abstract": abstract,
        }

        def set_ext(col: str, val: str) -> None:
            if val:
                row[col] = val
                note_extra_col(col)

        set_ext("Conference Name", conf_name)
        set_ext("Editors", format_ris_authors_for_table(by_tag.get("A2", []) + by_tag.get("ED", []), author_style))
        set_ext("Series Editors", format_ris_authors_for_table(by_tag.get("A3", []), author_style))
        set_ext("Translators", format_ris_authors_for_table(by_tag.get("A4", []), author_style))

        # Preserve full date if richer than the 4-digit year
        full_date = raw_da or (raw_py if raw_py and raw_py != year else "")
        if full_date and full_date != year:
            set_ext("Date", full_date)

        set_ext("Start Page", first("SP"))
        set_ext("End Page", first("EP"))
        set_ext("ISSN/ISBN", first("SN"))
        set_ext("Publisher", first("PB"))
        set_ext("Place Published", first("C1", "CY") if ty in ("CONF", "CPAPER") else first("CY"))
        set_ext("Language", first("LA"))
        set_ext("Keywords", "; ".join(by_tag.get("KW", [])))
        set_ext("Short Title", first("ST"))
        set_ext("Journal Abbreviation", first("J2", "JA"))
        set_ext("Edition", first("ET"))
        set_ext("Section", first("SE"))
        set_ext("Number of Volumes", first("NV"))
        set_ext("Archive", first("DB"))
        set_ext("Archive Location", first("AN"))
        set_ext("Call Number", first("CN"))
        set_ext("Library Catalog", first("DP"))
        set_ext("Access Date", first("Y2"))
        set_ext("Rights", first("CR"))

        # Unpack M2 (Zotero Extra + any round-tripped custom CSV columns!)
        plain_m2: List[str] = []
        for m2_val in by_tag.get("M2", []):
            m_custom = CUSTOM_M2_FIELD_RE.match(m2_val)
            if m_custom:
                c_name, c_val = m_custom.group(1).strip(), m_custom.group(2).strip()
                if c_name == "Content Type":
                    row["Content Type"] = c_val
                else:
                    set_ext(c_name, c_val)
            else:
                plain_m2.append(m2_val)
        set_ext("Extra", " || ".join(plain_m2))

        notes_vals = by_tag.get("N1", []) + by_tag.get("RN", [])
        if notes_vals:
            clean_notes = [re.sub(r"</?p>", " ", n).strip() for n in notes_vals if n.strip()]
            set_ext("Notes", " || ".join(clean_notes))

        set_ext("PDF Attachment", "; ".join(by_tag.get("L1", [])))
        set_ext("HTML Attachment", "; ".join(by_tag.get("L2", [])))
        set_ext("Other Attachment", "; ".join(by_tag.get("L4", [])))

        # Catch any unmapped RIS tags so nothing in an arbitrary RIS file can ever be lost
        handled_tags = {
            "TY", "ER", "TI", "T1", "CT", "BT", "T2", "T3", "C3", "JF", "JO",
            "VL", "IS", "DO", "M3", "AU", "A1", "A2", "ED", "A3", "A4",
            "PY", "Y1", "DA", "UR", "AB", "N2", "SP", "EP", "SN", "PB",
            "CY", "C1", "LA", "KW", "ST", "J2", "JA", "ET", "SE", "NV",
            "DB", "AN", "CN", "DP", "Y2", "CR", "M2", "N1", "RN",
            "L1", "L2", "L4", "ID",
        }
        for tag, vals in by_tag.items():
            if tag not in handled_tags and vals:
                set_ext(f"RIS_{tag}", " || ".join(vals))
        # Also preserve M3 if it wasn't just a DOI
        if "M3" in by_tag and first("M3") and first("M3") != doi:
            set_ext("RIS_M3", " || ".join(by_tag["M3"]))

        rows.append(row)

    ordered_extra = [c for c in EXTENDED_COLUMN_ORDER if c in seen_extra_cols]
    ordered_extra += [c for c in seen_extra_cols if c not in ordered_extra]
    fieldnames = CORE_SPRINGER_COLUMNS + ordered_extra
    return fieldnames, rows


def is_ris_file(path: Path) -> bool:
    if path.suffix.lower() == ".ris":
        return True
    try:
        with open(path, "rb") as fh:
            head = fh.read(512)
        if head.startswith(b"PK\x03\x04"):
            return False
        text = head.decode("utf-8-sig", errors="ignore")
        for line in text.splitlines()[:5]:
            if line.strip():
                return bool(re.match(r"^TY {1,2}- ", line.lstrip()))
    except OSError:
        pass
    return False


def write_ris_file(path: Path, rows: Sequence[Dict[str, str]]) -> None:
    """Write rows to a UTF-8 (no BOM) Zotero-compatible .ris file atomically."""
    ris_content = rows_to_ris_text(rows)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_suffix(path.suffix + ".tmp")
    tmp_path.write_text(ris_content, encoding="utf-8")
    os.replace(tmp_path, path)


def write_csv_file(path: Path, fieldnames: Sequence[str], rows: Sequence[Dict[str, str]]) -> None:
    """Write UTF-8-BOM CSV so Excel opens all accents and columns properly."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_suffix(path.suffix + ".tmp")
    with open(tmp_path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(fieldnames), extrasaction="ignore")
        writer.writeheader()
        for r in rows:
            writer.writerow({f: r.get(f, "") for f in fieldnames})
    os.replace(tmp_path, path)


# ---------------------------------------------------------------------------
# Standalone CLI
# ---------------------------------------------------------------------------

def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Bi-directional converter between Zotero RIS (.ris) and CSV / Excel (.xlsx)."
    )
    parser.add_argument("infile", help="Input file (.csv, .xlsx, or .ris)")
    parser.add_argument("outfile", help="Output file (.ris, .csv, or .xlsx)")
    parser.add_argument(
        "--both",
        action="store_true",
        help="When converting RIS -> table, write BOTH .csv and .xlsx side-by-side",
    )
    parser.add_argument(
        "--author-style",
        choices=("last-first", "first-last"),
        default="last-first",
        help="How to format authors when converting RIS -> CSV/XLSX (default: last-first, lossless)",
    )
    return parser


def main() -> int:
    # Import table readers/writers from abstract_scrape so Excel auto-repair is shared
    import abstract_scrape as scraper

    args = build_arg_parser().parse_args()
    in_path = Path(args.infile).expanduser().resolve()
    out_path = Path(args.outfile).expanduser().resolve()

    if not in_path.exists():
        print(f"Error: Input file not found: {in_path}", file=sys.stderr)
        return 1
    if in_path == out_path:
        print("Error: Input and output paths must be different.", file=sys.stderr)
        return 1

    input_is_ris = is_ris_file(in_path)
    output_ext = out_path.suffix.lower()

    if not input_is_ris and output_ext != ".ris":
        print(
            f"Note: Input '{in_path.name}' is CSV/XLSX and output '{out_path.name}' is '{output_ext}'.\n"
            f"Converting table formats while preserving all columns..."
        )
        fields, rows = scraper.read_input_table(in_path)
        if output_ext == ".xlsx":
            scraper.write_xlsx_table(out_path, fields, rows)
            if args.both:
                write_csv_file(out_path.with_suffix(".csv"), fields, rows)
        else:
            write_csv_file(out_path, fields, rows)
            if args.both:
                scraper.write_xlsx_table(out_path.with_suffix(".xlsx"), fields, rows)
        print(f"Done! Converted {len(rows)} rows -> {out_path}")
        return 0

    if not input_is_ris and output_ext == ".ris":
        fields, rows = scraper.read_input_table(in_path)
        write_ris_file(out_path, rows)
        print(
            f"Done! Converted {len(rows)} records ({len(fields)} columns) from {in_path.name} -> {out_path}\n"
            f"Ready to import into Zotero (File -> Import -> A file -> select {out_path.name})."
        )
        return 0

    # Input IS RIS
    ris_text = in_path.read_text(encoding="utf-8-sig", errors="replace")
    fields, rows = ris_text_to_table(ris_text, author_style=args.author_style)
    if not rows:
        print(f"Error: No RIS records ('TY  - ...') found in {in_path}", file=sys.stderr)
        return 1

    if output_ext == ".ris":
        write_ris_file(out_path, rows)
        print(f"Done! Normalized {len(rows)} RIS records -> {out_path}")
        return 0

    saved: List[str] = []
    if output_ext == ".xlsx":
        scraper.write_xlsx_table(out_path, fields, rows)
        saved.append(str(out_path))
        if args.both:
            csv_companion = out_path.with_suffix(".csv")
            write_csv_file(csv_companion, fields, rows)
            saved.append(str(csv_companion))
    else:
        write_csv_file(out_path, fields, rows)
        saved.append(str(out_path))
        if args.both:
            xlsx_companion = out_path.with_suffix(".xlsx")
            scraper.write_xlsx_table(xlsx_companion, fields, rows)
            saved.append(str(xlsx_companion))

    print(f"Done! Converted {len(rows)} RIS records ({len(fields)} columns preserved) -> {', '.join(saved)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
