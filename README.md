# Springer Abstract Scraper & Zotero RIS Converter

Modernized Springer Nature Link abstract fetcher (`1,000+` articles) + **bi-directional Zotero RIS (`CSV / XLSX ↔ RIS`) converter** preserving all bibliographic and custom fields.

Originally inspired by [rohitdwivedula's Springer Abstract Scraper Gist (`abstract_scrape.py`)](https://gist.github.com/rohitdwivedula/83f3d20b1f30b5fa02eecc0ab9ec2abd), rebuilt for **2026 Springer Nature Link** HTML, batch DOI pre-fetching, Excel auto-repair, and Zotero compatibility.

## Features

- **3-Tier Abstract Fetching for 1,000+ Articles**:
  1. **Official Springer Nature Metadata API** *(optional)* — batch lookup when `SPRINGER_API_KEY` is set.
  2. **OpenAlex Batch DOI Pre-Fetch** *(default, no API key required)* — resolves indexed abstracts in batches of 40 DOIs/request in seconds before touching `link.springer.com`.
  3. **Modernized 2026 Springer Web Scraper** — persistent cookie session, `<div id="Abs1-content">` & structured abstract parsing (*Background / Methods / Results*), inline LaTeX/MathML deduplication, LNCS chapters, protocols, reference work entries, and book summaries (`#about-this-book`).
- **Polite Rate-Limit Protection & Crash-Safe Resume**: Jittered request pacing, periodic cooldown breathers every 45 direct Springer requests, exponential backoff on HTTP `429`/`503`, and row-by-row checkpointing (re-running the exact same command resumes where it left off).
- **Native `.csv`, `.xlsx`, & `.ris` + Excel Auto-Repair**:
  - Automatically repairs Springer CSVs that Excel packed into Column A (or split on `;` inside HTML entities like `&#xa0;` / `&amp;`) and fixes macOS Excel `MacRoman` UTF-8 mojibake (`≈Å` → `Ł`, `‚Äì` → `–`, `√§` → `ä`).
- **Bi-Directional Zotero RIS (`CSV / XLSX ↔ RIS`) Conversion**:
  - Splits Springer's concatenated author strings into individual `AU  - Last, First` Zotero creators.
  - Maps all Springer & extended Zotero `RIS.js` tags (`TY`, `TI`, `AU`, `T2`, `C3`, `T3`, `VL`, `IS`, `PY`, `DO`, `UR`, `AB`, `KW`, `SP`/`EP`, `SN`, `PB`, `N1`, `M2`, attachments) and preserves custom spreadsheet columns losslessly.

---

## Setup

```bash
git clone https://github.com/overwatch-coder/springer-abstract-scraper.git
cd springer-abstract-scraper
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

*(Both `abstract_scrape.py` and `convert_ris.py` automatically use `.venv/bin/python` when present, so you can run `python3 abstract_scrape.py ...` directly without activating the virtual environment first.)*

---

## 1. Fetching Abstracts (`abstract_scrape.py`)

Accepts `.csv`, `.xlsx`, or `.ris` inputs (requiring only at least one URL or DOI column, in any column order) and outputs `.csv`, `.xlsx`, `.ris`, or **all three at once** (`--all-formats`):

```bash
# Scrape abstracts and export CSV + Excel + Zotero RIS all at once:
python3 abstract_scrape.py SearchResults.xlsx output_with_abstracts.csv --all-formats

# Scrape directly into CSV, Excel, or Zotero RIS:
python3 abstract_scrape.py SearchResults.csv output_with_abstracts.csv
python3 abstract_scrape.py SearchResults.xlsx output_with_abstracts.xlsx
python3 abstract_scrape.py SearchResults.csv output_with_abstracts.ris

# Custom URL or DOI column name override (for custom spreadsheets):
python3 abstract_scrape.py custom.xlsx output.ris --url-col "Paper Web Page"
```

### Optional Flags (`abstract_scrape.py`)

| Flag | Description |
| :--- | :--- |
| `--both` | Save both `.csv` and `.xlsx` outputs side-by-side |
| `--ris` | Also save a Zotero `.ris` output side-by-side |
| `--all-formats` | Save `.csv`, `.xlsx`, AND Zotero `.ris` side-by-side |
| `--convert-only` | Convert formats without fetching new abstracts from the web |
| `--url-col` / `--doi-col` | Specify custom URL or DOI column header names |
| `--delay 1.5` | Base seconds between direct `link.springer.com` requests (default: `1.5`) |
| `--batch-size 45` | Direct Springer requests before a brief cooldown pause (default: `45`) |
| `--batch-pause 12` | Cooldown pause duration in seconds (default: `12`) |
| `--no-openalex` | Skip OpenAlex batch pre-fetch and scrape every row directly from Springer |
| `--gist-columns` | Output strictly `title,author,abstract,year,publication,link` |
| `--springer-api-key` | Optional free key from https://dev.springernature.com/ (`SPRINGER_API_KEY`) |

---

## 2. Bi-Directional Zotero RIS ↔ CSV / Excel Conversion (`convert_ris.py`)

In Zotero, import `.ris` files via **File → Import… → A file**. Use `convert_ris.py` to convert in either direction while keeping all fields:

```bash
# CSV or Excel (.xlsx) -> Zotero RIS (.ris):
python3 convert_ris.py papers.csv papers.ris
python3 convert_ris.py papers.xlsx papers.ris

# Zotero RIS (.ris) -> CSV, Excel (.xlsx), or BOTH:
python3 convert_ris.py zotero_export.ris zotero_papers.csv
python3 convert_ris.py zotero_export.ris zotero_papers.xlsx
python3 convert_ris.py zotero_export.ris zotero_papers.csv --both
```

### Column & Tag Flexibility
- **Order-independent**: CSV/Excel columns and RIS tags inside each record can appear in any order.
- **Multi-platform headers**: Automatically recognizes column names from **Springer, Zotero CSV, Scopus, IEEE Xplore, Web of Science, and PubMed** (`Item Title` / `Title` / `Document Title` / `Article Title`, `Authors` / `Author`, `Publication Title` / `Source title` / `Journal`, `Abstract` / `Abstract Note`, `Item DOI` / `DOI`, `URL` / `Link` / `DOI Link`, `Keywords` / `Author Keywords` / `Tags`, etc.).
- **Lossless custom columns**: Any custom columns in your spreadsheet (e.g., `Screening Decision`, `Reviewer Notes`, `Score`) are stored in Zotero's **Extra** field (`M2`) in `.ris` and restored back into their own columns when converting `.ris` → `.csv` / `.xlsx`.

---

## Attribution

Originally based on the [Springer Abstract Scraper Gist by @rohitdwivedula](https://gist.github.com/rohitdwivedula/83f3d20b1f30b5fa02eecc0ab9ec2abd).
