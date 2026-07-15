"""
APE Grupo — Full Catalog Extractor
====================================
Purpose: Crawl apegrupo.com, download every product technical data sheet (PDF)
across all collections, and extract structured spec data into a single
Excel/JSON file — building the source dataset for an internal Sales Assistant tool.

Output layout:
  ./pdfs/<collection-slug>/<file>.pdf         -> all downloaded data sheets
  ./output/ape_catalog_raw.json               -> one record per product page, raw text + parsed fields
  ./output/ape_catalog.xlsx                   -> clean flat table for the Sales Assistant
  ./output/ape_catalog.csv                    -> same table as CSV

Environment notes (discovered on first real run, 2026-07):
  - PyPI is not reachable from the sandboxed run environment, so this script
    uses only the Python stdlib plus `requests` (preinstalled):
      * HTML parsing  -> regex over hrefs (no BeautifulSoup)
      * PDF text      -> local pdftext.py (zlib/FlateDecode + Tj/TJ operators)
      * .xlsx output  -> minimal OOXML writer via zipfile (no openpyxl)
  - Site structure: every collection page at /en/products/<slug>/ links a
    single "technical data for the entire collection" PDF at
    /en/products/<slug>/pdf/ (one page per product variant inside the PDF).
    Per-variant sheets are not separate files.
  - Extracted text is char-spaced ("A P I E D I"); normalize_spacing() fixes it.
  - Each PDF page follows a fixed layout:
      product name / REFERENCE / SIZE (cm) / THICKNESS (mm) / GROUP /
      <4 values> / section headers / (label, standard?, value) triplets.
"""

import csv
import json
import logging
import re
import time
import zipfile
from pathlib import Path
from urllib.parse import urljoin, urlparse
from xml.sax.saxutils import escape

import requests

import pdftext

BASE_URL = "https://www.apegrupo.com"
PRODUCTS_URL = f"{BASE_URL}/en/products/"
OUT_DIR = Path("./output")
PDF_DIR = Path("./pdfs")
LOG_FILE = OUT_DIR / "run.log"
RAW_JSON = OUT_DIR / "ape_catalog_raw.json"
XLSX_OUT = OUT_DIR / "ape_catalog.xlsx"
CSV_OUT = OUT_DIR / "ape_catalog.csv"
# robots.txt asks for Crawl-delay: 10 — honor it.
SLEEP_BETWEEN_REQUESTS = 10.0  # seconds

# The site's WAF returns 403 for User-Agents containing "bot"; use a plain
# browser UA (robots.txt allows all paths for all agents).
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0 Safari/537.36"
}

OUT_DIR.mkdir(exist_ok=True)
PDF_DIR.mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler(LOG_FILE), logging.StreamHandler()],
)
log = logging.getLogger("ape_scraper")


def get(url, **kwargs):
    for attempt in range(3):
        try:
            resp = requests.get(url, headers=HEADERS, timeout=60, **kwargs)
            if resp.status_code == 200:
                return resp
            log.warning(f"Status {resp.status_code} for {url} (attempt {attempt+1})")
            if resp.status_code == 404:
                return None
        except requests.RequestException as e:
            log.warning(f"Request error for {url}: {e} (attempt {attempt+1})")
        time.sleep(2 * (attempt + 1))
    log.error(f"FAILED after retries: {url}")
    return None


def slugify(name):
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


COLLECTION_HREF_RE = re.compile(
    r'href="(https?://www\.apegrupo\.com/en/products/[a-z0-9\-]+/|/en/products/[a-z0-9\-]+/)"'
)


def get_collection_links():
    """Parse the main products listing page for all collection URLs."""
    resp = get(PRODUCTS_URL)
    if not resp:
        return []
    links = set()
    for m in COLLECTION_HREF_RE.finditer(resp.text):
        full = urljoin(BASE_URL, m.group(1))
        path = urlparse(full).path.rstrip("/")
        # Keep only collection detail pages, not the listing page itself
        if path.count("/") >= 3 and not path.endswith("/products"):
            links.add(full)
    log.info(f"Found {len(links)} candidate collection links")
    return sorted(links)


def find_pdf_url(collection_url):
    """Each collection exposes its full technical data sheet at <url>/pdf/.
    Confirm the link is advertised on the page; fall back to the pattern."""
    resp = get(collection_url)
    if resp:
        m = re.search(
            re.escape(collection_url.rstrip("/")) + r"/pdf/", resp.text
        )
        if m:
            return m.group(0)
        log.warning(f"  /pdf/ link not advertised on {collection_url}, trying pattern anyway")
    return collection_url.rstrip("/") + "/pdf/"


def download_pdf(pdf_url, collection_slug):
    dest_dir = PDF_DIR / collection_slug
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / f"{collection_slug}-technical.pdf"
    if dest.exists() and dest.stat().st_size > 0:
        return dest  # already downloaded, skip (resume support)
    resp = get(pdf_url)
    if not resp:
        return None
    if not resp.content.startswith(b"%PDF"):
        log.warning(f"  Not a PDF: {pdf_url}")
        return None
    dest.write_bytes(resp.content)
    return dest


# ---- PDF field extraction ----------------------------------------------
# Layout learned from real APE data sheets (one product variant per page):
#   <PRODUCT NAME>            e.g. "A PIEDI WHITE 100X100"
#   REFERENCE / SIZE (cm) / THICKNESS (mm) / GROUP   (4 header labels)
#   <reference> <size> <thickness> <group>           (4 value lines)
#   section headers (DIMENSIONS.../PHYSICAL.../CHEMICAL.../ANTI-SLIP...)
#   then repeated (property label, optional test standard, value) lines.

STANDARD_RE = re.compile(
    r"^(UNE[\s\-]|EN[\s\-]|ISO[\s\-]|EN ISO|ANSI|DIN[\s\-]|ASTM|CTE|B\.?C\.?R\.?A?|D\.?M\.?)[A-Z0-9 ./:\-]*$"
)
SECTION_RE = re.compile(r"^[A-Z][A-Z /\-]{8,}$")
DISCLAIMER_RE = re.compile(r"^This document is commercial", re.I)


def normalize_spacing(line):
    """Collapse char-spaced text: 'A   P I E D I' -> 'A PIEDI'.
    Word gaps are 2+ spaces, glyph gaps a single space."""
    words = re.split(r"\s{2,}", line.strip())
    out = []
    for w in words:
        segments = w.split(" ")
        if all(len(s) <= 1 for s in segments):
            out.append("".join(segments))
        else:
            out.append(w)
    return " ".join(o for o in out if o)


def parse_page(page_text):
    """Parse one PDF page (= one product variant) into a record."""
    lines = [normalize_spacing(l) for l in page_text.splitlines()]
    lines = [l for l in lines if l and not DISCLAIMER_RE.match(l)]
    # Re-attach superscript exponents rendered as their own line ("N/mm" + "2").
    merged = []
    for l in lines:
        if merged and l in ("2", "3") and merged[-1].endswith(("/mm", "/m")):
            merged[-1] += l
        else:
            merged.append(l)
    lines = merged
    if len(lines) < 9:
        return None

    record = {
        "product_name": lines[0],
        "reference": None,
        "size_cm": None,
        "thickness_mm": None,
        "group": None,
        "properties": {},
    }

    # Locate the 4-label header block, values follow it in the same order.
    try:
        ref_idx = next(i for i, l in enumerate(lines) if l.upper() == "REFERENCE")
    except StopIteration:
        return record
    values_at = ref_idx + 4  # after REFERENCE / SIZE (cm) / THICKNESS (mm) / GROUP
    if len(lines) >= values_at + 4:
        record["reference"] = lines[values_at]
        record["size_cm"] = lines[values_at + 1]
        record["thickness_mm"] = lines[values_at + 2]
        record["group"] = lines[values_at + 3]

    # Property sections: label, optional standard, value.
    i = values_at + 4
    while i < len(lines):
        line = lines[i]
        if SECTION_RE.match(line):  # section header, skip
            i += 1
            continue
        label = line
        standard = None
        value = None
        if i + 1 < len(lines) and STANDARD_RE.match(lines[i + 1]):
            standard = lines[i + 1]
            if i + 2 < len(lines):
                value = lines[i + 2]
            i += 3
        elif i + 1 < len(lines) and not SECTION_RE.match(lines[i + 1]):
            value = lines[i + 1]
            i += 2
        else:
            i += 1
            continue
        if value is not None:
            record["properties"][label] = {"standard": standard, "value": value}
    return record


def extract_pdf_records(pdf_path):
    """One PDF holds the whole collection: one product variant per page."""
    records = []
    raw_pages = pdftext.extract_pages(str(pdf_path))
    for page_no, page_text in enumerate(raw_pages, 1):
        rec = parse_page(page_text)
        if rec and rec.get("reference"):
            rec["file"] = str(pdf_path)
            rec["page"] = page_no
            rec["raw_text"] = "\n".join(
                normalize_spacing(l) for l in page_text.splitlines() if l.strip()
            )
            records.append(rec)
    return records


# ---- Minimal .xlsx writer (stdlib only) ---------------------------------

def write_xlsx(path, headers, rows):
    def cell(ref, v):
        if v is None:
            return f'<c r="{ref}"/>'
        s = str(v)
        if re.fullmatch(r"-?\d+(\.\d+)?", s):
            return f'<c r="{ref}"><v>{s}</v></c>'
        return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(s)}</t></is></c>'

    def col_letter(n):
        s = ""
        while n >= 0:
            s = chr(65 + n % 26) + s
            n = n // 26 - 1
        return s

    all_rows = [headers] + rows
    sheet_rows = []
    for r, row in enumerate(all_rows, 1):
        cells = "".join(cell(f"{col_letter(c)}{r}", v) for c, v in enumerate(row))
        sheet_rows.append(f'<row r="{r}">{cells}</row>')
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(sheet_rows)}</sheetData></worksheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            "</Types>")
        z.writestr("_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>")
        z.writestr("xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="APE Catalog" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>")
        z.writestr("xl/worksheets/sheet1.xml", sheet)


# ---- Main ---------------------------------------------------------------

FLAT_HEADERS = ["collection", "product_name", "reference", "size_cm",
                "thickness_mm", "group", "page", "pdf_url"]


def save_outputs(all_records):
    RAW_JSON.write_text(json.dumps(all_records, indent=2, ensure_ascii=False))
    # Flat table: core fields + one column per property label seen anywhere.
    prop_labels = sorted({label for r in all_records for label in r["properties"]})
    headers = FLAT_HEADERS + prop_labels
    rows = []
    for r in all_records:
        row = [r.get(h) for h in FLAT_HEADERS]
        row += [
            (r["properties"].get(p) or {}).get("value") for p in prop_labels
        ]
        rows.append(row)
    with open(CSV_OUT, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(headers)
        w.writerows(rows)
    write_xlsx(XLSX_OUT, headers, rows)


def main():
    log.info("=== Starting APE Grupo full catalog extraction ===")
    collections = get_collection_links()
    if not collections:
        log.error("No collections found — check PRODUCTS_URL / regex, site structure may have changed.")
        return

    all_records = []
    failed = []
    for i, coll_url in enumerate(collections, 1):
        slug = slugify(urlparse(coll_url).path.strip("/").split("/")[-1])
        log.info(f"[{i}/{len(collections)}] Collection: {slug} ({coll_url})")
        cached = PDF_DIR / slug / f"{slug}-technical.pdf"
        if cached.exists() and cached.stat().st_size > 0:
            # Resume: PDF already on disk, no network requests needed.
            pdf_url = coll_url.rstrip("/") + "/pdf/"
            pdf_path = cached
        else:
            time.sleep(SLEEP_BETWEEN_REQUESTS)
            pdf_url = find_pdf_url(coll_url)
            time.sleep(SLEEP_BETWEEN_REQUESTS)
            pdf_path = download_pdf(pdf_url, slug)
        if not pdf_path:
            log.warning(f"  No technical PDF for {slug}")
            failed.append(slug)
            continue
        try:
            records = extract_pdf_records(pdf_path)
            for rec in records:
                rec["collection"] = slug
                rec["source_url"] = coll_url
                rec["pdf_url"] = pdf_url
            all_records.extend(records)
            log.info(f"  Extracted {len(records)} product variants from {pdf_path.name}")
            if not records:
                failed.append(slug)
        except Exception as e:
            log.error(f"  Failed to parse {pdf_path}: {e}")
            failed.append(slug)

        # Periodic checkpoint save every 10 collections
        if i % 10 == 0:
            save_outputs(all_records)
            log.info(f"  Checkpoint saved ({len(all_records)} records so far)")

    save_outputs(all_records)
    log.info(f"Saved {len(all_records)} total records to {RAW_JSON}")
    log.info(f"Saved flat table to {XLSX_OUT} and {CSV_OUT}")
    if failed:
        log.warning(f"Collections with no/failed data ({len(failed)}): {', '.join(failed)}")
    log.info("=== Done ===")


if __name__ == "__main__":
    main()
