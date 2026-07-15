"""
APE Grupo — Full Catalog Extractor
====================================
Purpose: Crawl apegrupo.com, download every product technical data sheet (PDF)
across all 201 collections, and extract structured spec data into a single
Excel/JSON file — building the source dataset for an internal Sales Assistant tool.

HOW TO USE (in Claude Code):
  1. Point Claude Code at an empty project folder.
  2. Paste this file in, or just paste this whole message and ask Claude Code
     to run it.
  3. Claude Code will: install dependencies, run the crawl, and report progress.

Output layout:
  ./pdfs/<collection-slug>/<file>.pdf         -> all downloaded data sheets
  ./output/ape_catalog_raw.json               -> one record per PDF, raw extracted text + parsed fields
  ./output/ape_catalog.xlsx                   -> clean flat table for the Sales Assistant

NOTE FOR CLAUDE CODE (if you're the one running this):
  - Be polite to the server: keep the SLEEP_BETWEEN_REQUESTS delay, don't parallelize
    aggressively, and handle 429/5xx with backoff+retry.
  - The site structure may differ slightly from what's assumed here (this was written
    from a handful of sample pages, not a full crawl). If selectors don't match,
    inspect actual page HTML and adjust the parsing functions — don't silently skip.
  - Log every collection processed and every PDF downloaded/failed to a run log,
    so partial runs can be resumed (skip already-downloaded files).
  - This will likely take a while (201 collections, possibly 1000+ PDFs). Run it,
    show periodic progress, and don't stop early.
"""

import os
import re
import json
import time
import logging
from pathlib import Path
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

BASE_URL = "https://www.apegrupo.com"
PRODUCTS_URL = f"{BASE_URL}/en/products/"
OUT_DIR = Path("./output")
PDF_DIR = Path("./pdfs")
LOG_FILE = OUT_DIR / "run.log"
RAW_JSON = OUT_DIR / "ape_catalog_raw.json"
XLSX_OUT = OUT_DIR / "ape_catalog.xlsx"
SLEEP_BETWEEN_REQUESTS = 1.0  # seconds, be polite

HEADERS = {
    "User-Agent": "Mozilla/5.0 (compatible; TerraEgyptCatalogBot/1.0; internal sales tool)"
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
            resp = requests.get(url, headers=HEADERS, timeout=30, **kwargs)
            if resp.status_code == 200:
                return resp
            log.warning(f"Status {resp.status_code} for {url} (attempt {attempt+1})")
        except requests.RequestException as e:
            log.warning(f"Request error for {url}: {e} (attempt {attempt+1})")
        time.sleep(2 * (attempt + 1))
    log.error(f"FAILED after retries: {url}")
    return None


def slugify(name):
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-")


def get_collection_links():
    """Parse the main products listing page for all collection URLs."""
    resp = get(PRODUCTS_URL)
    if not resp:
        return []
    soup = BeautifulSoup(resp.text, "html.parser")
    links = set()
    for a in soup.select("a[href*='/products/']"):
        href = a.get("href", "")
        if not href:
            continue
        full = urljoin(BASE_URL, href)
        # Keep only collection detail pages, not the listing page itself
        parsed = urlparse(full)
        path = parsed.path.rstrip("/")
        if path.count("/") >= 3 and "/products/" in path and not path.endswith("/products"):
            links.add(full)
    log.info(f"Found {len(links)} candidate collection links")
    return sorted(links)


def find_pdf_links(collection_url):
    """On a collection page, find every technical-data-sheet PDF link.
    Handles both the 'entire collection' PDF and per-variant PDFs if present."""
    resp = get(collection_url)
    if not resp:
        return []
    soup = BeautifulSoup(resp.text, "html.parser")
    pdfs = set()
    for a in soup.select("a[href$='.pdf'], a[href*='.pdf?']"):
        href = a.get("href", "")
        if href:
            pdfs.add(urljoin(BASE_URL, href))
    # Some sites load "technical data" via JS/data attributes instead of <a href>.
    # Fallback: scan raw text for .pdf URLs.
    if not pdfs:
        for m in re.finditer(r'https?://[^\s"\']+\.pdf', resp.text):
            pdfs.add(m.group(0))
    return sorted(pdfs)


def download_pdf(pdf_url, collection_slug):
    fname = os.path.basename(urlparse(pdf_url).path) or "sheet.pdf"
    dest_dir = PDF_DIR / collection_slug
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / fname
    if dest.exists() and dest.stat().st_size > 0:
        return dest  # already downloaded, skip (resume support)
    resp = get(pdf_url)
    if not resp:
        return None
    dest.write_bytes(resp.content)
    return dest


# ---- PDF field extraction ----------------------------------------------
# Schema learned from sample APE/Carmen data sheets. Core fields are
# consistently present; property fields vary per product, so we capture
# whatever is found rather than assuming a fixed set.

FIELD_PATTERNS = {
    "reference": r"REFERENCE\s+SIZE.*?\n\s*([A-Z]\d{5,7})",
    "size_cm": r"([A-Z]\d{5,7})\s+([\d,.]+X[\d,.]+)",
    "thickness_mm": r"([A-Z]\d{5,7})\s+[\d,.]+X[\d,.]+\s+([\d,.]+)",
    "group": r"([A-Z]\d{5,7})\s+[\d,.]+X[\d,.]+\s+[\d,.]+\s+([A-Z0-9 ]+?)\n",
}

PROPERTY_LINE_RE = re.compile(
    r"^(?P<label>[A-Za-z][A-Za-z0-9 /()'.\-]+?)\s{2,}(?P<standard>[A-Z]{2,4}[\s\-]?(?:ISO|EN)?[\s\-]?[\d\-\.]+)\s+(?P<value>.+)$"
)


def extract_pdf_data(pdf_path):
    if pdfplumber is None:
        raise RuntimeError("pdfplumber not installed — run: pip install pdfplumber --break-system-packages")
    record = {"file": str(pdf_path), "raw_text": ""}
    with pdfplumber.open(pdf_path) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    record["raw_text"] = text

    # Product name: usually the large heading line before "REFERENCE"
    name_match = re.search(r"\n([A-Z0-9 ,.\-']{4,60})\nREFERENCE", text)
    record["product_name"] = name_match.group(1).strip() if name_match else None

    ref_match = re.search(r"REFERENCE.*?\n([A-Z]\d{5,7})\s+([\d,.]+X[\d,.]+)\s+([\d,.]+)\s+([A-Z0-9 ]+)", text)
    if ref_match:
        record["reference"] = ref_match.group(1)
        record["size_cm"] = ref_match.group(2)
        record["thickness_mm"] = ref_match.group(3)
        record["group"] = ref_match.group(4).strip()
    else:
        record["reference"] = record["size_cm"] = record["thickness_mm"] = record["group"] = None

    # Property table lines (Physical / Chemical / Anti-slip sections)
    properties = {}
    for line in text.splitlines():
        m = PROPERTY_LINE_RE.match(line.strip())
        if m:
            properties[m.group("label").strip()] = m.group("value").strip()
    record["properties"] = properties

    return record


def main():
    log.info("=== Starting APE Grupo full catalog extraction ===")
    collections = get_collection_links()
    if not collections:
        log.error("No collections found — check PRODUCTS_URL / selectors, site structure may have changed.")
        return

    all_records = []
    failed_collections = []
    for i, coll_url in enumerate(collections, 1):
        slug = slugify(urlparse(coll_url).path.strip("/").split("/")[-1])
        log.info(f"[{i}/{len(collections)}] Collection: {slug} ({coll_url})")
        try:
            pdf_links = find_pdf_links(coll_url)
            if not pdf_links:
                log.warning(f"  No PDFs found for {slug}")
            for pdf_url in pdf_links:
                time.sleep(SLEEP_BETWEEN_REQUESTS)
                pdf_path = download_pdf(pdf_url, slug)
                if not pdf_path:
                    continue
                try:
                    record = extract_pdf_data(pdf_path)
                    record["collection"] = slug
                    record["source_url"] = coll_url
                    record["pdf_url"] = pdf_url
                    all_records.append(record)
                    log.info(f"  Extracted: {record.get('product_name') or pdf_path.name}")
                except Exception as e:
                    log.error(f"  Failed to parse {pdf_path}: {e}")
        except Exception as e:
            failed_collections.append(slug)
            log.error(f"  COLLECTION FAILED: {slug} ({coll_url}): {e} — continuing with next collection")

        # Periodic checkpoint save every 10 collections
        if i % 10 == 0:
            RAW_JSON.write_text(json.dumps(all_records, indent=2, ensure_ascii=False))
            log.info(f"  Checkpoint saved ({len(all_records)} records so far)")

    RAW_JSON.write_text(json.dumps(all_records, indent=2, ensure_ascii=False))
    log.info(f"Saved {len(all_records)} total records to {RAW_JSON}")
    if failed_collections:
        log.warning(f"{len(failed_collections)} collections failed: {', '.join(failed_collections)}")

    # Build flat Excel table
    if openpyxl:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "APE Catalog"
        headers = ["collection", "product_name", "reference", "size_cm", "thickness_mm", "group", "pdf_url"]
        ws.append(headers)
        for r in all_records:
            ws.append([r.get(h) for h in headers])
        wb.save(XLSX_OUT)
        log.info(f"Saved flat table to {XLSX_OUT}")
    else:
        log.warning("openpyxl not installed — skipping .xlsx export. Run: pip install openpyxl --break-system-packages")

    log.info("=== Done ===")


if __name__ == "__main__":
    main()
