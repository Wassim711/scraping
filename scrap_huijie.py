"""Scrape Huijie's public catalogue to one Excel workbook, one sheet per category.

Install: python -m pip install beautifulsoup4 openpyxl
Run:     python scrap_huijie.py
Sample:  python scrap_huijie.py --limit 3 --output huijie_sample.xlsx

No browser or SEO generation is needed. Images and specs use ' | ' separators.
Prices/currencies remain blank when not published; model numbers are used as
supplier references. Card/detail reference mismatches are recorded in Data Notes.
HTML is cached for resumable runs. Use --refresh to retrieve current pages.
"""

import argparse
import hashlib
import html
import json
import re
import sys
import time
from collections import OrderedDict
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import unquote, urljoin, urlsplit, urlunsplit
from urllib.request import Request, urlopen

BASE_URL = "https://www.huijieelectronics.com"
START_URL = BASE_URL + "/products"
OUTPUT_FILE = "huijie_products.xlsx"
COLUMNS = ["Reference", "Name fr", "Reference Supplier", "Price", "Price Max",
           "Currency", "Price Status", "Brand", "Caractéristiques",
           "IMAGE DE COUVERTURE URL", "Image URLs", "Category", "Product Link",
           "Listing References", "Data Notes"]
CATEGORY_PAGES = {
    "/2025-series-partybox-speaker": "Partybox Speakers",
    "/hot-sale-bluetooth-speaker": "Bluetooth Speakers",
    "/new-party-speaker-2024": "Party Speakers",
    "/wooden-speaker": "Trolley Speakers",
    "/pair-speaker": "Pair Speakers",
    "/farm-music-speaker": "Farm Speakers",
    "/pa-speaker": "PA Speakers",
}
DETAIL_CATEGORIES = {
    "boombox-speaker-wireless-speaker": "Bluetooth Speakers",
    "pa-speaker-series": "PA Speakers",
    "series-4-karaoke-trolley-speaker": "Trolley Speakers",
    "series2-partybox-speaker": "Partybox Speakers",
    "series-5-partybox-speaker-dual-10-a": "Partybox Speakers",
    "new-party-speaker-series-1-6-5-to-d": "Partybox Speakers",
    "new-party-speaker-series-2": "Partybox Speakers",
    "series-3-karaoke-party-speaker": "Partybox Speakers",
    "2024-new-party-speaker-series-3": "Party Speakers",
    "party-speaker-1": "Party Speakers",
    "1-party-speaker-1-1": "Party Speakers",
    "series-6-trolley-speaker-8-15-inch": "Trolley Speakers",
    "trolley-speaker-series1": "Trolley Speakers",
    "trolley-speaker-2": "Trolley Speakers",
    "1-bluetooth-speaker": "Bluetooth Speakers",
    "1-pair-party-karaoke-speaker": "Pair Speakers",
}


def clean(value):
    return re.sub(r"\s+", " ", html.unescape(str(value or "")).replace("\u200b", "").replace("\xa0", " ")).strip()


def reference(value):
    return re.sub(r"\s*-\s*", "-", clean(value)).strip(" ;:.")


def same_reference(a, b):
    return re.sub(r"[^a-z0-9]", "", a.lower()) == re.sub(r"[^a-z0-9]", "", b.lower())


def canonical_url(url):
    parts = urlsplit(urljoin(BASE_URL, url))
    if parts.hostname not in ("www.huijieelectronics.com", "huijieelectronics.com"):
        return ""
    return urlunsplit(("https", "www.huijieelectronics.com", parts.path.rstrip("/"), parts.query, ""))


def image_url(value):
    """Return the original Wix media asset, without thumbnail resizing/cropping."""
    if not value:
        return ""
    value = html.unescape(value)
    if value.startswith("wix:image://v1/"):
        value = value.split("wix:image://v1/", 1)[1].split("/", 1)[0]
    if not value.startswith(("http:", "https:", "//", "/")):
        value = "https://static.wixstatic.com/media/" + value
    value = urljoin(BASE_URL, value)
    if urlsplit(value).hostname != "static.wixstatic.com" or "/media/" not in value:
        return ""
    return value.split("/v1/", 1)[0].split("?", 1)[0].split("#", 1)[0]


class Fetcher:
    def __init__(self, cache, timeout=45, delay=1.0, refresh=False):
        self.cache = Path(cache)
        self.cache.mkdir(parents=True, exist_ok=True)
        self.timeout, self.delay, self.refresh = timeout, delay, refresh
        self.last_request = 0.0

    def get(self, url):
        path = self.cache / (hashlib.sha256(url.encode()).hexdigest() + ".html")
        if path.exists() and not self.refresh:
            return path.read_text(encoding="utf-8")
        for attempt in range(3):
            time.sleep(max(0.0, self.delay - (time.monotonic() - self.last_request)))
            request = Request(url, headers={"User-Agent": "Mozilla/5.0 (compatible; CatalogueExporter/1.0)",
                                            "Accept-Language": "en-US,en;q=0.9"})
            try:
                self.last_request = time.monotonic()
                with urlopen(request, timeout=self.timeout) as response:
                    if urlsplit(response.url).hostname not in ("www.huijieelectronics.com", "huijieelectronics.com"):
                        raise RuntimeError("Unexpected off-site redirect: " + response.url)
                    text = response.read().decode(response.headers.get_content_charset() or "utf-8", errors="replace")
                if "<html" not in text.lower():
                    raise RuntimeError("Expected HTML, received another response type")
                path.write_text(text, encoding="utf-8")
                return text
            except HTTPError as exc:
                if exc.code not in (429, 500, 502, 503, 504) or attempt == 2:
                    raise
                retry_after = exc.headers.get("Retry-After", "")
                time.sleep(min(30, int(retry_after)) if retry_after.isdigit() else 2 ** (attempt + 1))
            except (URLError, TimeoutError):
                if attempt == 2:
                    raise
                time.sleep(2 ** (attempt + 1))
        raise RuntimeError("Request attempts exhausted: " + url)


def make_soup(text):
    from bs4 import BeautifulSoup
    return BeautifulSoup(text, "html.parser")


def read_listing(soup, origin, category=""):
    products = OrderedDict()
    for anchor in (soup.find("main") or soup).select("a[href]"):
        if not re.fullmatch(r"view\s+more", clean(anchor.get_text(" ")), flags=re.I):
            continue
        url = canonical_url(anchor["href"])
        if not url or len(urlsplit(url).path.strip("/").split("/")) < 2:
            continue
        card = anchor.find_parent(class_="wixui-repeater__item")
        if card is None:
            card = next((p for p in anchor.parents if p.find("img") and len(p.get_text(" ", strip=True)) < 400), None)
        aliases, card_specs, images = [], [], []
        if card:
            lines = [clean(t) for t in card.get_text("\n", strip=True).splitlines() if clean(t)]
            lines = [t for t in lines if not re.fullmatch(r"view\s+more", t, re.I)]
            if lines:
                aliases = [reference(lines[0])]
                card_specs = lines[1:]
            images = list(dict.fromkeys(filter(None, (image_url(i.get("src")) for i in card.select("img")))))
        item = products.setdefault(url, {"url": url, "aliases": [], "card_specs": [], "images": [],
                                         "categories": [], "catalogues": []})
        for key, values in (("aliases", aliases), ("card_specs", card_specs), ("images", images),
                            ("categories", [category] if category else []), ("catalogues", [origin])):
            for value in values:
                if value not in item[key]:
                    item[key].append(value)
    return products


def merge_listing(target, batch):
    for url, entry in batch.items():
        if url not in target:
            target[url] = entry
        else:
            for field in ("aliases", "card_specs", "images", "categories", "catalogues"):
                for value in entry[field]:
                    if value not in target[url][field]:
                        target[url][field].append(value)


def content_lines(soup):
    main = soup.find("main") or soup
    lines = []
    for line in main.get_text("\n", strip=True).splitlines():
        text = clean(line)
        if text.lower() in ("contact us", "send us email", "follow us"):
            break
        if text:
            lines.append(text)
    return lines


def extract_images(soup):
    """Use product DOM assets; Wix warmup JSON may contain unrelated template photos."""
    from bs4 import NavigableString, Tag
    main = soup.find("main") or soup
    images = []
    for node in main.descendants:
        if isinstance(node, NavigableString) and clean(node).lower() == "contact us":
            break
        if not isinstance(node, Tag):
            continue
        candidates = []
        if node.name == "img":
            candidates.append(node.get("src"))
        if node.has_attr("data-image-info"):
            try:
                info = json.loads(node["data-image-info"])
                candidates.append(info.get("imageData", {}).get("uri"))
            except (ValueError, TypeError):
                pass
        for raw in candidates:
            url = image_url(raw)
            if url and url not in images:
                images.append(url)
    return images


def sections_from_lines(lines):
    sections = OrderedDict()
    current = None
    for line in lines:
        label = line.strip(" :").lower()
        if label in ("description", "feature", "features", "dimension and color", "dimensions and color"):
            current = label
            sections.setdefault(current, [])
        elif label in ("product image", "previous", "next"):
            current = None
        elif current:
            sections[current].append(line)
    return sections


def specifications(sections, supplier_ref, category):
    specs = OrderedDict([("brand", "Huijie Electronics"), ("model", supplier_ref), ("product type", category)])
    for section, lines in sections.items():
        unlabelled = []
        for line in lines:
            # Details are sometimes stored as one rich-text line with * bullets.
            parts = re.split(r"\s+\*\s+(?=[A-Za-z][A-Za-z /().-]{0,40}[:：])", line)
            for part in parts:
                part = re.sub(r"^\s*(?:\*|\d+[.)])\s*", "", part).strip()
                match = re.match(r"^([^:：]{1,65})[:：]\s*(.+)$", part)
                if match:
                    key, value = clean(match[1]).lower(), clean(match[2])
                    if key in specs and specs[key] != value:
                        specs[key] += "; " + value
                    else:
                        specs[key] = value
                elif clean(part):
                    unlabelled.append(clean(part))
        if unlabelled:
            specs[section + " details"] = "; ".join(unlabelled)
    # Preserve source values exactly, including typos such as Bluetooth '5.3V'.
    return " | ".join(f"{clean(k).replace('|', '/')}:{clean(v).replace('|', '/')}"
                      for k, v in specs.items() if clean(v))


def walk_schema(node):
    if isinstance(node, list):
        for value in node:
            yield from walk_schema(value)
    elif isinstance(node, dict):
        yield node
        yield from walk_schema(node.get("@graph", []))


def price_info(soup, lines):
    for script in soup.select('script[type="application/ld+json"]'):
        try:
            data = json.loads(script.string or "{}")
        except ValueError:
            continue
        for node in walk_schema(data):
            if node.get("@type") != "Product":
                continue
            offers = node.get("offers", [])
            if isinstance(offers, dict):
                offers = [offers]
            if offers:
                offer = offers[0]
                price = offer.get("price", offer.get("lowPrice"))
                if price is not None:
                    return float(str(price).replace(",", "")), (float(offer["highPrice"]) if offer.get("highPrice") is not None else None), offer.get("priceCurrency", ""), "Published; tax basis not stated"
    # Do not misinterpret wattage, battery capacity or dimensions as prices.
    text = " ".join(lines)
    match = re.search(r"\bPrice\s*[:：]\s*(USD|US\$|HKD|HK\$|CNY|RMB|EUR|GBP|\$|¥|€)\s*([\d,]+(?:\.\d+)?)(?:\s*[-~]\s*([\d,]+(?:\.\d+)?))?", text, re.I)
    if match:
        currencies = {"US$": "USD", "HK$": "HKD", "RMB": "CNY", "€": "EUR"}
        symbol = match[1].upper()
        currency = currencies.get(symbol, symbol if symbol in ("USD", "HKD", "CNY", "EUR", "GBP") else "")
        status = "Published; tax basis not stated" + ("; currency unspecified" if not currency else "")
        return float(match[2].replace(",", "")), float(match[3].replace(",", "")) if match[3] else None, currency, status
    return None, None, "", "Not published"


def parse_product(soup, listing):
    lines = content_lines(soup)
    supplier_ref = ""
    for i, line in enumerate(lines):
        if re.fullmatch(r"(?:mold|model)\s*(?:number|no\.?)\s*[:：]?", line, re.I):
            # Wix can put 'Description:' between the model label and its value.
            # Skip section labels rather than exporting 'Description' as a SKU.
            for candidate in lines[i+1:i+6]:
                if candidate.strip(" :：").lower() in ("description", "feature", "features", "dimension and color"):
                    continue
                if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 ._/-]{1,70}", candidate):
                    supplier_ref = reference(candidate)
                    break
            break
    if not supplier_ref:
        raise RuntimeError("No product model number found; page may not be a detail page")
    prefix = urlsplit(listing["url"]).path.strip("/").split("/")[0]
    category = DETAIL_CATEGORIES.get(prefix) or next(iter(listing["categories"]), "Speakers")
    main = soup.find("main") or soup
    heading = next((clean(h.get_text(" ")) for h in main.select("h1,h2")
                    if clean(h.get_text(" ")) in lines
                    and "speaker" in clean(h.get_text(" ")).lower()), "")
    title = supplier_ref + (" - " + heading if heading and supplier_ref.lower() not in heading.lower() else "")
    images = extract_images(soup)
    if not images and any(same_reference(supplier_ref, a) for a in listing["aliases"]):
        images = listing["images"]
    notes = []
    mismatched = [a for a in listing["aliases"] if not same_reference(a, supplier_ref)]
    if mismatched:
        notes.append("Catalogue cards link different references to this page: " + ", ".join(mismatched) + "; detail model retained")
    if not images:
        notes.append("No product image published")
    sections = sections_from_lines(lines)
    sections = {key: [line for line in values if not same_reference(line, supplier_ref)]
                for key, values in sections.items()}
    if not sections:
        raise RuntimeError("Product description/specification sections missing")
    price, maximum, currency, price_status = price_info(soup, lines)
    return {"Reference": supplier_ref, "Name fr": title, "Reference Supplier": supplier_ref,
            "Price": price, "Price Max": maximum, "Currency": currency, "Price Status": price_status,
            "Brand": "Huijie Electronics", "Caractéristiques": specifications(sections, supplier_ref, category),
            "IMAGE DE COUVERTURE URL": images[0] if images else "", "Image URLs": " | ".join(images),
            "Category": category, "Product Link": listing["url"],
            "Listing References": " | ".join(listing["aliases"]), "Data Notes": " | ".join(notes)}


def farm_product(soup, url):
    """This category describes one system without a model number or detail URL."""
    text = " ".join(content_lines(soup))
    start = text.lower().find("we designed one outdoor speaker")
    if start < 0:
        raise RuntimeError("Farm speaker layout changed; product information not found")
    images = extract_images(soup)
    return {"Reference": "", "Name fr": "Farm Music Speaker", "Reference Supplier": "", "Price": None,
            "Price Max": None, "Currency": "", "Price Status": "Not published", "Brand": "Huijie Electronics",
            "Caractéristiques": "brand:Huijie Electronics | product type:Farm Speakers | system details:" + clean(text[start:]).replace("|", "/"),
            "IMAGE DE COUVERTURE URL": images[0] if images else "", "Image URLs": " | ".join(images),
            "Category": "Farm Speakers", "Product Link": url, "Listing References": "",
            "Data Notes": "Category-only product/system; no model or supplier reference published"}


def export_rows(rows, destination):
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    if not rows:
        raise RuntimeError("No products; existing output was not replaced")
    book = Workbook()
    book.remove(book.active)
    groups = OrderedDict()
    for row in rows:
        groups.setdefault(row["Category"], []).append(row)
    for category, products in groups.items():
        sheet = book.create_sheet(re.sub(r"[\\/*?:\[\]]", "-", category)[:31])
        sheet.append(COLUMNS)
        for row in products:
            values = [row.get(key) for key in COLUMNS]
            sheet.append([ILLEGAL_CHARACTERS_RE.sub("", v)[:32767] if isinstance(v, str) else v for v in values])
            for cell in sheet[sheet.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            sheet.row_dimensions[sheet.max_row].height = min(400, max(48, (len(row["Caractéristiques"]) // 130 + 1) * 14))
        for col, key in enumerate(COLUMNS, 1):
            sheet.column_dimensions[get_column_letter(col)].width = 90 if key in ("Caractéristiques", "Image URLs") else 55 if key in ("Name fr", "Data Notes", "Product Link") else 24
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="243B53")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        sheet.row_dimensions[1].height = 32
        for row in sheet.iter_rows(min_row=2, min_col=4, max_col=5):
            for cell in row:
                cell.number_format = "#,##0.00"
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
    destination = Path(destination).resolve()
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary = destination.with_name(destination.stem + ".tmp.xlsx")
    book.save(temporary)
    temporary.replace(destination)
    return destination


def main():
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--output", default=OUTPUT_FILE)
    parser.add_argument("--limit", type=int, help="Fetch only this many detail pages for a sample")
    parser.add_argument("--delay", type=float, default=1.0)
    parser.add_argument("--timeout", type=int, default=45)
    parser.add_argument("--cache-dir", default="debug/huijie_cache")
    parser.add_argument("--refresh", action="store_true")
    parser.add_argument("--main-only", action="store_true", help="Only use /products; skip linked category pages")
    args = parser.parse_args()
    if args.delay < 0 or args.timeout <= 0 or (args.limit is not None and args.limit <= 0):
        parser.error("Delay must be nonnegative; timeout and limit must be positive")
    try:
        import bs4
        import openpyxl
    except ImportError as exc:
        raise RuntimeError("Install dependencies: python -m pip install beautifulsoup4 openpyxl") from exc
    fetcher = Fetcher(args.cache_dir, args.timeout, args.delay, args.refresh)
    catalogue = make_soup(fetcher.get(START_URL))
    listings = read_listing(catalogue, START_URL)
    if not listings:
        raise RuntimeError("No catalogue products found; the site layout may have changed")
    category_only, failures = [], []
    if not args.main_only:
        linked = {canonical_url(a["href"]) for a in catalogue.select("a[href]")}
        for path, category in CATEGORY_PAGES.items():
            url = BASE_URL + path
            if url not in linked:
                continue
            print("Catalogue:", category, flush=True)
            try:
                soup = make_soup(fetcher.get(url))
                batch = read_listing(soup, url, category)
                merge_listing(listings, batch)
                if not batch and category == "Farm Speakers":
                    category_only.append(farm_product(soup, url))
                elif not batch:
                    raise RuntimeError("No product cards found in category")
            except Exception as exc:
                failures.append({"url": url, "stage": "catalogue", "error": str(exc)})
    print(f"Discovered {len(listings)} unique detail URLs and {len(category_only)} category-only products.", flush=True)
    selected = list(listings.values())[:args.limit] if args.limit else list(listings.values())
    rows = []
    for index, item in enumerate(selected, 1):
        print(f"[{index}/{len(selected)}] {item['url']}", flush=True)
        try:
            rows.append(parse_product(make_soup(fetcher.get(item["url"])), item))
        except Exception as exc:
            failures.append({"url": item["url"], "stage": "product", "error": str(exc)})
    if not args.limit:
        rows.extend(category_only)
    destination = Path(args.output)
    destination.parent.mkdir(parents=True, exist_ok=True)
    if failures:
        errors = destination.with_suffix(".errors.json")
        errors.write_text(json.dumps(failures, ensure_ascii=False, indent=2), encoding="utf-8")
        if rows:
            partial = destination.with_name(destination.stem + ".partial.xlsx")
            export_rows(rows, partial)
            print(f"Saved {len(rows)} successful products to {partial}")
        raise RuntimeError(f"{len(failures)} failures; see {errors}. Full output was not replaced")
    output = export_rows(rows, destination)
    # A data-only checkpoint makes later transformations possible without refetching.
    destination.with_suffix(".json").write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Exported {len(rows)} products -> {output}")
    print(f"Prices not published: {sum(r['Price Status'] == 'Not published' for r in rows)}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        sys.exit(1)
