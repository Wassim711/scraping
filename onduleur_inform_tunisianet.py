import json
import re
import sys
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urljoin, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://www.tunisianet.com.tn/380-onduleur?marques=inform&type=onduleur-on-line"
OUTPUT_FILE = "tunisianet_onduleurs_inform_online.xlsx"
TARGET_BRANDS = {"inform": "Inform"}
MAX_WORKERS = 4
COLUMNS = [
    "Reference", "Name fr", "Meta Title fr", "Meta Description fr", "URL SIMPLIFIÉE",
    "Price Tax Inc", "prix reduit", "Brand", "IMAGE DE COUVERTURE URL", "Image URLs",
    "Caractéristiques", "Reference Supplier",
]
SPEC_ALIASES = {
    "Nombre de prises": ("nombre de prise", "nombre prises"),
    "Ecran": ("affichage", "écran lcd", "display"),
    "Puissance": ("puissance de sortie", "puissance en watts"),
    "Puissance en VA": ("puissance en volts", "puissance apparente", "puissance va", "puissance kva"),
    "Tension d entrée": ("tension d'entrée", "tension entrée", "plage de tension d'entrée", "tension en entrée"),
    "Tension de sortie": ("tension sortie", "tension en sortie"),
    "Interfaces standard": ("interface standard", "interfaces", "interface", "port de communication"),
    "Autonomie Batterie": ("autonomie", "autonomie de la batterie", "autonomie batterie"),
    "Connecteurs": ("connecteur", "connectique"),
    "Fréquence": ("fréquence d'entrée", "fréquence entrée", "plage de fréquence d'entrée", "fréquence de sortie"),
    "Couleur": (),
    "Poids": (),
    "Garantie": (),
}

session = requests.Session()
session.headers.update({"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"})
retry = Retry(total=3, backoff_factor=0.5, status_forcelist=[429, 500, 502, 503, 504])
session.mount("https://", HTTPAdapter(pool_maxsize=MAX_WORKERS, max_retries=retry))


def normalize(text):
    text = unicodedata.normalize("NFKD", text or "")
    return re.sub(r"[^a-z0-9]+", " ", "".join(c for c in text.casefold() if not unicodedata.combining(c))).strip()


def clean(text):
    return re.sub(r"\s+", " ", text or "").strip()


def fetch(url):
    response = session.get(url, timeout=30)
    response.raise_for_status()
    return BeautifulSoup(response.content, "html.parser", from_encoding="utf-8")


def parse_price(text):
    value = re.sub(r"[^\d,.]", "", text)
    if "," in value and "." in value:
        decimal = "," if value.rfind(",") > value.rfind(".") else "."
        value = value.replace("." if decimal == "," else ",", "").replace(decimal, ".")
    else:
        value = value.replace(",", ".")
    try:
        return float(value)
    except ValueError:
        return 0.0


def brand_key(value):
    return normalize(value).replace(" ", "")


def listing_products(soup, url):
    cards = soup.select("#js-product-list article.product-miniature, #js-product-list div.product-miniature")
    if not cards:
        raise ValueError("Product listing not found")
    products = []
    for card in cards:
        link = card.select_one(".product-title a[href]") or card.select_one("a.product-thumbnail[href]")
        if not link:
            continue
        name = clean(link.get_text(" ", strip=True) or link.get("title", ""))
        brand_image = card.select_one(".manufacturer-logo[alt]")
        brand = brand_image.get("alt", "") if brand_image else ""
        key = brand_key(brand)
        if not key:
            key = next((b for b in TARGET_BRANDS if b in brand_key(name)), "")
        if key not in TARGET_BRANDS:
            continue
        image = card.select_one("a.product-thumbnail img")
        price = card.select_one(".product-price-and-shipping .price, span.price")
        ref = card.select_one(".product-reference")
        products.append({
            "url": urljoin(url, link["href"]),
            "name": name,
            "brand": TARGET_BRANDS[key],
            "price": parse_price(price.get_text(" ", strip=True)) if price else 0,
            "reference": clean(ref.get_text(" ", strip=True)).strip("[]") if ref else "",
            "cover": urljoin(url, image.get("data-full-size-image-url") or image.get("src", "")) if image else "",
        })
    return products


def product_data(soup):
    element = soup.select_one("#product-details[data-product]")
    if element:
        try:
            return json.loads(element["data-product"])
        except (ValueError, TypeError):
            pass
    return {}


def extract_images(soup, url, cover):
    images = []
    seen = set()

    def add(value):
        if not value or value.startswith("data:"):
            return
        value = urljoin(url, value)
        if urlsplit(value).scheme not in ("http", "https"):
            return
        match = re.search(r"/(\d+)-[\w-]+/[^/]+\.(?:jpe?g|png|webp)", urlsplit(value).path, re.I)
        key = match.group(1) if match else value.split("?")[0]
        if key not in seen:
            seen.add(key)
            images.append(value)

    main = soup.select_one(".product-cover img, img.js-qv-product-cover, #bigpic")
    if main:
        add(main.get("data-image-large-src") or main.get("data-full-size-image-url") or main.get("src"))
    if not images:
        add(cover)
    for image in soup.select(".product-images img, img.js-thumb, #thumbs_list img"):
        add(image.get("data-image-large-src") or image.get("data-full-size-image-url") or image.get("data-src") or image.get("src"))
    return images


def extract_specs(soup, data, product):
    fields = {}
    for dl in soup.select(".product-features dl.data-sheet"):
        for label in dl.select("dt"):
            value = label.find_next_sibling("dd")
            if value:
                fields[normalize(label.get_text(" ", strip=True))] = clean(value.get_text(", ", strip=True))

    short = soup.select_one("[id^='product-description-short']")
    description = short.get_text(" ", strip=True) if short else ""
    if short:
        for chunk in re.split(r"\s+[-–]\s+", description):
            label, separator, value = chunk.partition(":")
            if separator and value.strip():
                fields.setdefault(normalize(label), clean(value))
            else:
                warranty = re.fullmatch(r"garantie\s+(.+)", chunk.strip(), flags=re.I)
                if warranty:
                    fields.setdefault("garantie", clean(warranty.group(1)))
                for label_pattern, key in (
                    (r"^plage de tension d['’ ]entrée\s+(.+)$", "tension d entree"),
                    (r"^plage de fréquence d['’ ]entrée\s+(.+)$", "frequence d entree"),
                ):
                    match = re.match(label_pattern, chunk.strip(), re.I)
                    if match:
                        fields.setdefault(key, clean(match.group(1)))

    selected = {}
    for label, aliases in SPEC_ALIASES.items():
        for alias in (label, *aliases):
            value = fields.get(normalize(alias))
            if value:
                selected[label] = value
                break
    for label, unit in (("Puissance en VA", r"k?va"), ("Puissance", r"watts?|w")):
        value = selected.get(label, "")
        match = re.search(r"\b\d[\d\s.,]*\s*(?:" + unit + r")\b", value, re.I)
        if not match:
            match = re.search(r"\b\d[\d\s.,]*\s*(?:" + unit + r")\b", description, re.I)
        if match:
            selected[label] = clean(match.group(0))
        elif value and label == "Puissance":
            selected.pop(label)
    if not selected.get("Ecran"):
        display = re.search(r"\b(?:panneau d['’]affichage|écran|affichage)\s+(?:led\s*/\s*lcd|lcd|led)\b", description, re.I)
        if display:
            selected["Ecran"] = clean(display.group(0))
    return " | ".join(f"{key}:{selected[key].replace('|', '/')}" for key in SPEC_ALIASES if selected.get(key))


def build_row(product):
    soup = fetch(product["url"])
    data = product_data(soup)
    images = extract_images(soup, product["url"], product["cover"])
    ref_tag = soup.select_one(".product-reference [itemprop='sku'], .product-reference span, [itemprop='sku']")
    reference = clean(str(data.get("reference") or (ref_tag.get_text(" ", strip=True) if ref_tag else "") or product["reference"]))
    price = product["price"]
    name = product["name"]
    meta = soup.select_one("meta[name='description'][content]")
    row = {
        "Reference": reference, "Name fr": name,
        "Meta Title fr": soup.title.get_text(" ", strip=True) if soup.title else name,
        "Meta Description fr": clean(meta.get("content", "")) if meta else f"{name}, référence {reference}.",
        "URL SIMPLIFIÉE": normalize(name).replace(" ", "-"),
        "Price Tax Inc": round(price * 1.19, 3) if price else None, "prix reduit": price or None,
        "Brand": product["brand"],
        "IMAGE DE COUVERTURE URL": images[0] if images else "",
        "Image URLs": " | ".join(images),
        "Caractéristiques": extract_specs(soup, data, product),
        "Reference Supplier": reference,
    }
    if not reference or not images or not soup.select_one(".product-features, [id^='product-description-short']"):
        raise ValueError("Missing reference, gallery or product specifications")
    return row


def main():
    products, seen, visited = [], set(), set()
    url = BASE_URL
    try:
        while url:
            if url in visited:
                raise RuntimeError("Pagination loop detected")
            visited.add(url)
            print(f"Listing: {url}", flush=True)
            soup = fetch(url)
            found = listing_products(soup, url)
            new = [product for product in found if product["url"] not in seen]
            if not new:
                raise RuntimeError("No new products from the requested brands on the listing page")
            for product in new:
                if product["url"] not in seen:
                    products.append(product)
                    seen.add(product["url"])
            next_link = soup.select_one("#js-product-list nav.pagination a.next[href], #js-product-list nav.pagination a[rel~=next][href]")
            if not next_link:
                break
            target = urlsplit(urljoin(url, next_link["href"]))
            query = dict(parse_qsl(target.query))
            query["marques"] = "inform"
            query["type"] = "onduleur-on-line"
            url = urlunsplit(target._replace(query=urlencode(query)))
    except Exception as exc:
        print(f"Listing failed: {exc}", file=sys.stderr)
        return 1

    rows = [None] * len(products)
    failures = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(build_row, product): (index, product) for index, product in enumerate(products)}
        for future in as_completed(futures):
            index, product = futures[future]
            try:
                rows[index] = future.result()
                print(f"[{index + 1}/{len(products)}] {product['name']}", flush=True)
            except Exception as exc:
                failures.append((product["url"], str(exc)))
                print(f"Failed {product['url']}: {exc}", file=sys.stderr)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Onduleurs Inform On-Line"
    sheet.append(COLUMNS)
    for row in rows:
        if row:
            sheet.append([row.get(column, "") for column in COLUMNS])
    target = Path(OUTPUT_FILE)
    if failures:
        errors = workbook.create_sheet("Fiches incomplètes")
        errors.append(["URL", "Erreur"])
        for error in failures:
            errors.append(error)
        target = target.with_name(target.stem + ".partial" + target.suffix)
    workbook.save(target)
    print(f"Export: {sum(row is not None for row in rows)}/{len(products)} products -> {target}")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
