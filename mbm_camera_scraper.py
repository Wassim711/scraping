import re
import sys
import time
import unicodedata
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE

BASE_URL = "https://mbm-tn.com/113-camera?q=Marque-DAHUA-HIKVISION"
OUTPUT_FILE = "mbm_cameras.xlsx"
REQUEST_DELAY = 0.5

session = requests.Session()
session.headers.update({"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/124.0 Safari/537.36"})

SPEC_ALIASES = {
    "Marque": ("marque", "fabricant", "brand"),
    "Vision nocturne": ("vision nocturne", "vision de nuit", "jour nuit", "distance infrarouge", "distance"),
    "Réseau": ("reseau", "connectivite reseau", "connexion reseau"),
    "Résolution appareil photo": ("resolution appareil photo", "resolution", "resolution camera"),
    "Vidéo": ("video", "compression video", "format video"),
    "Usage": ("usage", "utilisation"),
    "Étanchéité": ("etancheite", "indice de protection", "protection"),
    "Rotation": ("rotation", "angle de rotation"),
    "Audio": ("audio",),
}


def clean(value):
    return re.sub(r"\s+", " ", value or "").strip()


def normalize(value):
    value = unicodedata.normalize("NFKD", value or "")
    value = "".join(c for c in value if not unicodedata.combining(c))
    return re.sub(r"[^a-z0-9]+", " ", value.lower()).strip()


def get_soup(url):
    response = session.get(url, timeout=30)
    response.raise_for_status()
    return BeautifulSoup(response.content, "html.parser")


def extract_specs(soup, brand):
    raw = {}
    for dl in soup.select("dl.data-sheet"):
        for dt in dl.select("dt"):
            dd = dt.find_next_sibling("dd")
            if dd:
                raw.setdefault(normalize(dt.get_text(" ", strip=True)), clean(dd.get_text(" ", strip=True)))
    for row in soup.select("table tr"):
        cells = row.find_all(["th", "td"], recursive=False)
        if len(cells) == 2:
            raw.setdefault(normalize(cells[0].get_text(" ", strip=True)), clean(cells[1].get_text(" ", strip=True)))
    for item in soup.select("[id^='product-description'] li, .product-description li, #description li"):
        text = clean(item.get_text(" ", strip=True))
        if ":" in text:
            label, value = text.split(":", 1)
            raw.setdefault(normalize(label), clean(value))

    if brand:
        raw.setdefault("marque", brand)
    selected = []
    for label, aliases in SPEC_ALIASES.items():
        for alias in aliases:
            value = raw.get(normalize(alias), "")
            if value and normalize(value) not in ("non renseigne", "n a", "autre"):
                selected.append(f"{label}:{value}")
                break
    return " | ".join(selected)


def process_product(card):
    link = card.select_one(".product-title a[href]")
    if not link:
        raise ValueError("Lien produit introuvable")
    url = urljoin(BASE_URL, link["href"])
    name = clean(link.get_text(" ", strip=True))
    soup = get_soup(url)
    reference_el = soup.select_one(".product-reference [itemprop='sku'], .product-reference span")
    reference = clean(reference_el.get_text(" ", strip=True)) if reference_el else ""
    brand_el = soup.select_one(".product-manufacturer img[alt]")
    brand = clean(brand_el.get("alt", "")) if brand_el else ""
    if not brand:
        match = re.search(r"\b(DAHUA|HIKVISION)\b", name, re.I)
        brand = match.group(1).upper() if match else ""

    price_el = card.select_one(".product-price-and-shipping .price")
    price_text = clean(price_el.get_text()) if price_el else ""
    price_text = re.sub(r"[^\d,.]", "", price_text).replace(",", ".")
    try:
        price = float(price_text)
    except ValueError:
        price = 0.0
    images = []
    for img in soup.select(".product-images img, img.js-qv-product-cover"):
        src = img.get("data-image-large-src") or img.get("src")
        if src and not src.startswith("data:"):
            src = urljoin(url, src)
            if src not in images:
                images.append(src)
    if not images:
        image = card.select_one(".product-thumbnail img")
        if image and image.get("src"):
            images.append(urljoin(url, image["src"]))

    return {
        "Reference": reference,
        "Name fr": name,
        "Meta Title fr": name,
        "Meta Description fr": f"{name}, référence {reference}, prix {price} DT en Tunisie.",
        "URL SIMPLIFIÉE": normalize(name).replace(" ", "-"),
        "Price Tax Inc": round(price * 1.19, 3),
        "prix reduit": price,
        "Brand": brand,
        "IMAGE DE COUVERTURE URL": images[0] if images else "",
        "Image URLs": " | ".join(images),
        "Caractéristiques": extract_specs(soup, brand),
        "Reference Supplier": reference,
    }


def main():
    rows, failures, seen_products, seen_pages = [], [], set(), set()
    url = BASE_URL
    while url:
        if url in seen_pages:
            failures.append(f"Pagination répétée : {url}")
            break
        seen_pages.add(url)
        try:
            soup = get_soup(url)
            cards = soup.select("article.product-miniature")
            if not cards:
                raise ValueError("Aucun produit trouvé sur la page")
            for card in cards:
                link = card.select_one(".product-title a[href]")
                if not link:
                    continue
                product_url = urljoin(url, link["href"])
                if product_url in seen_products:
                    continue
                seen_products.add(product_url)
                try:
                    rows.append(process_product(card))
                    print(f"{len(rows)} : {rows[-1]['Name fr']}")
                except Exception as exc:
                    failures.append(f"{product_url}: {exc}")
                time.sleep(REQUEST_DELAY)
            next_link = soup.select_one("a[rel~='next'][href], a.next.js-search-link[href]")
            url = urljoin(url, next_link["href"]) if next_link else None
        except Exception as exc:
            failures.append(f"{url}: {exc}")
            break

    if rows:
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Caméras MBM"
        columns = list(rows[0])
        sheet.append(columns)
        for row in rows:
            sheet.append([ILLEGAL_CHARACTERS_RE.sub("", value) if isinstance(value, str) else value for value in (row[c] for c in columns)])
        filename = OUTPUT_FILE
        if failures:
            filename = OUTPUT_FILE.replace(".xlsx", ".partial.xlsx")
            errors = workbook.create_sheet("Fiches incomplètes")
            errors.append(["Erreur"])
            for failure in failures:
                errors.append([ILLEGAL_CHARACTERS_RE.sub("", failure)])
        workbook.save(filename)
        print(f"Export : {len(rows)} produits -> {filename}")
    for failure in failures:
        print(failure, file=sys.stderr)
    return 1 if failures or not rows else 0


if __name__ == "__main__":
    sys.exit(main())
