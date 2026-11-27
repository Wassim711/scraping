import json
import re
import time
import unicodedata

import pandas as pd
import requests
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ---------------- CONFIG ----------------
BASE_URL = "https://tokyostores.tn/58-iphones-neufs"
MAX_PAGES = 1  
OUTPUT_FILE = "tokyo_store_iphones_neufs_P1.xlsx"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
}

REQUEST_DELAY = 1.5  

PRODUCT_CONTAINER_SELECTORS = [
    "article.js-product-miniature",
    "article.product-miniature",
    "div.js-product-miniature",
    "div.product-miniature",
]

DEBUG_SAVE_FAILED_PRODUCT_PAGE = True
_debug_saved_once = False


def select_products(soup):
    for selector in PRODUCT_CONTAINER_SELECTORS:
        found = soup.select(selector)
        if found:
            return found
    return []


def get_soup(url):
    resp = requests.get(url, headers=HEADERS, timeout=20)
    resp.raise_for_status()
    return BeautifulSoup(resp.text, "html.parser")


def get_soup_rendered(url, timeout=20):
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("user-agent=" + HEADERS["User-Agent"])

    driver = webdriver.Chrome(options=options)
    try:
        driver.get(url)
        combined_css = ", ".join(PRODUCT_CONTAINER_SELECTORS + [
            "#product-images",
            ".js-thumb",
            "#product-details",
            "table.table-data-sheet",
            "table.data-sheet",
        ])
        try:
            WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, combined_css))
            )
        except Exception:
            pass  
        html = driver.page_source
    finally:
        driver.quit()

    return BeautifulSoup(html, "html.parser")


def _normalize_url(src):
    if not src:
        return None
    src = src.strip()
    if src.startswith("//"):
        src = "https:" + src
    return src


def _clean_text(text):
    return re.sub(r"\s+", " ", text or "").strip()


# -------------------------------------------------
# LISTING PAGE
# -------------------------------------------------
def extract_name_and_url(product):
    for selector in ["h3.product-title a", "h2.product-title a", "a.product-title"]:
        link = product.select_one(selector)
        if link and link.get("href"):
            return _clean_text(link.get_text()), link.get("href").strip()

    thumb = product.select_one("a.product-thumbnail, a.thumbnail")
    if thumb and thumb.get("href"):
        name = thumb.get("title") or ""
        return _clean_text(name), thumb.get("href").strip()

    return "", ""


def extract_price(product):
    price_tag = product.select_one("span.price")
    price_text = price_tag.get_text(strip=True) if price_tag else "0"
    price_clean = re.sub(r"[^\d,.]", "", price_text).replace(",", ".")
    try:
        return float(price_clean)
    except ValueError:
        return 0.0


def extract_listing_cover_image(product):
    img_tag = product.select_one("a.product-thumbnail img, a.thumbnail img")
    if not img_tag:
        return ""
    src = (
        img_tag.get("data-full-size-image-url")
        or img_tag.get("data-src")
        or img_tag.get("src")
        or ""
    )
    return _normalize_url(src) or ""


# -------------------------------------------------
# PRODUCT PAGE: images
# -------------------------------------------------
def extract_images(soup):
    images = []
    for img in soup.select(
        "img.js-thumb, .js-thumb img, "
        "#product-images img, "
        "img.js-qv-product-cover, "
        "img.image-cover"
    ):
        src = _normalize_url(
            img.get("data-image-large-src")
            or img.get("data-full-size-image-url")
            or img.get("data-src")
            or img.get("src")
        )
        if src and src not in images:
            images.append(src)

    if images:
        return images

    for img in soup.select("img.img-fluid, .thumbnail img, .product-cover img"):
        src = _normalize_url(img.get("data-src") or img.get("src"))
        if src and src not in images:
            images.append(src)

    return images


# -------------------------------------------------
# SPECS / CARACTÉRISTIQUES
# -------------------------------------------------
def _extract_specs_from_table(soup):
    specs = {}
    table = soup.select_one(
        "#product-details table.table-data-sheet, "
        "#product-details table.data-sheet, "
        "table.table-data-sheet, table.data-sheet"
    )
    tables = [table] if table else soup.find_all("table")

    for tbl in tables:
        if not tbl:
            continue
        found_any = False
        for row in tbl.select("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) != 2:
                continue
            label = _clean_text(cells[0].get_text())
            value = _clean_text(cells[1].get_text())
            if label and value:
                specs[label] = value
                found_any = True
        if found_any and table is not None:
            break

    return specs


def _extract_specs_from_list(soup):
    specs = {}
    for dl in soup.select("dl"):
        dts = dl.find_all("dt")
        dds = dl.find_all("dd")
        if dts and len(dts) == len(dds):
            for dt, dd in zip(dts, dds):
                label = _clean_text(dt.get_text())
                value = _clean_text(dd.get_text())
                if label and value:
                    specs[label] = value

    if specs:
        return specs

    for row in soup.select(
        "[class*='caracteristique'] [class*='row'], .product-attribute, .spec-row, "
        ".data-sheet-row, .product-features li"
    ):
        label_el = row.select_one("[class*='label'], .name")
        value_el = row.select_one("[class*='value'], [class*='data']")
        if label_el and value_el:
            label = _clean_text(label_el.get_text())
            value = _clean_text(value_el.get_text())
            if label and value:
                specs[label] = value

    return specs


def extract_specs(soup):
    specs = _extract_specs_from_table(soup)
    if not specs:
        specs = _extract_specs_from_list(soup)
    return specs


# UPDATED WANTED_SPECS WITH BROADER ALIASES AND EXACT REQUESTED OUTPUT FORMAT
WANTED_SPECS = [
    ("Marque", ["marque", "brand", "fabricant"]),
    ("gtin", ["gtin", "ean", "upc", "code barre", "code barres"]),
    ("Modèle smartphone", ["modele smartphone", "modele", "model", "nom du modele", "reference modele"]),
    ("Système d'exploitation", ["systeme d'exploitation", "systeme exploitation", "os", "syst exploitation"]),
    ("Processeur", ["processeur", "cpu", "chipset", "soc", "type de processeur"]),
    ("Référence Processeur", [
        "reference processeur", "ref processeur", "reference du processeur",
        "reference cpu", "modele processeur",
    ]),
    ("Mémoire", ["memoire", "ram", "memoire ram", "memoire vive", "capacite ram"]),
    ("Stockage", [
        "stockage", "capacite de stockage", "capacite stockage",
        "rom", "memoire de stockage", "memoire interne", "capacite",
    ]),
    ("Taille Ecran", ["taille ecran", "taille de l'ecran", "taille d'ecran", "taille de l ecran", "ecran", "affichage"]),
    ("Résolution d'écran", [
        "resolution d'ecran", "resolution ecran", "resolution de l'ecran", "resolution de l ecran", "resolution",
    ]),
    ("Résolution appareil photo", [
        "resolution appareil photo", "appareil photo", "resolution camera",
        "resolution photo", "camera principale", "appareil photo principal", "appareil photo arriere", "appareil arriere", "capteur principal"
    ]),
    ("Appareil Photo Frontale", [
        "appareil photo frontale", "camera frontale", "appareil photo avant", "camera avant", "camera selfie", "appareil avant"
    ]),
    ("Nombre De SIM", ["nombre de sim", "nombre sim", "sim", "type de sim", "cartes sim", "nombre de puces"]),
    ("Capacité de la Batterie", ["capacite de la batterie", "capacite batterie", "batterie", "autonomie"]),
    ("Couleur", ["couleur", "couleurs", "coloris"]),
    ("Garantie", ["garantie", "duree de garantie"]),
]


def _normalize_label(text):
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = text.lower()
    text = re.sub(r"[^a-z0-9\s]", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _format_resolution(raw_value):
    match = re.search(r"(\d{3,4})\s*[x×X]\s*(\d{3,4})", raw_value)
    if match:
        return f"{match.group(1)} x {match.group(2)} pixels"
    return raw_value


def filter_and_order_specs(specs):
    normalized_specs = {_normalize_label(label): value for label, value in specs.items()}
    result = []
    
    for canonical_label, aliases in WANTED_SPECS:
        normalized_aliases = [_normalize_label(alias) for alias in aliases]
        match_value = None

        for norm_label, value in normalized_specs.items():
            if norm_label in normalized_aliases:
                match_value = value
                break

        if match_value is None:
            for norm_label, value in normalized_specs.items():
                if any(alias in norm_label for alias in normalized_aliases):
                    match_value = value
                    break

        if match_value:
            if canonical_label == "Résolution d'écran":
                match_value = _format_resolution(match_value)
            result.append((canonical_label, match_value))

    return result


def format_specs(specs):
    filtered = filter_and_order_specs(specs)
    return " | ".join(f"{label}: {value}" for label, value in filtered)


# -------------------------------------------------
# PRODUCT PAGE: reference (SKU) + brand
# -------------------------------------------------
def extract_reference(soup, product_url):
    sku_tag = soup.select_one('[itemprop="sku"]')
    if sku_tag and _clean_text(sku_tag.get_text()):
        return _clean_text(sku_tag.get_text())

    ref_block = soup.select_one(".product-reference")
    if ref_block:
        text = _clean_text(ref_block.get_text())
        text = re.sub(r"(?i)^r[ée]f[ée]rence\s*:?\s*", "", text)
        if text:
            return text

    match = re.search(r"/(\d+)-[^/]+\.html", product_url)
    return match.group(1) if match else ""


def extract_brand(soup):
    manufacturer_tag = soup.select_one('[itemprop="brand"], .product-manufacturer a, a[href*="/brand/"]')
    if manufacturer_tag:
        text = _clean_text(manufacturer_tag.get_text()) or _clean_text(manufacturer_tag.get("content", ""))
        if text:
            return text
    return ""


def get_product_details(product_url):
    global _debug_saved_once
    images, specs, reference, brand = [], {}, "", ""
    try:
        soup = get_soup(product_url)
        images = extract_images(soup)
        specs = extract_specs(soup)
        reference = extract_reference(soup, product_url)
        brand = extract_brand(soup)

        if not images or not specs:
            soup = get_soup_rendered(product_url)
            if not images:
                images = extract_images(soup)
            if not specs:
                specs = extract_specs(soup)
            if not reference:
                reference = extract_reference(soup, product_url)
            if not brand:
                brand = extract_brand(soup)

        if (not images or not specs) and DEBUG_SAVE_FAILED_PRODUCT_PAGE and not _debug_saved_once:
            with open("debug_product_page.html", "w", encoding="utf-8") as f:
                f.write(soup.prettify())
            _debug_saved_once = True
            print(f"  -> Images ou specs manquantes, HTML sauvegardé dans debug_product_page.html ({product_url})")

    except Exception as e:
        print("Erreur détails produit :", product_url, e)

    return images, specs, reference, brand


# -------------------------------------------------
# SCRAPE THE CATEGORY PAGE(S)
# -------------------------------------------------
rows = []
_debug_category_saved = False

for page_num in range(1, MAX_PAGES + 1):
    page_url = BASE_URL if page_num == 1 else f"{BASE_URL}?page={page_num}"
    print(f"Fetching {page_url}")

    soup = get_soup(page_url)
    products = select_products(soup)

    if not products:
        print("Données absentes du HTML brut -> rendu JS requis, chargement via navigateur...")
        soup = get_soup_rendered(page_url)
        products = select_products(soup)

    print(f"{len(products)} produit(s) trouvé(s) sur la page {page_num}")

    if not products:
        if not _debug_category_saved:
            with open("debug_category_page.html", "w", encoding="utf-8") as f:
                f.write(soup.prettify())
            _debug_category_saved = True
            print("Aucun produit détecté -> HTML sauvegardé dans debug_category_page.html pour inspection")
        break  

    for product in products:
        try:
            name, product_url = extract_name_and_url(product)
            if not product_url:
                continue
            product_url = _normalize_url(product_url) or product_url

            price = extract_price(product)
            image_cover_listing = extract_listing_cover_image(product)

            time.sleep(REQUEST_DELAY)
            images_list, specs_dict, reference, brand = get_product_details(product_url)
            
            print(f"\n{reference} - {name}")
            # THIS LINE WILL HELP YOU DEBUG ANY REMAINING MISSING SPECS
            print("  -> RAW SPECS TROUVÉES SUR LE SITE :", specs_dict) 

            row = {
                "Reference": reference,
                "Name fr": name,
                "Meta Title fr": name,
                "Meta Description fr": f"{name}, référence {reference}, prix {price} DT en Tunisie.",
                "URL SIMPLIFIÉE": re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-"),
                "Price Tax Inc": round(price * 1.19, 3),
                "prix reduit": price,
                "Brand": brand,
                "IMAGE DE COUVERTURE URL": images_list[0] if images_list else image_cover_listing,
                "Image URLs": " | ".join(images_list) if images_list else image_cover_listing,
                "Caractéristiques": format_specs(specs_dict),
                "Reference Supplier": reference,
            }

            rows.append(row)
            print(f"  -> {len(images_list)} image(s), Caractéristiques formatées: {row['Caractéristiques']}")

        except Exception as e:
            print("Erreur produit :", e)

# -------------------------------------------------
# EXPORT
# -------------------------------------------------
df = pd.DataFrame(rows)
df.to_excel(OUTPUT_FILE, index=False)
print(f"\nExport terminé : {len(rows)} produits")