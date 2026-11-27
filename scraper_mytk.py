import json
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import requests
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ---------------- CONFIG ----------------
BASE_URL = "https://www.mytek.tn/smartphone.html?categoryId=82&p=1&filter%5Bmanufacturer%5D=15877"
OUTPUT_FILE = "mytek_honor_smartphones.xlsx"
DEFAULT_BRAND = "HONOR"
MAX_PAGES = 5  # safety limit for pagination
MAX_WORKERS = 6  # concurrency for fetching product details

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
}

REQUEST_DELAY = 0.5

PRODUCT_CONTAINER_SELECTORS = [
    "div.product-container",
    "div.card-body",
    "div.product-item-info",
]

# Side container selectors (if specs or badges are rendered there)
SIDE_CONTAINER_SELECTORS = [
    ".product-info-main",
    ".product-info-price",
    ".product-main-info",
    ".product-info",
    ".product-shop",
]

# Keywords to strictly exclude for disponibilité / availability / stock
DISALLOWED_SPEC_KEYWORDS = ["disponib", "availab", "stock"]

# Preferred ordering for smartphone specifications
PREFERRED_SPECS_ORDER = [
    "Marque",
    "Modèle Smartphone",
    "Modèle",
    "gtin",
    "Système d'exploitation",
    "Processeur",
    "Type Processeur",
    "Référence Processeur",
    "Fréquence Processeur",
    "Mémoire",
    "Stockage",
    "Taille de l'écran",
    "Ecran",
    "Résolution d'écrans",
    "Ecran Tactile",
    "Résolution appareil photo",
    "Appareil Photo Frontale",
    "Double Caméra",
    "Nombre de SIM",
    "Réseaux Mobiles",
    "Capacité de la Batterie",
    "Capteurs",
    "Bluetooth",
    "Radio FM",
    "Couleur",
    "Garantie",
]


def _normalize_url(src):
    if not src:
        return None
    src = src.strip()
    if src.startswith("data:"):
        return None
    if src.startswith("//"):
        src = "https:" + src
    return src


def _clean_text(text):
    return re.sub(r"\s+", " ", text or "").strip()


def _normalize_label(text):
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = text.lower()
    text = re.sub(r"[^a-z0-9\s]", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def _is_disallowed_spec(label):
    norm = _normalize_label(label)
    return any(kw in norm for kw in DISALLOWED_SPEC_KEYWORDS)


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
        try:
            WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "a.product-item-link"))
            )
        except Exception:
            pass
        time.sleep(2)
        html = driver.page_source
    finally:
        driver.quit()

    return BeautifulSoup(html, "html.parser")


# -------------------------------------------------
# IMAGES (All product images)
# -------------------------------------------------
def extract_images(html_text, soup):
    """Extract all full-size original product images from HTML and attributes."""
    images = []

    # 1. Direct Regex scan for full-size catalog product images (fastest and most complete)
    matches = re.findall(
        r'https?://(?:www\.)?mytek\.tn/media/catalog/product/[^\s"\'<>]+\.(?:jpg|jpeg|png|webp)',
        html_text,
        re.IGNORECASE,
    )
    for m in matches:
        if "/cache/" not in m and m not in images:
            images.append(m)

    # 2. Extract from gallery placeholder JSON if present
    gallery_div = soup.select_one('[data-gallery-role="gallery-placeholder"]')
    if gallery_div and gallery_div.get("data-mage-init"):
        try:
            data = json.loads(gallery_div["data-mage-init"])
            gallery_data = data.get("mage/gallery/gallery", {}).get("data", [])
            for item in gallery_data:
                src = _normalize_url(item.get("full") or item.get("img"))
                if src and "/cache/" not in src and src not in images:
                    images.append(src)
        except (json.JSONDecodeError, AttributeError):
            pass

    # 3. Extract from HTML elements (link[itemprop=image], span[data-image], img tags)
    for el in soup.select("link[itemprop='image'], span[data-image], meta[property='og:image']"):
        src = _normalize_url(el.get("href") or el.get("data-image") or el.get("content"))
        if src and "catalog/product" in src and "/cache/" not in src and src not in images:
            images.append(src)

    for img in soup.select(".fotorama__img, .gallery-placeholder__image, .product-image-photo, img"):
        if img.find_parent(class_=re.compile(r"fotorama__nav")):
            continue
        src = _normalize_url(img.get("data-full") or img.get("src") or img.get("data-src") or img.get("data-image"))
        if src and "catalog/product" in src and "/cache/" not in src and src not in images:
            images.append(src)

    return images


# -------------------------------------------------
# SPECS / CARACTÉRISTIQUES (Excluding Disponibilité)
# -------------------------------------------------
def extract_specs(soup):
    """Extract all technical specifications from the table and side containers,
    strictly omitting any availability / stock information."""
    specs = {}

    # 1. Main specs table
    table = soup.select_one("#product-attribute-specs-table, table.additional-attributes")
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
                if not _is_disallowed_spec(label):
                    specs.setdefault(label, value)
                    found_any = True
        if found_any and table is not None:
            break

    # 2. Definition lists or attribute rows (fallback)
    for dl in soup.select("dl"):
        dts = dl.find_all("dt")
        dds = dl.find_all("dd")
        if dts and len(dts) == len(dds):
            for dt, dd in zip(dts, dds):
                label = _clean_text(dt.get_text())
                value = _clean_text(dd.get_text())
                if label and value and not _is_disallowed_spec(label):
                    specs.setdefault(label, value)

    for row in soup.select("[class*='caracteristique'] [class*='row'], .product-attribute, .spec-row"):
        label_el = row.select_one("[class*='label']")
        value_el = row.select_one("[class*='value'], [class*='data']")
        if label_el and value_el:
            label = _clean_text(label_el.get_text())
            value = _clean_text(value_el.get_text())
            if label and value and not _is_disallowed_spec(label):
                specs.setdefault(label, value)

    # 3. Side container key-values (if any)
    container = None
    for sel in SIDE_CONTAINER_SELECTORS:
        container = soup.select_one(sel)
        if container:
            break
    if container:
        for row in container.select("li, tr, p, div"):
            children = [c for c in row.find_all(True, recursive=False)]
            label = value = ""
            if len(children) == 2:
                label = _clean_text(children[0].get_text()).rstrip(":").strip()
                value = _clean_text(children[1].get_text())
            if not (label and value):
                text = _clean_text(row.get_text(" "))
                if ":" in text and len(children) <= 2:
                    label, value = [p.strip() for p in text.split(":", 1)]

            if label and value and len(label) <= 40 and len(value) <= 200:
                if not _is_disallowed_spec(label):
                    specs.setdefault(label, value)

    return specs


def format_specs(specs):
    """Format all specs into a clean 'Label:Value | ...' string,
    prioritizing common smartphone specs and keeping all remaining ones.
    Disponibilité is strictly excluded."""
    ordered = []
    used_keys = set()

    normalized_map = {}
    for k, v in specs.items():
        if not _is_disallowed_spec(k):
            normalized_map[_normalize_label(k)] = (k, v)

    # Add preferred specs in logical order
    for pref in PREFERRED_SPECS_ORDER:
        norm_pref = _normalize_label(pref)
        if norm_pref in normalized_map and norm_pref not in used_keys:
            orig_k, val = normalized_map[norm_pref]
            ordered.append(f"{orig_k}:{val}")
            used_keys.add(norm_pref)

    # Add all remaining specs without discarding any
    for norm_k, (orig_k, val) in normalized_map.items():
        if norm_k not in used_keys:
            ordered.append(f"{orig_k}:{val}")
            used_keys.add(norm_k)

    return " | ".join(ordered)


# -------------------------------------------------
# FETCH + EXTRACT PRODUCT DETAILS
# -------------------------------------------------
def get_product_details(product_url):
    images, specs = [], {}
    try:
        resp = requests.get(product_url, headers=HEADERS, timeout=20)
        resp.raise_for_status()
        html_text = resp.text
        soup = BeautifulSoup(html_text, "html.parser")

        images = extract_images(html_text, soup)
        specs = extract_specs(soup)

        # Fallback to browser rendering only if images or specs are completely empty
        if not images or not specs:
            soup_r = get_soup_rendered(product_url)
            images_r = extract_images(str(soup_r), soup_r)
            specs_r = extract_specs(soup_r)
            if len(images_r) > len(images):
                images = images_r
            for k, v in specs_r.items():
                specs.setdefault(k, v)

    except Exception as e:
        print(f"Erreur détails produit ({product_url}) : {e}")

    return images, specs


# -------------------------------------------------
# CATEGORY PAGES (with pagination)
# -------------------------------------------------
def page_url(page):
    return re.sub(r"([?&]p=)\d+", rf"\g<1>{page}", BASE_URL)


def get_category_products(url):
    """Retrieve all product card elements with actual links using headless browser rendering."""
    soup = get_soup_rendered(url)
    cards = soup.select("div.product-container")
    if not cards:
        cards = soup.select("div.card-body, div.product-item-info")
    real = [c for c in cards if c.select_one("a.product-item-link")]
    print(f"Produits trouvés sur la page : {len(real)}")
    return real


def process_product(product):
    link = product.select_one("a.product-item-link")
    if not link:
        return None
    product_url = link.get("href", "").strip()
    if not product_url:
        return None

    name = link.get_text(strip=True)

    sku_tag = product.select_one("div.sku, .sku")
    reference = ""
    if sku_tag:
        reference = sku_tag.get_text(strip=True).replace("[", "").replace("]", "").strip()

    price_tag = product.select_one("span.final-price, span.price, [data-price-type='finalPrice'] .price")
    price_text = price_tag.get_text(strip=True) if price_tag else "0"
    price_clean = re.sub(r"[^\d,.]", "", price_text).replace(",", ".")
    try:
        price = float(price_clean)
    except ValueError:
        price = 0.0

    img_tag = product.select_one("div.product-item-photo img, img.product-image-photo, img")
    image_cover = img_tag.get("src", "") if img_tag else ""

    brand_tag = product.select_one("div.brand img")
    brand = brand_tag.get("alt", "").strip() if brand_tag else ""
    brand = brand or DEFAULT_BRAND

    images_list, specs_dict = get_product_details(product_url)
    specs_dict.setdefault("Marque", brand)

    # Fallback for reference if not on card
    if not reference:
        reference = specs_dict.get("gtin", "")

    row = {
        "Reference": reference,
        "Name fr": name,
        "Meta Title fr": name,
        "Meta Description fr": f"{name}, référence {reference}, prix {price} DT en Tunisie.",
        "URL SIMPLIFIÉE": re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-"),
        "Price Tax Inc": round(price * 1.19, 3),
        "prix reduit": price,
        "Brand": brand,
        "IMAGE DE COUVERTURE URL": images_list[0] if images_list else image_cover,
        "Image URLs": " | ".join(images_list) if images_list else image_cover,
        "Caractéristiques": format_specs(specs_dict),
        "Reference Supplier": reference,
    }
    print(f"  [+] {reference} - {name} ({len(images_list)} image(s), {len(specs_dict)} spec(s))")
    return row


def main():
    rows = []
    seen_urls = set()

    for page in range(1, MAX_PAGES + 1):
        url = page_url(page)
        print(f"\n--- Récupération page {page} : {url} ---")
        products = get_category_products(url)

        new_products = []
        for p in products:
            link = p.select_one("a.product-item-link")
            href = link.get("href", "").strip() if link else ""
            if href and href not in seen_urls:
                seen_urls.add(href)
                new_products.append(p)

        if not new_products:
            print("Plus de nouveaux produits trouvés, fin de la pagination.")
            break

        print(f"Extraction des fiches ({len(new_products)} produits)...")
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = [executor.submit(process_product, p) for p in new_products]
            for future in as_completed(futures):
                try:
                    res = future.result()
                    if res:
                        rows.append(res)
                except Exception as e:
                    print("Erreur traitement produit :", e)

        time.sleep(REQUEST_DELAY)

    # -------------------------------------------------
    # EXPORT
    # -------------------------------------------------
    if rows:
        df = pd.DataFrame(rows)
        if "Reference" in df.columns:
            df = df.drop_duplicates(subset=["Reference"], keep="first")
        save_path = OUTPUT_FILE
        try:
            df.to_excel(save_path, index=False)
        except PermissionError:
            save_path = f"mytek_honor_smartphones_{int(time.time())}.xlsx"
            df.to_excel(save_path, index=False)
            print(f"\nNote: '{OUTPUT_FILE}' est actuellement ouvert dans un autre programme.")
            print(f"Le fichier a été enregistré sous : '{save_path}'")
        print(f"\n==================================================")
        print(f"Export terminé avec succès : {len(df)} produits -> {save_path}")
        print(f"==================================================")
    else:
        print("\nAucun produit extrait.")


if __name__ == "__main__":
    main()