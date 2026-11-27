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
BASE_URL = "https://spacenet.tn/module/ambjolisearch/jolisearch?search_query=xiaomi&submit_search=&marques=xiaomi"
OUTPUT_FILE = "spacenet_xiaomi.xlsx"
DEFAULT_BRAND = "xiaomi"
MAX_PAGES = 2

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
}

REQUEST_DELAY = 1.5

# Configuration de la session pour maintenir les cookies entre les requêtes[cite: 1]
session = requests.Session()
session.headers.update(HEADERS)

# Sélecteurs élargis pour cibler presque toutes les variations de PrestaShop / JoliSearch[cite: 1]
PRODUCT_CONTAINER_SELECTORS = [
    "article.product-miniature",
    ".js-product-miniature",
    "div.item-product",
    "div.ajax_block_product",
    "li.ajax_block_product",
    "div.product-container",
    "div.thumbnail-container",
    ".product-list-item",
    ".jolisearch-result",
    ".products > div",
    ".products > article"
]

SIDE_CONTAINER_SELECTORS = [
    ".product-information",
    ".product-prices",
    ".product-reference",
    ".product-actions",
]

DEBUG_SAVE_FAILED_PRODUCT_PAGE = True
_debug_saved_once = False
_debug_unmatched_printed = False


def select_products(soup):
    # 1. Essayer de trouver le conteneur principal de la liste[cite: 1]
    list_wrapper = soup.select_one('#js-product-list .products, .product_list, #products, .jolisearch-results')
    if list_wrapper:
        items = list_wrapper.select('article, li.ajax_block_product, div.ajax_block_product, .item, .product-miniature')
        if items:
            return items
            
    # 2. Solution de repli avec la liste des sélecteurs[cite: 1]
    for selector in PRODUCT_CONTAINER_SELECTORS:
        found = soup.select(selector)
        if found:
            return found
            
    return []


def get_soup(url):
    resp = session.get(url, timeout=20)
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
        combined_css = ", ".join(PRODUCT_CONTAINER_SELECTORS + SIDE_CONTAINER_SELECTORS + [
            ".product-images img",
            "img.js-qv-product-cover",
            "table.table-data-sheet",
            "section.product-features",
        ])
        try:
            WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, combined_css))
            )
        except Exception:
            pass
        time.sleep(1.5)
        html = driver.page_source
    finally:
        driver.quit()

    return BeautifulSoup(html, "html.parser")


def _normalize_url(src):
    if not src:
        return None
    src = src.strip()
    if src.startswith("data:"):
        return None
    if src.startswith("//"):
        src = "https:" + src
    elif src.startswith("/"):
        src = "https://spacenet.tn" + src
    return src


def _clean_text(text):
    return re.sub(r"\s+", " ", text or "").strip()


# -------------------------------------------------
# IMAGES
# -------------------------------------------------
def _extract_from_img_tags(soup):
    images = []
    for img in soup.select(".product-images img, img.js-qv-product-cover, #bigpic"):
        src = _normalize_url(img.get("data-image-large-src") or img.get("src"))
        if src and src not in images:
            images.append(src)
    return images


def extract_images(soup):
    return _extract_from_img_tags(soup)


# -------------------------------------------------
# SPECS / CARACTÉRISTIQUES
# -------------------------------------------------
def _extract_specs_from_table(soup):
    specs = {}
    table = soup.select_one("table.table-data-sheet, table.table-bordered")
    tables = [table] if table else soup.find_all("table")

    for tbl in tables:
        if not tbl:
            continue
        for row in tbl.select("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) == 2:
                label = _clean_text(cells[0].get_text())
                value = _clean_text(cells[1].get_text())
                if label and value:
                    specs[label] = value
    return specs


def _extract_specs_from_list(soup):
    specs = {}
    for dl in soup.select("dl.data-sheet"):
        dts = dl.find_all("dt")
        dds = dl.find_all("dd")
        if dts and len(dts) == len(dds):
            for dt, dd in zip(dts, dds):
                label = _clean_text(dt.get_text())
                value = _clean_text(dd.get_text())
                if label and value:
                    specs[label] = value
    return specs


AVAILABILITY_RE = re.compile(
    r"(en stock|rupture(?: de stock)?|épuisé|epuise|sur commande|indisponible|disponible|arrivage)",
    re.I,
)

def extract_availability(soup):
    for sel in [
        "#product-availability",
        ".product-availability",
        "span.availability",
    ]:
        el = soup.select_one(sel)
        if el:
            text = _clean_text(el.get_text())
            if text and len(text) < 60:
                m = AVAILABILITY_RE.search(text)
                return m.group(1).capitalize() if m else text
    return ""


def extract_specs(soup):
    specs = {}
    for extractor in (_extract_specs_from_table, _extract_specs_from_list):
        for label, value in extractor(soup).items():
            specs.setdefault(label, value)

    has_availability = any(_normalize_label(k) in ("disponibilite", "availability") for k in specs)
    if not has_availability:
        availability = extract_availability(soup)
        if availability:
            specs["DISPONIBILITÉ"] = availability
            
    ref_el = soup.select_one(".product-reference span")
    if ref_el:
        specs.setdefault("Reference", _clean_text(ref_el.get_text()))
        
    return specs


WANTED_SPECS = [
    ("DISPONIBILITÉ", ["disponibilite", "availability"]),
    ("Reference", ["reference", "sku"]),
    ("Marque", ["marque", "brand"]),
    ("Modèle", ["modele", "model"]),
    ("Système d'exploitation", ["systeme dexploitation", "systeme exploitation", "os", "operating system"]),
    ("Taille de l'écran", ["taille de lecran", "taille ecran", "diagonale ecran", "taille de l ecran"]),
    ("Ecran", ["ecran", "type decran", "type ecran", "affichage", "display", "dalle"]),
    ("Résolution d'écrans", ["resolution decrans", "resolution decran", "resolution ecran", "resolution", "resolution de lecran"]),
    ("Processeur", ["processeur", "cpu", "puce", "chip", "chipset"]),
    ("Mémoire", ["memoire", "memoire vive", "ram", "memoire ram"]),
    ("Stockage", ["stockage", "capacite de stockage", "capacite stockage", "memoire de stockage", "memoire interne", "rom"]),
    ("Connectivité Sans Fil", ["connectivite sans fil", "connectivite", "sans fil", "technologie de connexion", "wifi"]),
    ("Bluetooth", ["bluetooth", "version bluetooth"]),
    ("Dimensions", ["dimensions", "dimension", "taille de lappareil", "dimensions de lappareil"]),
    ("Poids", ["poids", "poids de lappareil"]),
    ("Couleur", ["couleur", "couleurs", "color"]),
    ("Garantie", ["garantie", "warranty"]),
]


def _normalize_label(text):
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = text.lower()
    text = re.sub(r"[^a-z0-9\s]", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def filter_and_order_specs(specs):
    global _debug_unmatched_printed
    normalized_specs = {_normalize_label(label): value for label, value in specs.items()}
    used = set()
    result = []
    for canonical_label, aliases in WANTED_SPECS:
        normalized_aliases = {_normalize_label(a) for a in aliases}
        normalized_aliases.add(_normalize_label(canonical_label))

        for norm_label, value in normalized_specs.items():
            if norm_label in normalized_aliases and value:
                result.append((canonical_label, value))
                used.add(norm_label)
                break

    if not _debug_unmatched_printed and specs:
        unmatched = [k for k in specs if _normalize_label(k) not in used]
        if unmatched:
            print("  -> Labels trouvés mais non utilisés (ajoutez des alias si besoin) :", unmatched)
        _debug_unmatched_printed = True

    return result


def format_specs(specs):
    filtered = filter_and_order_specs(specs)
    return " | ".join(f"{label}:{value}" for label, value in filtered)


# -------------------------------------------------
# FETCH + EXTRACT
# -------------------------------------------------
def get_product_details(product_url):
    global _debug_saved_once
    images, specs = [], {}
    try:
        soup = get_soup(product_url)
        images = extract_images(soup)
        specs = extract_specs(soup)

        if len(images) < 1 or len(specs) < 2:
            soup_r = get_soup_rendered(product_url)
            images_r = extract_images(soup_r)
            specs_r = extract_specs(soup_r)
            if len(images_r) > len(images):
                images = images_r
            for k, v in specs_r.items():
                specs.setdefault(k, v)
            soup = soup_r

        if (not images or not specs) and DEBUG_SAVE_FAILED_PRODUCT_PAGE and not _debug_saved_once:
            with open("debug_product_page.html", "w", encoding="utf-8") as f:
                f.write(soup.prettify())
            _debug_saved_once = True
            print(f"  -> HTML sauvegardé dans debug_product_page.html ({product_url})")

    except Exception as e:
        print("Erreur détails produit :", product_url, e)

    return images, specs


# -------------------------------------------------
# CATEGORY PAGES (with pagination)
# -------------------------------------------------
def page_url(page):
    if page == 1:
        return BASE_URL
        
    if "&page=" in BASE_URL or "?page=" in BASE_URL:
        return re.sub(r"([?&]page=)\d+", rf"\g<1>{page}", BASE_URL)
    else:
        separator = "&" if "?" in BASE_URL else "?"
        return f"{BASE_URL}{separator}page={page}"


def get_category_products(url):
    soup = get_soup(url)
    products = select_products(soup)
    real = [p for p in products if p.select_one("a")]
    print(f"{len(products)} conteneurs trouvés, {len(real)} avec données réelles (HTML brut)")

    if not real:
        print("Données absentes du HTML brut -> rendu JS requis...")
        soup = get_soup_rendered(url)
        products = select_products(soup)
        real = [p for p in products if p.select_one("a")]
        print(f"Après rendu navigateur : {len(real)} produits")
        
        if not real:
            with open("debug_category_page.html", "w", encoding="utf-8") as f:
                f.write(soup.prettify())
            print("Aucun produit détecté -> HTML de la catégorie sauvegardé dans debug_category_page.html")

    return real


rows = []
seen_urls = set()

for page in range(1, MAX_PAGES + 1):
    url = page_url(page)
    print(f"\nFetching page {page}: {url}")
    products = get_category_products(url)

    new_products = []
    for p in products:
        link = p.select_one("h2.product-title a, h3.h3 a, a.thumbnail, a.product-thumbnail, .product-title a")
        href = link.get("href", "").strip() if link else ""
        if href and href not in seen_urls:
            new_products.append(p)
            seen_urls.add(href)
            
    if not new_products:
        print("Plus de nouveaux produits, arrêt de la pagination.")
        break

    for product in new_products:
        try:
            link = product.select_one("h2.product-title a, h3.h3 a, a.thumbnail, a.product-thumbnail, .product-title a")
            name = link.get_text(strip=True) if link else "Produit inconnu"
            product_url = link.get("href", "").strip()

            price_tag = product.select_one("span.price, .product-price")
            price_text = price_tag.get_text(strip=True) if price_tag else "0"
            price_clean = re.sub(r"[^\d,.]", "", price_text).replace(",", ".")
            try:
                price = float(price_clean)
            except ValueError:
                price = 0

            img_tag = product.select_one("img")
            image_cover = _normalize_url(img_tag.get("src", "")) if img_tag else ""

            time.sleep(REQUEST_DELAY)
            images_list, specs_dict = get_product_details(product_url)
            
            reference = specs_dict.get("Reference", "")
            specs_dict.setdefault("Marque", DEFAULT_BRAND)

            row = {
                "Reference": reference,
                "Name fr": name,
                "Meta Title fr": name,
                "Meta Description fr": f"{name}, référence {reference}, prix {price} DT en Tunisie.",
                "URL SIMPLIFIÉE": re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-"),
                "Price Tax Inc": round(price * 1.19, 3), 
                "prix reduit": price,
                "Brand": specs_dict.get("Marque", DEFAULT_BRAND),
                "IMAGE DE COUVERTURE URL": images_list[0] if images_list else image_cover,
                "Image URLs": " | ".join(images_list) if images_list else image_cover,
                "Caractéristiques": format_specs(specs_dict),
                "Reference Supplier": reference,
            }

            rows.append(row)
            print(f"{reference} - {name} ({len(images_list)} image(s), {len(specs_dict)} spec(s))")

        except Exception as e:
            print("Erreur produit :", e)

    time.sleep(REQUEST_DELAY)

# -------------------------------------------------
# EXPORT
# -------------------------------------------------
df = pd.DataFrame(rows)
df.to_excel(OUTPUT_FILE, index=False)
print(f"Export terminé : {len(rows)} produits")