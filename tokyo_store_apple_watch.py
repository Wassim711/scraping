import json
import re
import time
import unicodedata
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ---------------- CONFIG ----------------
BASE_URL = "https://tokyostores.tn/61-apple-watch?page=3"
MAX_PAGES = 1  
OUTPUT_FILE = "tokyo_store_apple_watch_scrap_p3.xlsx"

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


def _clean_text(text):
    return re.sub(r"\s+", " ", text or "").strip()


def _normalize_url(src, base_url=""):
    if not src:
        return None
    src = str(src).strip().strip('"').strip("'")
    if not src or src.startswith("data:"):
        return None
    if src.startswith("//"):
        src = "https:" + src
    elif base_url and not src.startswith(("http://", "https://")):
        src = urljoin(base_url, src)
    return src


def _extract_srcset_urls(value):
    if not value:
        return []
    return [part.strip().split()[0] for part in str(value).split(",") if part.strip()]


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


IMAGE_ATTRS = [
    "src", "data-src", "data-lazy-src", "data-original", "data-original-src",
    "data-image", "data-url", "data-image-url", "data-large", "data-large-image",
    "data-large-image-url", "data-image-large-src", "data-full-size-image-url",
    "data-full-image", "data-zoom-image", "data-zoom", "data-high-res-src",
    "data-highres", "data-hires",
]
SRCSET_ATTRS = ["srcset", "data-srcset", "data-lazy-srcset"]

GALLERY_SELECTORS = [
    "#product-images", "#product-gallery",
    ".product-images", ".product-cover", ".images-container",
    ".product-thumbnails", ".thumb-container", ".js-product-images",
]

NOISE_SELECTORS = [
    "header", "nav", "footer", "#footer", "#header",
    "article.js-product-miniature", "article.product-miniature",
    "div.js-product-miniature", "div.product-miniature",
    ".product-accessories", "#product-accessories",
    ".featured-products", "#blockcart-modal",
    ".instagram-block", ".newsletter", ".block-social", "#footer-social",
    ".products-selection", ".product-list", "aside",
]


def _scoped_soup(soup):
    scoped = BeautifulSoup(str(soup), "html.parser")
    for selector in NOISE_SELECTORS:
        for el in scoped.select(selector):
            el.decompose()
    return scoped


def extract_images(soup, page_url=""):
    images = []
    seen = set()

    def add_image(url):
        if not url:
            return
        url = _normalize_url(url, page_url)
        if not url:
            return
        url = url.split("#", 1)[0].strip()
        if url and url not in seen:
            seen.add(url)
            images.append(url)

    def scan(root):
        for element in root.select("img, a, source"):
            for attr in IMAGE_ATTRS:
                value = element.get(attr)
                if value:
                    add_image(value)
            for attr in SRCSET_ATTRS:
                value = element.get(attr)
                if value:
                    for url in _extract_srcset_urls(value):
                        add_image(url)

    scoped = _scoped_soup(soup)

    gallery_root = None
    for selector in GALLERY_SELECTORS:
        found = scoped.select_one(selector)
        if found:
            gallery_root = found
            break
    if gallery_root is not None:
        scan(gallery_root)

    if not images:
        scan(scoped)

    if not images:
        for meta in soup.find_all("meta", attrs={"property": re.compile(r"^og:image", re.I)}):
            if meta.get("content"):
                add_image(meta.get("content"))
        for meta in soup.find_all("meta", attrs={"name": re.compile(r"^twitter:image", re.I)}):
            if meta.get("content"):
                add_image(meta.get("content"))

    if not images:
        for script in soup.find_all("script", attrs={"type": re.compile(r"application/ld\+json", re.I)}):
            raw = script.string or script.get_text()
            if not raw:
                continue
            try:
                data = json.loads(raw)
            except Exception:
                continue
            candidates = data if isinstance(data, list) else [data]
            for node in candidates:
                if not isinstance(node, dict):
                    continue
                if str(node.get("@type", "")).lower() != "product":
                    continue
                value = node.get("image")
                if isinstance(value, str):
                    add_image(value)
                elif isinstance(value, list):
                    for item in value:
                        if isinstance(item, str):
                            add_image(item)
                        elif isinstance(item, dict):
                            for k in ("url", "contentUrl"):
                                if isinstance(item.get(k), str):
                                    add_image(item[k])
                elif isinstance(value, dict):
                    for k in ("url", "contentUrl"):
                        if isinstance(value.get(k), str):
                            add_image(value[k])

    unwanted = ("favicon", "facebook", "instagram", "twitter", "youtube", "payment",
                "visa", "mastercard", "paypal", "loader", "spinner", "placeholder", "captcha")
    return [url for url in images if not any(x in url.lower() for x in unwanted)]


# =============================================================================
# SPECS / CARACTÉRISTIQUES (APPLE WATCH FOCUSED)
# =============================================================================

_APPLE_WATCH_KNOWN = {
    "apple watch ultra 2": {"Système d'exploitation": "watchOS", "Stockage": "64 Go"},
    "apple watch ultra": {"Système d'exploitation": "watchOS", "Stockage": "32 Go"},
    "apple watch series 10": {"Système d'exploitation": "watchOS", "Stockage": "64 Go"},
    "apple watch series 9": {"Système d'exploitation": "watchOS", "Stockage": "64 Go"},
    "apple watch series 8": {"Système d'exploitation": "watchOS", "Stockage": "32 Go"},
    "apple watch se": {"Système d'exploitation": "watchOS", "Stockage": "32 Go"},
}


def _lookup_known_specs(product_name):
    name_norm = product_name.lower()
    for key in sorted(_APPLE_WATCH_KNOWN, key=len, reverse=True):
        if key in name_norm:
            return dict(_APPLE_WATCH_KNOWN[key])
    return {}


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
    for li in soup.select("ul.data-sheet li, section.product-features li"):
        label_el = li.select_one("label.label, .label")
        value_el = li.select_one("span.value, .value")
        if label_el and value_el:
            label = _clean_text(label_el.get_text())
            value = _clean_text(value_el.get_text())
            if label and value:
                specs[label] = value
    if specs:
        return specs
    for dl in soup.find_all("dl"):
        dts = dl.find_all("dt")
        dds = dl.find_all("dd")
        if dts and len(dts) == len(dds):
            for dt, dd in zip(dts, dds):
                label = _clean_text(dt.get_text())
                value = _clean_text(dd.get_text())
                if label and value:
                    specs[label] = value
    return specs


def _extract_specs_from_json_desc(soup):
    specs = {}
    brand_tag = soup.select_one('[itemprop="brand"] [itemprop="name"], [itemprop="brand"]')
    if brand_tag:
        brand = _clean_text(brand_tag.get("content") or brand_tag.get_text())
        if brand:
            specs.setdefault("Marque", brand)

    mfr = soup.select_one(".product-manufacturer a, a[href*='/marque/'], a[href*='/brand/']")
    if mfr:
        specs.setdefault("Marque", _clean_text(mfr.get_text()))

    details_div = soup.select_one(".js-product-details[data-product]")
    if not details_div:
        return specs
    try:
        product_data = json.loads(details_div["data-product"])
        for key in ("manufacturer_name", "brand"):
            if product_data.get(key):
                specs.setdefault("Marque", _clean_text(str(product_data[key])))

        desc_html = product_data.get("description", "")
        if desc_html:
            dsoup = BeautifulSoup(desc_html, "html.parser")
            for li in dsoup.find_all("li"):
                strong = li.find("strong")
                if strong:
                    label_raw = _clean_text(strong.get_text()).rstrip(":").rstrip(".").strip()
                    strong.extract()
                    value_raw = _clean_text(li.get_text()).lstrip(":").rstrip(".").strip()
                    if label_raw and value_raw:
                        specs.setdefault(label_raw, value_raw)
    except Exception:
        pass

    return specs


def _get_all_page_text(soup):
    all_text = ""
    details_div = soup.select_one(".js-product-details[data-product]")
    if details_div:
        try:
            product_data = json.loads(details_div["data-product"])
            desc_html = product_data.get("description", "")
            if desc_html:
                dsoup = BeautifulSoup(desc_html, "html.parser")
                all_text = " ".join(
                    _clean_text(el.get_text())
                    for el in dsoup.find_all(["p", "li", "h1", "h2", "h3", "span"])
                )
        except Exception:
            pass
    short_div = soup.select_one(".product-description, .product-description-short")
    if short_div:
        all_text += " " + _clean_text(short_div.get_text())
    return all_text.strip()


def _extract_specs_from_paragraphs(soup):
    specs = {}
    t = _get_all_page_text(soup)
    if not t:
        return specs

    # Processeur
    m = re.search(r'(?:processeur|puce|chip)\s*:\s*(Apple\s*S\d+(?:\s*SiP)?)', t, re.IGNORECASE)
    if not m:
        m = re.search(r'\b(Apple\s*S\d+)\b', t, re.IGNORECASE)
    if m:
        specs.setdefault("Processeur", _clean_text(m.group(1)))

    # Écran
    m = re.search(r'(\d[,.]\d+)\s*(?:pouces?|pouce|")', t, re.IGNORECASE)
    if m:
        specs.setdefault("Écran", m.group(1).strip() + " pouces")

    # Résolution écran
    m = re.search(r'(\d[\s\u202f]?\d{2,3})\s*[x×]\s*(\d[\s\u202f]?\d{2,3})', t, re.IGNORECASE)
    if m:
        w = re.sub(r'[\s\u202f]', '', m.group(1))
        h = re.sub(r'[\s\u202f]', '', m.group(2))
        specs.setdefault("Résolution écran", f"{w} x {h} pixels")

    # Stockage
    m = re.search(r'Stockage\s*:\s*(\d+)\s*Go', t, re.IGNORECASE)
    if not m:
        m = re.search(r'(\d+)\s*Go\s*(?:de\s*stockage|ROM|Memoire)', t, re.IGNORECASE)
    if m:
        specs.setdefault("Stockage", f"{m.group(1)} Go")

    # Batterie / Autonomie
    m = re.search(r'(\d[\s\u202f]?\d{2,3})\s*mAh', t, re.IGNORECASE)
    if m:
        val = re.sub(r'[\s\u202f]', '', m.group(1)) + " mAh"
        specs.setdefault("Capacité batterie", val)

    m = re.search(r'(\d+)\s*heures\s*d[\'’]autonomie', t, re.IGNORECASE)
    if m:
        specs.setdefault("Autonomie", f"Jusqu'à {m.group(1)} heures")

    # OS
    m = re.search(r'\b(watchOS\s*\d*|\bwatchOS\b)', t, re.IGNORECASE)
    if m:
        specs.setdefault("Système d'exploitation", m.group(1).strip())

    # Connectivité
    m = re.search(r'Connectivité\s*:\s*([^.]*)', t, re.IGNORECASE)
    if m:
        specs.setdefault("Connectivité", _clean_text(m.group(1)))

    # Taille Boîtier
    m = re.search(r'(\d{2})\s*mm', t, re.IGNORECASE)
    if m:
        specs.setdefault("Taille Boîtier", f"{m.group(1)} mm")

    # Couleur
    m = re.search(r'Couleur\s*:\s*([a-zA-Z\s]+)', t, re.IGNORECASE)
    if m:
        specs.setdefault("Couleur", _clean_text(m.group(1)))
    else:
        title_tag = soup.select_one("h1.page-title, h1.product-title, h1")
        if title_tag:
            title_text = _clean_text(title_tag.get_text())
            m_color = re.search(
                r'[-–]\s*(Noir de Jais|Noir|Blanc|Argent|Titane Naturel|Titane Noir|Titane|Or Rose|Rose|Minuit|Lumi[eè]re stellaire|Rouge|Vert|Bleu)\s*$',
                title_text, re.IGNORECASE
            )
            if m_color:
                specs.setdefault("Couleur", m_color.group(1).strip())

    # Garantie
    m = re.search(r'garantie\s+(\d+\s*(?:an|mois|ans))', t, re.IGNORECASE)
    if not m:
        m = re.search(r'(\d+\s*(?:an|mois|ans))\s+de\s+garantie', t, re.IGNORECASE)
    if m:
        specs.setdefault("Garantie", m.group(1).strip())

    return specs


def extract_specs(soup, product_name=""):
    specs = {}
    for k, v in _extract_specs_from_table(soup).items():
        specs.setdefault(k, v)
    for k, v in _extract_specs_from_list(soup).items():
        specs.setdefault(k, v)
    for k, v in _extract_specs_from_json_desc(soup).items():
        specs.setdefault(k, v)
    for k, v in _extract_specs_from_paragraphs(soup).items():
        specs.setdefault(k, v)
    if product_name:
        for k, v in _lookup_known_specs(product_name).items():
            specs.setdefault(k, v)
    return specs


WANTED_SPECS = [
    ("Marque", ["marque", "brand", "manufacturer"]),
    ("GTIN", ["gtin", "ean", "upc", "code barre", "code barres"]),
    ("Modèle", ["modele", "model", "serie", "série apple watch"]),
    ("Taille Boîtier", ["hauteur apple watch - mm", "taille boitier", "taille boîtier", "taille", "hauteur"]),
    ("Système d'exploitation", ["systeme d exploitation", "systeme exploitation", "os", "operating system"]),
    ("Processeur", ["processeur", "cpu", "chip", "puce"]),
    ("Stockage", ["capacite de stockage", "capacite stockage", "stockage", "rom", "capacite"]),
    ("Écran", ["taille de l ecran", "taille ecran", "ecran", "affichage"]),
    ("Résolution écran", ["resolution d ecran", "resolution ecran", "resolution"]),
    ("Connectivité", ["connectivite", "reseau", "communications"]),
    ("Capacité batterie", ["capacite de la batterie", "capacite batterie", "batterie"]),
    ("Autonomie", ["autonomie"]),
    ("Couleur", ["couleur", "couleurs", "coloris", "finition"]),
    ("Matière du boîtier", ["matiere", "materiau", "boitier", "finition boitier"]),
    ("Garantie", ["garantie"]),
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


_SKIP_LABELS = {
    "apercu general", "caracteristiques principales", "fonctionnalites",
    "aspects techniques", "pourquoi acheter chez tokyo store",
    "disponibilite", "design et robustesse", "design durable",
    "autonomie longue duree", "autonomie etendue",
    "capacite", "capacite batterie", "resolution ecran",
    "systeme d exploitation", "couleur", "processeur", "ecran", "connectivite", "stockage"
}


def filter_and_order_specs(specs):
    normalized_specs = {_normalize_label(label): (label, value)
                        for label, value in specs.items()}

    matched_norm_labels = set()
    result = []

    for canonical_label, aliases in WANTED_SPECS:
        normalized_aliases = [_normalize_label(a) for a in aliases]
        match_value = None
        matched_norm = None

        for norm_label, (orig_label, value) in normalized_specs.items():
            if norm_label in normalized_aliases:
                match_value = value
                matched_norm = norm_label
                break

        if match_value is None:
            for norm_label, (orig_label, value) in normalized_specs.items():
                if any(alias in norm_label for alias in normalized_aliases if len(alias) > 4):
                    match_value = value
                    matched_norm = norm_label
                    break

        if match_value:
            if canonical_label in ("Résolution écran", "Résolution d'écran"):
                match_value = _format_resolution(match_value)
            result.append((canonical_label, match_value.rstrip(".").strip()))
            if matched_norm:
                matched_norm_labels.add(matched_norm)

    seen_values = {v.lower() for _, v in result}
    for norm_label, (orig_label, value) in normalized_specs.items():
        if norm_label in matched_norm_labels:
            continue
        if norm_label in _SKIP_LABELS:
            continue
        clean_val = value.rstrip(".").strip()
        if len(clean_val) > 120:
            continue
        if clean_val.lower() in seen_values:
            continue
        result.append((orig_label, clean_val))
        seen_values.add(clean_val.lower())

    return result


def format_specs(specs):
    filtered = filter_and_order_specs(specs)
    return " | ".join(f"{label}:{value}" for label, value in filtered)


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


# -------------------------------------------------
# FETCH + EXTRACT
# -------------------------------------------------
def get_product_details(product_url):
    global _debug_saved_once
    images, specs, reference, brand = [], {}, "", ""
    try:
        soup = get_soup(product_url)

        images = extract_images(soup, product_url)
        specs = extract_specs(soup)
        reference = extract_reference(soup, product_url)
        brand = extract_brand(soup)

        if not images or not specs:
            soup = get_soup_rendered(product_url)
            if not images:
                images = extract_images(soup, product_url)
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
        print("Données absentes du HTML brut -> rendu JS requis, chargement via navigateur (une seule requête)...")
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
            print(reference, "-", name, f"({len(images_list)} image(s), {len(specs_dict)} spec(s))")

        except Exception as e:
            print("Erreur produit :", e)

# -------------------------------------------------
# EXPORT
# -------------------------------------------------
df = pd.DataFrame(rows)
df.to_excel(OUTPUT_FILE, index=False)
print(f"Export terminé : {len(rows)} produits")