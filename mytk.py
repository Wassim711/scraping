import json
import atexit
import queue
import threading
import re
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed

import sys
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urljoin, urlsplit, urlunsplit

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# Windows consoles (cp1252) crash on print() when a product name has an exotic
# character; that used to throw *after* the row was built and lose the product.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# ---------------- CONFIG ----------------
BASE_URL = "https://www.mytek.tn/gaming/peripheriques-et-accessoires-gamers/micro-casque-gamer.html?categoryId=311&p=1&filter%5Bmanufacturer%5D=16515"
OUTPUT_FILE = "mytek_t_dagger_casques.xlsx"
DEFAULT_BRAND = "T-Dagger"
TARGET_BRANDS = {"tdagger"}
MAX_WORKERS = 2          # Mytek challenges bursts of parallel product requests.
HEADLESS = False         # Show the browser during the scrape.
REQUEST_DELAY = 0.5
CHALLENGE_TERMS = ("un instant", "just a moment", "attention required", "vérification")

# Side container selectors (if specs or badges are rendered there)
SIDE_CONTAINER_SELECTORS = [
    ".product-info-main",
    ".product-info-price",
    ".product-main-info",
    ".product-info",
    ".product-shop",
]

# Spec labels to strictly exclude: disponibilité / availability / stock.
# Matched on whole words (prefix for disponib*/availab*), so "Stockage" (storage
# capacity, a spec we WANT) is no longer swallowed by the "stock" filter.
DISALLOWED_SPEC_RE = re.compile(r"\b(?:disponib\w*|availab\w*|stock)\b")

# Tried in this order: the first selector that yields a usable price wins.
# (A single comma-joined selector returns whichever element comes first in the
# HTML, which can be the crossed-out old price.)
PRICE_SELECTORS = [
    "[data-price-type='finalPrice'] .price",
    "span.special-price .price",
    "span.final-price",
    "span.price",
]

SPEC_ALIASES = {
    "Modèle Casque": ("modèle", "modèle de casque", "model"),
    "Marque": ("fabricant", "brand"),
    "gtin": ("gtin8", "gtin12", "gtin13", "gtin14", "ean", "ean13", "code ean", "code barre"),
    "Gamer": ("gaming",),
    "Connectivités": ("connectivité", "technologie de connectivité", "connexion"),
    "Type de Micro Casque": ("type de casque", "type de micro-casque"),
    "Type de Câble": ("type de câble", "type du câble"),
    "Couleur": (),
    "Autonomie": ("autonomie de la batterie",),
    "Capacité de la batterie": ("capacité batterie", "capacité de batterie"),
    "Garantie": (),
}


def _normalize_url(src):
    if not src:
        return None
    src = src.strip()
    if src.startswith("data:"):
        return None
    if src.startswith("//"):
        src = "https:" + src
    return src


def _full_product_image(src):
    """Prefer a full-size catalog image over the listing's cache thumbnail."""
    src = _normalize_url(src)
    if not src:
        return None
    src = urljoin(BASE_URL, src)
    parts = urlsplit(src)
    if "/media/catalog/product/" not in parts.path:
        return None
    path = re.sub(r"(/media/catalog/product)/cache/[^/]+/", r"\1/", parts.path)
    return urlunsplit(("https", "www.mytek.tn", path, "", ""))


def _clean_text(text):
    return re.sub(r"\s+", " ", text or "").strip()


def _excel_safe(value):
    """openpyxl raises IllegalCharacterError on control chars and loses the whole export."""
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)
    return value


def _normalize_label(text):
    text = unicodedata.normalize("NFKD", text or "")
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = text.lower()
    text = re.sub(r"[^a-z0-9\s]", "", text)
    return re.sub(r"\s+", " ", text).strip()


def _is_disallowed_spec(label):
    return bool(DISALLOWED_SPEC_RE.search(_normalize_label(label)))


def _parse_price(text):
    """'1 299,000 DT' / '1.299,000 DT' / '1,299.000' -> 1299.0 (last separator = decimal)."""
    s = re.sub(r"[^\d,.]", "", text or "")
    if not s:
        return 0.0
    idx = max(s.rfind(","), s.rfind("."))
    if idx != -1:
        s = re.sub(r"[.,]", "", s[:idx]) + "." + s[idx + 1:]
    try:
        return float(s)
    except ValueError:
        return 0.0


def extract_price(product):
    for sel in PRICE_SELECTORS:
        for el in product.select(sel):
            price = _parse_price(el.get_text())
            if price > 0:
                return price
    return 0.0


# -------------------------------------------------
# BROWSER POOL
# -------------------------------------------------
_browser_pool = queue.LifoQueue()
_browser_slots = threading.BoundedSemaphore(MAX_WORKERS)
_browsers = []
_browser_lock = threading.Lock()
def close_browsers():
    for browser in list(_browsers):
        try:
            browser.quit()
        except Exception:
            pass
    _browsers.clear()


atexit.register(close_browsers)


def _discard_browser(driver):
    try:
        driver.quit()
    except Exception:
        pass
    with _browser_lock:
        if driver in _browsers:
            _browsers.remove(driver)


def get_browser():
    try:
        return _browser_pool.get_nowait()
    except queue.Empty:
        options = webdriver.ChromeOptions()
        if HEADLESS:
            options.add_argument("--headless=new")
        options.page_load_strategy = "eager"
        driver = webdriver.Chrome(options=options)
        with _browser_lock:
            _browsers.append(driver)
        driver.set_page_load_timeout(60)
        return driver


def get_soup_rendered(url, ready_selector, timeout=25):
    with _browser_slots:
        driver = get_browser()
        try:
            # Propagate navigation errors: a reused tab may still show the last product.
            driver.get(url)
            try:
                WebDriverWait(driver, timeout).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, ready_selector)))
            except TimeoutException as exc:
                title = driver.title or ""
                if any(term in title.lower() for term in CHALLENGE_TERMS):
                    raise RuntimeError(f"Mytek demande une vérification pour {url}") from exc
                raise RuntimeError(f"Contenu attendu introuvable sur {url} ({title})") from exc
            soup = BeautifulSoup(driver.page_source, "html.parser")
        except BaseException:
            _discard_browser(driver)
            raise
        _browser_pool.put(driver)
        return soup


# -------------------------------------------------
# IMAGES
# -------------------------------------------------
def extract_images(soup):
    images = []
    seen = set()

    def add(src):
        full = _full_product_image(src)
        if full and full not in seen:
            images.append(full)
            seen.add(full)

    gallery_div = soup.select_one('[data-gallery-role="gallery-placeholder"]')
    if gallery_div and gallery_div.get("data-mage-init"):
        try:
            data = json.loads(gallery_div["data-mage-init"])
            for item in data.get("mage/gallery/gallery", {}).get("data", []):
                add(item.get("full") or item.get("img"))
        except (json.JSONDecodeError, AttributeError):
            pass

    for el in soup.select("#seo-gallery-data link[itemprop='image'], #seo-gallery-data span[data-image], "
                          ".product.media link[itemprop='image'], meta[property='og:image']"):
        add(el.get("href") or el.get("data-image") or el.get("content"))

    for img in soup.select(".product.media .fotorama__img, .product.media .gallery-placeholder__image, "
                           "#gallery-container img, .product.media img[data-full]"):
        if img.find_parent(class_=re.compile(r"fotorama__nav")):
            continue
        add(img.get("data-full") or img.get("data-image") or img.get("data-src") or img.get("src"))

    # Magento may put the gallery in a script instead of data-mage-init.
    for script in soup.select("script[type='text/x-magento-init']"):
        if "mage/gallery/gallery" not in script.get_text():
            continue
        try:
            init = json.loads(script.string or script.get_text())
        except json.JSONDecodeError:
            continue
        for config in init.values():
            if isinstance(config, dict):
                for item in config.get("mage/gallery/gallery", {}).get("data", []):
                    add(item.get("full") or item.get("img"))

    return images


# -------------------------------------------------
# SPECS
# -------------------------------------------------
def extract_specs(soup):
    specs = {}

    table = soup.select_one("#product-attribute-specs-table, table.additional-attributes")
    tables = [table] if table else soup.find_all("table")

    for tbl in tables:
        found_any = False
        for row in tbl.select("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) != 2:
                continue
            label = _clean_text(cells[0].get_text())
            value = _clean_text(cells[1].get_text())
            if label and value and not _is_disallowed_spec(label):
                specs.setdefault(label, value)
                found_any = True
        if found_any and table is not None:
            break

    for dl in soup.select("dl"):
        dts, dds = dl.find_all("dt"), dl.find_all("dd")
        if dts and len(dts) == len(dds):
            for dt, dd in zip(dts, dds):
                label, value = _clean_text(dt.get_text()), _clean_text(dd.get_text())
                if label and value and not _is_disallowed_spec(label):
                    specs.setdefault(label, value)

    # The overview carries camera details absent from the Magento spec table.
    # Save its complete text as well as its labelled fields so unlabeled features
    # (audio, tracking, mounting, etc.) are not silently lost.
    overview = soup.select_one(".product.attribute.overview .value[itemprop='description']")
    if overview:
        paragraphs = overview.find_all("p", recursive=True)
        if paragraphs:
            description = _clean_text(paragraphs[0].get_text(" ", strip=True))
            if description:
                specs.setdefault("Description produit", description)
                chunks = re.split(r"\s+-\s+|(?<!\w)-(?=[A-ZÀ-ÿ])", description)
                features = []
                for index, chunk in enumerate(chunks):
                    if ":" in chunk:
                        label, detail = [part.strip(" -") for part in chunk.split(":", 1)]
                        if 2 <= len(label) <= 45 and detail and not _is_disallowed_spec(label):
                            specs.setdefault(label, detail)
                            continue
                    if index > 0 and _clean_text(chunk):
                        features.append(_clean_text(chunk))
                if features:
                    specs.setdefault("Fonctionnalités", " ; ".join(features))

    for row in soup.select("[class*='caracteristique'] [class*='row'], .product-attribute, .spec-row"):
        label_el = row.select_one("[class*='label']")
        value_el = row.select_one("[class*='value'], [class*='data']")
        if label_el and value_el:
            label, value = _clean_text(label_el.get_text()), _clean_text(value_el.get_text())
            if label and value and not _is_disallowed_spec(label):
                specs.setdefault(label, value)

    container = None
    for sel in SIDE_CONTAINER_SELECTORS:
        container = soup.select_one(sel)
        if container:
            break
    if container:
        for row in container.select("li, tr, p, div"):
            children = row.find_all(True, recursive=False)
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


def format_specs(specs, name="", brand=""):
    normalized = {_normalize_label(k): str(v).strip() for k, v in specs.items() if v}
    selected = {}
    for label, aliases in SPEC_ALIASES.items():
        for alias in (label, *aliases):
            value = normalized.get(_normalize_label(alias))
            if value and _normalize_label(value) not in ("autre", "autres", "non renseigne", "n a"):
                selected[label] = value
                break
    if brand:
        selected.setdefault("Marque", brand)
    if name:
        model = re.split(r"\b" + re.escape(brand) + r"\b", name, maxsplit=1, flags=re.I)[-1].strip() if brand else name
        if selected.get("Couleur"):
            model = re.sub(r"\s+" + re.escape(selected["Couleur"]) + r"$", "", model, flags=re.I)
        model = model.strip(" -")
        if not model or _normalize_label(model) in ("gamer", "gaming"):
            model = name
        selected.setdefault("Modèle Casque", model or name)
        if re.search(r"\bmicro[ -]casque\b", name, re.I):
            selected.setdefault("Type de Micro Casque", "Micro Casque")
        if re.search(r"\b(gamer|gaming)\b", name, re.I):
            selected.setdefault("Gamer", "Oui")
    interface = normalized.get("interface") or normalized.get("interface de casque")
    if interface:
        selected["Connectivités"] = ", ".join(filter(None, (selected.get("Connectivités"), interface)))
    gtin = selected.get("gtin", "")
    if not re.fullmatch(r"(?:[0-9]{8}|[0-9]{12,14})", gtin) or not gtin.strip("0"):
        selected.pop("gtin", None)
    return " | ".join(f"{key}:{selected[key]}" for key in SPEC_ALIASES if selected.get(key))


# -------------------------------------------------
# PRODUCT DETAILS
# -------------------------------------------------
def get_product_details(product_url):
    last_error = None
    for attempt in range(3):
        try:
            soup = get_soup_rendered(
                product_url, "#product-attribute-specs-table, #seo-gallery-data, .product-info-main")
            break
        except (RuntimeError, WebDriverException) as exc:
            last_error = exc
            if attempt == 2:
                raise
            time.sleep(1.5 * (attempt + 1))
    else:
        raise last_error
    if not soup.select_one(".product-info-main, #product-attribute-specs-table, #seo-gallery-data"):
        raise RuntimeError(f"Page produit illisible: {product_url}")
    sku = soup.select_one(".product.attribute.sku [itemprop='sku']")
    specs = extract_specs(soup)
    for script in soup.select("script[type='application/ld+json']"):
        try:
            data = json.loads(script.get_text())
        except (ValueError, TypeError):
            continue
        nodes = data if isinstance(data, list) else [data]
        for node in nodes:
            if isinstance(node, dict):
                nodes.extend(node.get("@graph", []))
                if node.get("@type") == "Product":
                    for key in ("gtin", "gtin13", "gtin14", "gtin12", "gtin8"):
                        if node.get(key):
                            specs.setdefault(key, str(node[key]))
    return extract_images(soup), specs, _clean_text(sku.get_text()) if sku else ""


# -------------------------------------------------
# CATEGORY PAGES
# -------------------------------------------------
def get_category_products(url):
    soup = get_soup_rendered(url, "a.product-item-link")
    cards = soup.select("div.product-container") or soup.select("div.card-body, div.product-item-info")
    real = [c for c in cards if c.select_one("a.product-item-link")]
    if not real:
        raise RuntimeError("Aucune fiche produit détectée: la page est bloquée ou a changé")
    cameras = []
    for card in real:
        link = card.select_one("a.product-item-link")
        title = link.get_text(" ", strip=True) or link.get("title", "")
        brand = card.select_one(".brand img[alt]")
        brand_name = _normalize_label(brand.get("alt", "")).replace(" ", "") if brand else ""
        title_brand = next((b for b in TARGET_BRANDS if b in _normalize_label(title).replace(" ", "")), None)
        if brand_name in TARGET_BRANDS or (not brand_name and title_brand):
            cameras.append(card)
    print(f"Casques T-Dagger trouvés sur la page : {len(cameras)}")
    next_link = soup.select_one(".pages a.action.next[href], .pages-item-next a[href], a[rel~=next][href]")
    if not next_link:
        page = int(parse_qs(urlsplit(url).query).get("p", ["1"])[0])
        for link in soup.select(".custom-pagination a.page-link[href]"):
            target = urljoin(url, link["href"])
            if parse_qs(urlsplit(target).query).get("p") == [str(page + 1)]:
                next_link = link
                break
    if not next_link:
        return cameras, None
    target = urlsplit(urljoin(url, next_link["href"]))
    query = parse_qs(target.query)
    filters = parse_qs(urlsplit(BASE_URL).query)
    for key in ("categoryId", "filter[manufacturer]"):
        query[key] = filters[key]
    return cameras, urlunsplit(target._replace(query=urlencode(query, doseq=True)))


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

    price = extract_price(product)
    if price <= 0:
        print(f"  [!] Prix introuvable pour {name}", file=sys.stderr)

    img_tag = product.select_one("div.product-item-photo img, img.product-image-photo, img")
    image_cover = _full_product_image(img_tag.get("src", "")) if img_tag else ""
    image_cover = image_cover or ""

    brand_tag = product.select_one("div.brand img")
    brand = (brand_tag.get("alt", "").strip() if brand_tag else "") or DEFAULT_BRAND
    if _normalize_label(brand).replace(" ", "") not in TARGET_BRANDS:
        brand = DEFAULT_BRAND if "tdagger" in _normalize_label(name).replace(" ", "") else brand

    detail_error = None
    try:
        images_list, specs_dict, page_sku = get_product_details(urljoin(BASE_URL, product_url))
    except Exception as exc:
        images_list, specs_dict, page_sku = [], {}, ""
        detail_error = f"{product_url}: {exc}"
    if brand:
        specs_dict.setdefault("Marque", brand)

    if not reference:
        reference = page_sku or specs_dict.get("Référence", "")
    if not images_list and image_cover:
        images_list = [image_cover]
    if not detail_error and (not images_list or len(specs_dict) <= 1):
        detail_error = f"Fiche incomplète (images ou caractéristiques manquantes): {product_url}"

    row = {
        "Reference": reference,
        "Name fr": name,
        "Meta Title fr": name,
        "Meta Description fr": f"{name}, référence {reference}. Caractéristiques et photos sur Mytek.",
        "URL SIMPLIFIÉE": re.sub(r"[^a-z0-9]+", "-", _normalize_label(name)).strip("-"),
        "Price Tax Inc": round(price * 1.19, 3),
        "prix reduit": price,
        "Brand": brand,
        "IMAGE DE COUVERTURE URL": images_list[0] if images_list else image_cover,
        "Image URLs": " | ".join(images_list),
        "Caractéristiques": format_specs(specs_dict, name, brand),
        "Reference Supplier": reference,
    }
    print(f"  [+] {reference} - {name} ({len(images_list)} image(s), {len(specs_dict)} spec(s))")
    return row, detail_error


def export_rows(rows, failures):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Casques T-Dagger"
    columns = list(rows[0])
    sheet.append(columns)
    for row in rows:
        sheet.append([_excel_safe(row.get(c, "")) for c in columns])
    target = Path(OUTPUT_FILE)
    if failures:
        errors = workbook.create_sheet("Fiches incomplètes")
        errors.append(["Erreur"])
        for message in failures:
            errors.append([_excel_safe(message)])
        target = target.with_name(target.stem + ".partial.xlsx")
    save_path = target
    try:
        workbook.save(save_path)
    except PermissionError:
        save_path = target.with_name(f"{target.stem}_{int(time.time())}.xlsx")
        workbook.save(save_path)
        print(f"Fichier ouvert; export enregistré sous {save_path}")
    print(f"Export: {len(rows)} produits -> {save_path}")


def main():
    collected, seen_urls, failures, retry_products = [], set(), [], []
    page = 1
    url = BASE_URL
    visited_pages = set()
    try:
        while True:
            if url in visited_pages:
                failures.append(f"Pagination répétée : {url}")
                break
            visited_pages.add(url)
            print(f"\n--- Récupération page {page} : {url} ---")
            try:
                products, next_url = get_category_products(url)
            except Exception as exc:
                failures.append(f"Page {page}: {exc}")
                break

            new_products = []
            for p in products:
                link = p.select_one("a.product-item-link")
                href = link.get("href", "").strip() if link else ""
                if href and href not in seen_urls:
                    seen_urls.add(href)
                    new_products.append(p)

            if products and not new_products:
                failures.append(f"Page {page}: aucun nouveau produit malgré le lien de pagination")
                break

            print(f"Extraction des fiches ({len(new_products)} produits)...")
            executor = ThreadPoolExecutor(max_workers=MAX_WORKERS)
            try:
                futures = {executor.submit(process_product, p): i
                           for i, p in enumerate(new_products)}
                for future in as_completed(futures):
                    index = futures[future]
                    try:
                        res = future.result()
                        if res:
                            row, error = res
                            collected.append((page, index, row))
                            if error:
                                retry_products.append((page, index, new_products[index], error))
                    except Exception as e:
                        retry_products.append((page, index, new_products[index], str(e)))
                        print("Erreur traitement produit :", e)
            finally:
                # On Ctrl+C: drop queued products instead of scraping the rest of the page.
                executor.shutdown(wait=True, cancel_futures=True)

            if not next_url:
                break
            url = next_url
            page += 1
            time.sleep(REQUEST_DELAY)
    except KeyboardInterrupt:
        failures.append("Interrompu par l'utilisateur (export partiel)")
        print("\nInterrompu: export des produits déjà extraits...")

    # Revisit transiently blocked pages one at a time. A fresh browser is
    # created automatically when the old Chrome session has disconnected.
    if retry_products:
        print(f"Nouvel essai séquentiel de {len(retry_products)} fiche(s) incomplète(s)...")
    for retry_page, retry_index, product, first_error in retry_products:
        try:
            result = process_product(product)
            if not result:
                failures.append(first_error)
                continue
            row, error = result
            if error:
                failures.append(error)
                continue
            for position, (old_page, old_index, _) in enumerate(collected):
                if (old_page, old_index) == (retry_page, retry_index):
                    collected[position] = (retry_page, retry_index, row)
                    break
            else:
                collected.append((retry_page, retry_index, row))
        except KeyboardInterrupt:
            failures.append("Interrompu pendant le nouvel essai (export partiel)")
            break
        except Exception as exc:
            failures.append(f"{first_error}; nouvel essai: {exc}")

    # Keep the site's own order (futures finish in random order)
    rows = [r for _, _, r in sorted(collected, key=lambda t: (t[0], t[1]))]

    if rows:
        export_rows(rows, failures)
    else:
        print("Aucun produit extrait.")

    for failure in failures:
        print(f"Extraction incomplète: {failure}", file=sys.stderr)
    return 1 if failures or not rows else 0


if __name__ == "__main__":
    sys.exit(main())
