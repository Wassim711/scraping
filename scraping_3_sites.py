import json
import re
import time
import random
import unicodedata
import os
import atexit
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
import requests
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.common.exceptions import (
    InvalidSessionIdException,
    NoSuchWindowException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# undetected-chromedriver aide à contourner les sécurités Cloudflare
try:
    import undetected_chromedriver as uc
    HAS_UC = True
except ImportError:
    HAS_UC = False

# ---------------- CONFIG ----------------
OUTPUT_FILE = "EPOK_Products_Tunisia.xlsx"
DEFAULT_BRAND = "EPOK"
MAX_PAGES = 5

# Réduit à 1 car MyTek est de nouveau activé (évite le blocage par Cloudflare)
DETAIL_WORKERS = 1

# Laissez sur False pour pouvoir résoudre les captchas de MyTek si nécessaire
HEADLESS = False

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,application/json,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "fr-FR,fr;q=0.9,en-US;q=0.8",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1"
}

# Configuration pour EPOK
SEARCH_SOURCES = [
    
    {
       
        "site_name": "SpaceNet",
        "url_templates": [
            # 1er choix : URL standard stable pour éviter l'erreur 404
            "https://spacenet.tn/module/ambjolisearch/jolisearch?orderby=position&orderway=desc&search_query=epok&submit_search=",
            # 2ème choix : URL Jolisearch en fallback
            "https://spacenet.tn/module/ambjolisearch/jolisearch?orderby=position&orderway=desc&search_query=epok&submit_search=&page={page}",
        ],
        "product_selector": "article.product-miniature, div.product-miniature, .jolisearch-result, .ajax_block_product, #js-product-list article",
        "needs_selenium": False
    },
    {
        "site_name": "Tunisianet",
        "url_templates": [
            "https://www.tunisianet.com.tn/recherche?controller=search&orderby=position&orderway=desc&s=epok&submit_search=",
        ],
        "product_selector": ".js-product-miniature, .product-miniature, article.product-miniature",
        "needs_selenium": False
    }
]

SESSION = requests.Session()
SESSION.headers.update(HEADERS)

_driver = None
_driver_lock = threading.RLock()


def _driver_is_alive(driver):
    try:
        _ = driver.title  # touche la session ; lève une exception si le navigateur est mort/fermé
        return True
    except Exception:
        return False


def get_selenium_driver():
    global _driver
    if _driver is not None:
        if _driver_is_alive(_driver):
            return _driver
        # Le navigateur a planté ou a été fermé (manuellement, par un antivirus, etc.)
        # -> on jette l'ancienne session au lieu de la réutiliser indéfiniment.
        print("  [i] La fenêtre Chrome précédente n'est plus utilisable, redémarrage du navigateur...")
        try:
            _driver.quit()
        except Exception:
            pass
        _driver = None

    if HAS_UC:
        options = uc.ChromeOptions()
        if HEADLESS:
            options.add_argument("--headless=new")
        options.add_argument("--window-size=1920,1080")
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument(f"user-agent={HEADERS['User-Agent']}")
        _driver = uc.Chrome(options=options)
        return _driver

    print("  [i] Astuce : 'pip install undetected-chromedriver' réduit nettement "
          "les blocages Cloudflare rencontrés avec Selenium classique.")

    options = webdriver.ChromeOptions()
    if HEADLESS:
        options.add_argument("--headless=new")

    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--window-size=1920,1080")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)
    options.add_argument(f"user-agent={HEADERS['User-Agent']}")

    _driver = webdriver.Chrome(options=options)
    _driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
    })
    return _driver


def close_selenium_driver():
    global _driver
    if _driver is not None:
        try:
            _driver.quit()
        except Exception:
            pass
        _driver = None

atexit.register(close_selenium_driver)


_SOFT_BLOCK_MARKERS = (
    "captcha", "access denied", "unusual traffic", "pardon our interruption",
    "just a moment", "attention required", "requête interrompue",
)


def get_soup(url):
    try:
        resp = SESSION.get(url, timeout=20)
    except requests.RequestException as e:
        print(f"  [!] Erreur réseau sur {url} : {e}")
        return None

    if resp.status_code >= 400:
        print(f"  [!] HTTP {resp.status_code} sur {url} (réponse {len(resp.content)} octets) "
              "-> probable blocage anti-bot, la requête simple ne passera pas ce site.")
        return None

    # Certains WAF renvoient un statut 200 mais une page de challenge/captcha
    # au lieu du vrai contenu : on la traite comme un échec pour forcer le
    # fallback Selenium plutôt que de parser une page vide de produits.
    lowered_snippet = resp.text[:3000].lower()
    if any(marker in lowered_snippet for marker in _SOFT_BLOCK_MARKERS):
        print(f"  [!] Page de blocage/challenge détectée sur {url} (statut 200) "
              "-> fallback Selenium nécessaire.")
        return None

    content_type = resp.headers.get("Content-Type", "").lower()
    if "json" in content_type:
        try:
            data = resp.json()
        except ValueError:
            data = None
        if isinstance(data, dict):
            html_fragment = data.get("products") or data.get("html")
            if isinstance(html_fragment, str) and html_fragment.strip():
                return BeautifulSoup(html_fragment, "html.parser")

    return BeautifulSoup(resp.text, "html.parser")


_cf_solved_domains = set()
_hard_blocked_domains = set()
_HARD_BLOCK_MARKERS = ("sorry, you have been blocked", "you are unable to access")


def _get_domain(url):
    m = re.match(r"https?://[^/]+", url)
    return m.group(0) if m else url


def get_soup_rendered(url, wait_selector=None, timeout=15, _retry=True):
    domain = _get_domain(url)
    if domain in _hard_blocked_domains:
        return None

    with _driver_lock:
        driver = get_selenium_driver()
        try:
            wait_times = [6, 10]
            for attempt in range(len(wait_times) + 1):
                driver.get(url)

                if wait_selector:
                    try:
                        first_selector = wait_selector.split(',')[0].strip()
                        WebDriverWait(driver, timeout).until(
                            EC.presence_of_element_located((By.CSS_SELECTOR, first_selector))
                        )
                    except Exception:
                        pass
                else:
                    time.sleep(random.uniform(2.5, 4.5))

                page_text_lower = driver.page_source.lower()
                if any(marker in page_text_lower for marker in _HARD_BLOCK_MARKERS):
                    _hard_blocked_domains.add(domain)
                    print(f"\n  [X] BLOCAGE DUR Cloudflare sur {domain} "
                          "(\"Sorry, you have been blocked\").")
                    print("  [X] Ce domaine est ignoré pour le reste de cette exécution.")
                    return None

                if "Just a moment" in driver.title or "Cloudflare" in driver.title:
                    if not HEADLESS and domain not in _cf_solved_domains:
                        print(f"\n  [PAUSE] Cloudflare affiche un challenge sur {domain}.")
                        print("  [PAUSE] Dans la fenêtre Chrome ouverte, résolvez-le.")
                        input("  [PAUSE] Une fois la page produit/liste bien affichée, "
                              "revenez ici et appuyez sur Entrée pour continuer... ")
                        _cf_solved_domains.add(domain)
                        html = driver.page_source
                        if "Just a moment" not in driver.title and "Cloudflare" not in driver.title:
                            return BeautifulSoup(html, "html.parser")
                        continue

                    if attempt < len(wait_times):
                        wait_s = wait_times[attempt]
                        print(f"  [i] Cloudflare détecté sur {url}, nouvelle tentative dans {wait_s}s "
                              f"(essai {attempt + 2}/{len(wait_times) + 1})...")
                        time.sleep(wait_s)
                        continue

                    print(f"  [!!!] ALERTE: Cloudflare bloque toujours Selenium sur {url}.")
                break

            html = driver.page_source
        except (InvalidSessionIdException, NoSuchWindowException, WebDriverException) as e:
            # Le navigateur a planté / la fenêtre a été fermée en cours de route.
            print(f"  [!] Session Chrome perdue sur {url} : {e}")
            close_selenium_driver()  # jette le driver mort pour forcer une recréation
            if _retry:
                print("  [i] Nouvelle tentative avec une fenêtre Chrome fraîchement relancée...")
                return get_soup_rendered(url, wait_selector=wait_selector, timeout=timeout, _retry=False)
            print(f"  [!!!] Échec persistant après relance du navigateur sur {url}. "
                  "Vérifiez que Chrome/chromedriver sont à jour et compatibles, et que rien "
                  "(antivirus, autre script) ne ferme la fenêtre automatisée.")
            return None
        except Exception as e:
            print(f"  [!] Erreur Selenium sur {url} : {e}")
            return None

    return BeautifulSoup(html, "html.parser")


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


def extract_images(soup):
    images = []
    gallery_div = soup.select_one('[data-gallery-role="gallery-placeholder"]')
    if gallery_div and gallery_div.get("data-mage-init"):
        try:
            data = json.loads(gallery_div["data-mage-init"])
            for item in data.get("mage/gallery/gallery", {}).get("data", []):
                src = _normalize_url(item.get("full") or item.get("img"))
                if src and src not in images:
                    images.append(src)
        except Exception:
            pass

    for img in soup.select(
        ".fotorama__img, .gallery-placeholder__image, .product-image-photo, img.img-fluid, "
        ".thumb-container img, .product-images img, .js-thumb, img.js-qv-product-cover, "
        "#product-modal img, .product-cover img, div.images-container img"
    ):
        if img.find_parent(class_=re.compile(r"fotorama__nav")):
            continue
        src = _normalize_url(img.get("data-full") or img.get("src") or img.get("data-image-large-src") or img.get("data-src"))
        if src and src not in images and "logo" not in src.lower():
            images.append(src)

    return images


def extract_category(soup):
    breadcrumbs = soup.select(".breadcrumbs li, .breadcrumb li, .breadcrumb-item, ol[itemscope] li, .path li, nav#breadcrumb li")
    cat_texts = []
    excluded = ("accueil", "home", "marque", "résultats de la recherche", "recherche", DEFAULT_BRAND.lower())
    for b in breadcrumbs:
        text = _clean_text(b.get_text(strip=True))
        if text and text.lower() not in excluded:
            cat_texts.append(text)
    return " > ".join(cat_texts) if cat_texts else "Inconnu"


def extract_specs(soup):
    specs = {}

    for tbl in soup.find_all("table"):
        for row in tbl.select("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) == 2:
                label = _clean_text(cells[0].get_text())
                value = _clean_text(cells[1].get_text())
                if label and value:
                    specs[label] = value

    for dl in soup.select("dl.data-sheet, section.product-features dl, dl"):
        dts = dl.find_all("dt")
        dds = dl.find_all("dd")
        if dts and len(dts) == len(dds):
            for dt, dd in zip(dts, dds):
                label = _clean_text(dt.get_text())
                value = _clean_text(dd.get_text())
                if label and value:
                    specs[label] = value

    for row in soup.select("[class*='caracteristique'] [class*='row'], .product-attribute, .spec-row, .data-item"):
        label_el = row.select_one("[class*='label'], .name")
        value_el = row.select_one("[class*='value'], .value, [class*='data']")
        if label_el and value_el:
            label = _clean_text(label_el.get_text())
            value = _clean_text(value_el.get_text())
            if label and value:
                specs.setdefault(label, value)

    return specs


def format_specs(specs):
    return " | ".join(f"{label}:{value}" for label, value in specs.items())


def get_product_details(product_url, source_name):
    images, specs, category, page_ref = [], {}, "Inconnu", ""
    try:
        # Contournement de sécurité essentiel pour MyTek
        if source_name == "MyTek":
            soup = get_soup_rendered(product_url)
        else:
            soup = get_soup(product_url)
            if soup is None:
                soup = get_soup_rendered(product_url)

        if soup is None:
            return images, specs, category, page_ref

        images = extract_images(soup)
        specs = extract_specs(soup)
        category = extract_category(soup)

        ref_tag = soup.select_one(".sku .value, .product-reference span, [itemprop='sku']")
        if ref_tag:
            page_ref = _clean_text(ref_tag.get_text(strip=True)).replace("Réf :", "").strip()

        # Fallback pour SpaceNet si les données manquent (chargement JS)
        if (len(images) < 1 or len(specs) == 0) and source_name == "SpaceNet":
            soup_r = get_soup_rendered(product_url)
            if soup_r:
                images_r = extract_images(soup_r)
                specs_r = extract_specs(soup_r)

                if len(images_r) > len(images):
                    images = images_r
                specs.update(specs_r)
                if category == "Inconnu":
                    category = extract_category(soup_r)

    except Exception as e:
        print("Erreur détails produit :", product_url, e)

    return images, specs, category, page_ref


def resolve_working_template(source):
    if source["needs_selenium"]:
        try:
            domain_root = re.match(r"https?://[^/]+", source["url_templates"][0]).group(0)
            with _driver_lock:
                driver = get_selenium_driver()
                driver.get(domain_root)
                time.sleep(random.uniform(2.0, 3.5))
        except Exception:
            pass

    for template in source["url_templates"]:
        test_url = template.format(page=1)
        print(f"  -> Test de l'URL : {test_url}")

        soup = None
        if source["needs_selenium"]:
            soup = get_soup_rendered(test_url, wait_selector=source["product_selector"])
        else:
            soup = get_soup(test_url)
            products = soup.select(source["product_selector"]) if soup is not None else []
            if not products:
                # BUG FIX: on retombait ici uniquement si soup n'était pas None.
                # Si la requête simple est rejetée (403/503 anti-bot), soup vaut None
                # et on abandonnait le site sans jamais essayer Selenium.
                reason = "requête bloquée/erreur HTTP" if soup is None else "0 produit dans le HTML reçu"
                print(f"     Échec requête normale ({reason}), tentative Selenium...")
                soup = get_soup_rendered(test_url, wait_selector=source["product_selector"])

        if soup is not None:
            products = soup.select(source["product_selector"])
            if products:
                print(f"     OK ({len(products)} produits détectés) -> URL retenue pour {source['site_name']}")
                return template

        print("     Cette URL ne renvoie aucun produit, essai suivant...")

    print(f"  [!] Aucune URL de recherche ne fonctionne pour {source['site_name']}.")
    return None


rows = []
seen_urls = set()

for source in SEARCH_SOURCES:
    print(f"\n==========================================")
    print(f" Démarrage du scraping : {source['site_name']}")
    print(f"==========================================")

    working_template = resolve_working_template(source)
    if not working_template:
        print(f"Site {source['site_name']} ignoré (aucune URL de recherche valide).")
        continue

    for page in range(1, MAX_PAGES + 1):
        url = working_template.format(page=page)
        print(f"\n=> Page {page}: {url}")

        try:
            if source["needs_selenium"]:
                soup = get_soup_rendered(url, wait_selector=source["product_selector"])
            else:
                soup = get_soup(url)
                if soup is None:
                    print("  -> Page injoignable, tentative avec Selenium...")
                    soup = get_soup_rendered(url, wait_selector=source["product_selector"])

            if soup is None:
                print(f"  [!] Impossible de charger la page {page}, arrêt de ce site.")
                break

            products = soup.select(source["product_selector"])

            if not products and not source["needs_selenium"]:
                print("  -> Aucun produit via requête normale. Tentative avec Selenium (Anti-Bot)...")
                soup = get_soup_rendered(url, wait_selector=source["product_selector"])
                products = soup.select(source["product_selector"]) if soup is not None else []

        except Exception as e:
            print(f"Erreur chargement page list : {e}")
            break

        print(f"  -> {len(products)} produits détectés.")

        if not products:
            break

        candidates = []
        for product in products:
            try:
                link_tag = product.select_one("a.product-item-link, h2.product-title a, h3.product-title a, .product-title a, .thumbnail-container a, a.thumbnail")
                if not link_tag:
                    continue

                name = link_tag.get_text(strip=True)
                product_url = link_tag.get("href", "").strip()
                if not product_url or product_url in seen_urls:
                    continue

                seen_urls.add(product_url)

                ref = ""
                sku_tag = product.select_one("div.sku, .product-reference span, .product-reference, .product-sku")
                if sku_tag:
                    ref = sku_tag.get_text(strip=True).replace("[", "").replace("]", "").replace("Réf :", "").strip()

                price_tag = product.select_one("span.price, span.final-price, .price, span[itemprop='price']")
                price = 0
                if price_tag:
                    price_text = price_tag.get_text(strip=True)
                    price_clean = re.sub(r"[^\d,.]", "", price_text).replace(",", ".")
                    try:
                        price = float(price_clean)
                    except ValueError:
                        pass

                img_tag = product.select_one("img.product-image-photo, .thumbnail-container img, img.replace-2x, img")
                image_cover = (img_tag.get("src") or img_tag.get("data-src")) if img_tag else ""

                candidates.append({
                    "name": name,
                    "product_url": product_url,
                    "ref": ref,
                    "price": price,
                    "image_cover": image_cover,
                })
            except Exception as e:
                print("  Erreur lecture fiche listing (ignorée) :", e)

        new_products = len(candidates)

        if candidates:
            with ThreadPoolExecutor(max_workers=DETAIL_WORKERS) as executor:
                future_to_candidate = {
                    executor.submit(get_product_details, c["product_url"], source["site_name"]): c
                    for c in candidates
                }
                for future in as_completed(future_to_candidate):
                    c = future_to_candidate[future]
                    try:
                        images_list, specs_dict, category, page_ref = future.result()
                    except Exception as e:
                        print(f"  Erreur produit (ignoré) : {c['product_url']} -> {e}")
                        continue

                    final_ref = c["ref"] if c["ref"] else page_ref
                    specs_dict.setdefault("Marque", DEFAULT_BRAND)
                    price = c["price"]

                    row = {
                        "Site Source": source["site_name"],
                        "Catégorie": category,
                        "Reference": final_ref,
                        "Name fr": c["name"],
                        "Meta Title fr": c["name"],
                        "Meta Description fr": f"{c['name']}, référence {final_ref}, prix {price} DT en Tunisie.",
                        "URL SIMPLIFIÉE": re.sub(r"[^a-z0-9]+", "-", c["name"].lower()).strip("-"),
                        "Price Tax Inc": round(price * 1.19, 3) if price else 0,
                        "prix reduit": price,
                        "Brand": DEFAULT_BRAND,
                        "IMAGE DE COUVERTURE URL": images_list[0] if images_list else c["image_cover"],
                        "Image URLs": " | ".join(images_list) if images_list else c["image_cover"],
                        "Caractéristiques": format_specs(specs_dict),
                        "Product Link": c["product_url"]
                    }

                    rows.append(row)
                    print(f"[{source['site_name']}] {final_ref} - {c['name'][:40]}...")

        if new_products == 0:
            print("Aucun nouveau produit sur cette page. Fin de ce site.")
            break

close_selenium_driver()

df = pd.DataFrame(rows)
df.to_excel(OUTPUT_FILE, index=False)
print(f"\nExport terminé avec succès : {len(rows)} produits enregistrés dans '{OUTPUT_FILE}'.")

if not df.empty:
    print("\nRépartition par site :")
    print(df["Site Source"].value_counts())