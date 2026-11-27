import json
import re
import time

import pandas as pd
import requests
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ---------------- CONFIG ----------------
BASE_URL = "https://www.mytek.tn/informatique/tablettes-tactiles/tablettes-android.html?srsltid=AfmBOoqj0G5mbgNbzcjK6-lON93Nxkow3AZ1eN0OuQER4OCGGVw6mr5g"
OUTPUT_FILE = "mytek_tablette_image_urls.xlsx"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
}

REQUEST_DELAY = 1.5  # seconds between requests, be polite

PRODUCT_CONTAINER_SELECTORS = [
    "div.product-container",
    "div.card-body",
    "div.product-item-info",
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
            "img.gallery-placeholder__image",
            ".fotorama__img",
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


def _extract_from_gallery_json(soup):
    images = []

    gallery_div = soup.select_one('[data-gallery-role="gallery-placeholder"]')
    if gallery_div and gallery_div.get("data-mage-init"):
        try:
            data = json.loads(gallery_div["data-mage-init"])
            gallery_data = data.get("mage/gallery/gallery", {}).get("data", [])
            for item in gallery_data:
                src = _normalize_url(item.get("full") or item.get("img"))
                if src and src not in images:
                    images.append(src)
        except (json.JSONDecodeError, AttributeError):
            pass

    if images:
        return images

    for script in soup.find_all("script", type="text/x-magento-init"):
        if not script.string or "gallery" not in script.string:
            continue
        try:
            data = json.loads(script.string)
        except json.JSONDecodeError:
            continue
        for _selector, config in data.items():
            gallery_cfg = config.get("mage/gallery/gallery") if isinstance(config, dict) else None
            if not gallery_cfg:
                continue
            for item in gallery_cfg.get("data", []):
                src = _normalize_url(item.get("full") or item.get("img"))
                if src and src not in images:
                    images.append(src)

    return images


def _extract_from_img_tags(soup):
    images = []
    for img in soup.select(
        "img.img-fluid, .fotorama__img, .gallery-placeholder__image, .product-image-photo"
    ):
        src = _normalize_url(img.get("src") or img.get("data-src") or img.get("data-image"))
        if src and src not in images:
            images.append(src)
    return images


def get_product_images(product_url):
    global _debug_saved_once
    images = []
    try:
        soup = get_soup(product_url)

        images = _extract_from_gallery_json(soup)

        if not images:
            images = _extract_from_img_tags(soup)

        if not images:
            soup = get_soup_rendered(product_url)
            images = _extract_from_gallery_json(soup) or _extract_from_img_tags(soup)

        if not images and DEBUG_SAVE_FAILED_PRODUCT_PAGE and not _debug_saved_once:
            with open("debug_product_page.html", "w", encoding="utf-8") as f:
                f.write(soup.prettify())
            _debug_saved_once = True
            print(f"  -> Aucune image trouvée, HTML sauvegardé dans debug_product_page.html ({product_url})")

    except Exception as e:
        print("Erreur images :", product_url, e)

    return images


# -------------------------------------------------
# COLLECT PRODUCT PAGE LINKS FROM THE CATEGORY PAGE
# -------------------------------------------------
rows = []

print(f"Fetching {BASE_URL}")
soup = get_soup(BASE_URL)

products = select_products(soup)
real_products = [p for p in products if p.select_one("a.product-item-link")]

print(f"{len(products)} conteneurs trouvés, {len(real_products)} avec données réelles (HTML brut)")

if not real_products:
    print("Données absentes du HTML brut -> rendu JS requis, chargement via navigateur (une seule requête)...")
    soup = get_soup_rendered(BASE_URL)
    products = select_products(soup)
    real_products = [p for p in products if p.select_one("a.product-item-link")]
    print(f"Après rendu navigateur : {len(real_products)} produits avec données réelles")

products = real_products

if not products:
    with open("debug_category_page.html", "w", encoding="utf-8") as f:
        f.write(soup.prettify())
    print("Toujours aucun produit détecté -> HTML sauvegardé dans debug_category_page.html pour inspection")

for product in products:
    try:
        link = product.select_one("a.product-item-link")
        if not link:
            continue

        name = link.get_text(strip=True)
        product_url = link.get("href", "").strip()
        if not product_url:
            continue

        sku_tag = product.select_one("div.sku")
        reference = ""
        if sku_tag:
            reference = sku_tag.get_text(strip=True).replace("[", "").replace("]", "")

        # ---------------- GET ALL IMAGES (visits product page) ----------------
        time.sleep(REQUEST_DELAY)
        images_list = get_product_images(product_url)

        row = {
            "Reference": reference,
            "Name fr": name,
            "Product URL": product_url,
            "Image URLs": " | ".join(images_list),
        }

        rows.append(row)
        print(reference, "-", name, f"({len(images_list)} image(s))")

    except Exception as e:
        print("Erreur produit :", e)

# -------------------------------------------------
# EXPORT
# -------------------------------------------------
df = pd.DataFrame(rows)
df.to_excel(OUTPUT_FILE, index=False)
print(f"Export terminé : {len(rows)} produits")