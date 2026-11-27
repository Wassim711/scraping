from selenium import webdriver
from bs4 import BeautifulSoup
import pandas as pd
import time
import re

URL = "https://www.tunisianet.com.tn/telephonie-tunisie/smartphone-mobile-tunisie/iphone.html?categoryId=760&p=1&filter%5Bmodele%5D=13976"

# ---------------- SELENIUM SETUP ----------------
options = webdriver.ChromeOptions()
options.add_argument("--headless")
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")
options.add_argument("user-agent=Mozilla/5.0")

driver = webdriver.Chrome(options=options)
driver.get(URL)

time.sleep(5)

soup = BeautifulSoup(driver.page_source, "html.parser")

items = soup.select("div.thumbnail-container")

rows = []

# ---------------- GET IMAGES (TUNISIANET PRODUCT PAGE) ----------------
def get_product_images(driver, product_url):
    images = []

    try:
        driver.get(product_url)
        time.sleep(2)

        soup = BeautifulSoup(driver.page_source, "html.parser")

        # THUMB IMAGES (MAIN LOGIC)
        thumbs = soup.select("img.thumb.js-thumb")
        for img in thumbs:
            src = (
                img.get("data-image-large-src")
                or img.get("data-image-medium-src")
                or img.get("src")
            )
            if src and src not in images:
                images.append(src)

        # FALLBACK (MAIN IMAGE)
        if not images:
            main_img = soup.select_one("img[itemprop='image']")
            if main_img and main_img.get("src"):
                images.append(main_img["src"])

    except Exception as e:
        print("Erreur images:", product_url, e)

    return images


# ---------------- LOOP PRODUCTS ----------------
for item in items:

    # PRODUCT NAME
    name_tag = item.select_one("h2.product-title a")
    name = name_tag.get_text(strip=True) if name_tag else ""

    # PRODUCT URL
    url = name_tag["href"] if name_tag else ""

    # REFERENCE / SKU
    ref_tag = item.select_one("span.product-reference")
    reference = ref_tag.get_text(strip=True).replace("[", "").replace("]", "") if ref_tag else ""

    # PRICE
    price_tag = item.select_one("span.price")
    price_text = price_tag.get_text(strip=True) if price_tag else "0"

    price_clean = re.sub(r"[^\d,\.]", "", price_text).replace(",", ".")
    price = float(price_clean) if price_clean else 0

    # BRAND
    brand_tag = item.select_one("div.product-manufacturer img")
    brand = brand_tag["alt"] if brand_tag else ""

    # STOCK
    stock_tag = item.select_one("#stock_availability span")
    stock = stock_tag.get_text(strip=True) if stock_tag else ""

    # DESCRIPTION (OPTIONAL)
    desc_tag = item.select_one(".search-short-description")
    description = desc_tag.get_text(strip=True) if desc_tag else ""

    # ---------------- GET IMAGES ----------------
    images_list = []
    if url:
        images_list = get_product_images(driver, url)

    # ---------------- ROW ----------------
    row = {
        "Product ID": "",
        "Reference": reference,
        "Name fr": name,
        "Active (0=No, 1=Yes)": 1,

        "Short Description fr": description,
        "Long Description fr": description,

        "Meta Title fr": name,
        "Meta Description fr": description,

        "URL SIMPLIFIÉE": re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-"),

        "PRIX DE VENTE (HT)": price,
        "tva": 19,
        "TAX": "",
        "Price Tax Inc": price * 1.19,

        "prix reduit": "",
        "Quantity": 10 if "stock" in stock.lower() else 0,
        "QUANTITÉ MINIMALE": 1,

        "Brand (Manufacturer)": brand,
        "Supplier References": reference,

        "Default Category": "Smartphones",
        "Categories (x,y,z...)": "Tunisianet",

        # ---------------- IMAGES ----------------
        "IMAGE DE COUVERTURE URL": images_list[0] if images_list else "",
        "Image URLs (x,y,z...)": ",".join(images_list),

        "Legende des Images (x,y,z...)": name,

        "Visibility": "both",

        "DISPONIBLE À LA VENTE (0=No, 1=Yes)": 1 if "stock" in stock.lower() else 0,
        "AFFICHER PRIX (0=No, 1=Yes)": 1,
        "On Sale (0=No, 1=Yes)": 0,

        "Condition": "new",
        "MPN": reference,

        "COMPORTEMENT SI RUPTURE DE STOCK": "deny",
        "LIBELLÉ SI RUPTURE DE STOCK (BACK-ORDER)": ""
    }

    rows.append(row)

# ---------------- CLEAN ----------------
driver.quit()

# ---------------- EXPORT ----------------
df = pd.DataFrame(rows)
df.to_excel("tunisianet_products.xlsx", index=False)

print("Export terminé :", len(rows), "produits")