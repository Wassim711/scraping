"""Best Buy Tunisie public catalogue exporter.
Install: python -m pip install requests beautifulsoup4 openpyxl
Run: python onduleur_bestbuy-scraper.py
The current storefront uses a public JSON feed, not WooCommerce selectors.
"""
import json
import re
import sys
import time
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import quote, urljoin

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

API_URL = "https://api.toutproduits.com/api/v1/products"
CATEGORY = "onduleur-on-line-tunisie"
OUTPUT_FILE = "bestbuy_onduleurs_online_apc.xlsx"
PER_PAGE = 50
MAX_PAGES = 100  # Safety limit; stop automatically at the API's last page.
REQUEST_DELAY = 2
DEFAULT_BRAND = "APC"
PRICE_MULTIPLIER = Decimal("1.19")  # Preserves your original calculation.
# Set PRICE_MULTIPLIER to Decimal("1") if no additional markup is wanted.
_debug_unmatched_printed = False

COLUMNS = ["Reference", "Name fr", "Meta Title fr", "Meta Description fr",
           "URL SIMPLIFIÉE", "Price Tax Inc", "prix reduit", "Brand",
           "IMAGE DE COUVERTURE URL", "Image URLs", "Caractéristiques",
           "Reference Supplier"]

WANTED_SPECS = [
    ("Nombre de prises", ["nombre de prises", "nombre prises"]),
    ("Ecran", ["ecran", "affichage", "display"]),
    ("Puissance", ["puissance", "puissance de sortie", "puissance en watts"]),
    ("Puissance en VA", ["puissance en va", "puissance en volts", "puissance apparente", "puissance onduleur on"]),
    ("Tension d entrée", ["tension d entree", "tension dentree", "tension nominale dentree"]),
    ("Tension de sortie", ["tension de sortie", "tension nominale de sortie"]),
    ("Interfaces standard", ["interfaces standard", "interface standard", "connectivite"]),
    ("Autonomie Batterie", ["autonomie batterie", "autonomie de la batterie", "autonomie"]),
    ("Connecteurs", ["connecteurs", "connecteur", "connectique", "prises sorties", "prises de sortie", "sorties", "entree sortie", "prises"]),
    ("Fréquence", ["frequence", "frequence de sortie"]),
    ("Couleur", ["couleur", "couleurs", "color"]),
    ("Poids", ["poids", "poids de lappareil"]),
    ("Garantie", ["garantie", "garantie onduleur on", "warranty"]),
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
            print("  -> Labels trouvés mais non utilisés :", unmatched)
        _debug_unmatched_printed = True

    return result


def format_specs(specs):
    filtered = filter_and_order_specs(specs)
    values = dict(filtered)
    power = values.get("Puissance", "")
    watts = re.search(r"([\d\s.,]+\s*(?:watts?|w))\b", power, re.I)
    va = re.search(r"([\d\s.,]+\s*(?:kva|va))\b", power, re.I)
    if watts:
        values["Puissance"] = watts.group(1).strip()
    elif va:
        values.pop("Puissance", None)
    if va and "Puissance en VA" not in values:
        values["Puissance en VA"] = va.group(1).strip()
    return " | ".join(f"{label}:{str(values[label]).replace('|', '/')}" for label, _ in WANTED_SPECS if values.get(label))


def clean_text(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def extract_specs(product):
    specs = {}
    for item in product.get("attribute_values") or []:
        attribute = item.get("attribute") or {}
        label, value = clean_text(attribute.get("name")), clean_text(item.get("value"))
        if label and value:
            specs.setdefault(label, value)
    for field in ("short_description", "description"):
        soup = BeautifulSoup((product.get(field) or "").replace("\\n", "\n"), "html.parser")
        for row in soup.select("tr"):
            cells = row.find_all(["th", "td"])
            if len(cells) == 2:
                label, value = [clean_text(c.get_text(" ", strip=True)) for c in cells]
                if label and value:
                    specs.setdefault(label, value)
        for br in soup.find_all("br"):
            br.replace_with("\n")
        for node in soup.find_all(["p", "li"]):
            node.append("\n")
        for line in soup.get_text().splitlines():
            line = clean_text(line).lstrip("–—-• ")
            if ":" in line:
                label, value = (clean_text(x) for x in line.split(":", 1))
                if label and value and len(label) < 80:
                    specs.setdefault(label, value)
            elif re.search(r"\b(?:ecran|lcd)\b", _normalize_label(line)):
                specs.setdefault("Ecran", line)
    if not any(_normalize_label(k) in ("nombre de prises", "nombre prises") for k in specs):
        for label, value in list(specs.items()):
            if _normalize_label(label) in ("prises de sortie", "prises sorties", "sorties"):
                counts = re.findall(r"(\d+)\s*[x×]\s*(?:prises?\s*)?(?:iec|cei|schuko)", value, re.I)
                if counts:
                    specs["Nombre de prises"] = str(sum(map(int, counts)))
                    break
    if not any(_normalize_label(label) == "couleur" for label in specs):
        colour = re.search(r"\b(noir|blanc|gris)\b", product.get("name") or "", re.I)
        if colour:
            specs["Couleur"] = colour.group(1).capitalize()
    statuses = {"in_stock": "En stock", "out_of_stock": "Rupture de stock",
                "on_demand": "Disponible sur commande"}
    status = product.get("stock_status")
    if status:
        specs["DISPONIBILITÉ"] = statuses.get(status, status)
    reference = str(product.get("sku") or "").strip()
    if not reference:
        match = re.search(r"\s-\s*([A-Za-z0-9][A-Za-z0-9/-]+)\s*$", product.get("name") or "")
        reference = match.group(1) if match else ""
    specs["Reference"] = reference
    brand = product.get("brand")
    specs["Marque"] = (brand.get("name") if isinstance(brand, dict) else brand) or DEFAULT_BRAND
    return specs


def image_url(value):
    if not value:
        return ""
    if value.startswith(("http://", "https://")):
        return value
    return urljoin("https://api.toutproduits.com/storage/", value)


def product_row(product):
    name = clean_text(product.get("name"))
    if not name:
        raise ValueError("Produit sans nom: " + str(product.get("id")))
    try:
        price = Decimal(str(product["price"]))
        if not price.is_finite() or price < 0:
            raise ValueError("Prix invalide")
    except (KeyError, InvalidOperation, ValueError) as exc:
        raise ValueError(f"Prix absent ou invalide pour {name}") from exc
    images = []
    cover = image_url(product.get("thumbnail_url") or product.get("thumbnail"))
    if cover:
        images.append(cover)
    for img in product.get("images") or []:
        value = image_url(img.get("url") or img.get("path"))
        if value and value not in images:
            images.append(value)
    specs = extract_specs(product)
    reference = specs["Reference"]
    return {
        "Reference": reference,
        "Name fr": name,
        "Meta Title fr": name,
        "Meta Description fr": f"{name}, référence {reference}, prix {price} DT en Tunisie.",
        "URL SIMPLIFIÉE": product.get("slug") or re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-"),
        "Price Tax Inc": float((price * PRICE_MULTIPLIER).quantize(Decimal("0.001"))),
        "prix reduit": float(price),
        "Brand": specs["Marque"],
        "IMAGE DE COUVERTURE URL": images[0] if images else "",
        "Image URLs": " | ".join(images),
        "Caractéristiques": format_specs(specs),
        "Reference Supplier": reference,
    }


def fetch_json(session, url, params=None, data_type=list):
    for attempt in range(3):
        try:
            response = session.get(url, params=params, timeout=(15, 45))
        except (requests.Timeout, requests.ConnectionError):
            if attempt == 2:
                raise
            time.sleep(2 ** (attempt + 1))
            continue
        if response.status_code in (429, 500, 502, 503, 504) and attempt < 2:
            time.sleep(2 ** (attempt + 1))
            continue
        response.raise_for_status()
        try:
            payload = response.json()
        except ValueError as exc:
            Path("debug_products_response.html").write_text(response.text, encoding="utf-8")
            raise RuntimeError("Réponse non JSON; voir debug_products_response.html") from exc
        if not isinstance(payload, dict) or payload.get("success") is False or not isinstance(payload.get("data"), data_type):
            Path("debug_products_response.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            raise RuntimeError("Format API inattendu; voir debug_products_response.json")
        return payload
    raise RuntimeError("Impossible de charger les produits")


def fetch_page(session, page):
    params = {"category": CATEGORY, "per_page": PER_PAGE, "page": page}
    return fetch_json(session, API_URL, params=params)


def fetch_product_details(session, product):
    # Search responses contain only the primary image. Detail responses carry
    # the complete gallery. Never traverse 'related': those images belong to
    # other products.
    slug = product.get("slug")
    if not slug:
        raise RuntimeError("Slug absent: galerie impossible à charger")
    url = API_URL + "/" + quote(slug, safe="")
    detail = fetch_json(session, url, data_type=dict)["data"]
    if detail.get("id") != product.get("id"):
        raise RuntimeError(f"Identifiant produit inattendu: {slug}")
    if not isinstance(detail.get("images"), list):
        raise RuntimeError(f"Galerie absente de la réponse détaillée: {slug}")
    result = dict(product)
    # Details contain the structured attributes and complete gallery.
    result["images"] = sorted(detail["images"], key=lambda img: img.get("order") or 0)
    result["attribute_values"] = detail.get("attribute_values") or []
    for field in ("short_description", "description", "brand"):
        if detail.get(field):
            result[field] = detail[field]
    result["thumbnail_url"] = detail.get("thumbnail_url") or product.get("thumbnail_url")
    result["thumbnail"] = detail.get("thumbnail") or product.get("thumbnail")
    print(f"  {product.get('sku', slug)}: {len(result['images'])} photo(s) dans la galerie")
    return result


def collect_products():
    products, seen = [], set()
    with requests.Session() as session:
        session.headers.update({"Accept": "application/json", "User-Agent": "BestBuyCatalogueExporter/2.0"})
        for page in range(1, MAX_PAGES + 1):
            print(f"Catégorie {CATEGORY!r}, page {page}...")
            payload = fetch_page(session, page)
            batch = payload["data"]
            meta = payload.get("meta") or {}
            print(f"  {len(batch)} produits reçus; total annoncé: {meta.get('total', '?')}")
            for product in batch:
                if not re.search(r"\bapc\b", _normalize_label(product.get("name") or "")):
                    continue
                key = product.get("id") or product.get("slug")
                if key is None:
                    raise RuntimeError("Produit sans identifiant dans la réponse API")
                if key not in seen:
                    seen.add(key)
                    time.sleep(REQUEST_DELAY)
                    products.append(fetch_product_details(session, product))
            last_page = meta.get("last_page")
            if last_page is not None and page >= int(last_page):
                return products
            if not batch:
                if last_page is not None and page < int(last_page):
                    raise RuntimeError("Page vide avant la dernière page annoncée")
                return products
            time.sleep(REQUEST_DELAY)
    raise RuntimeError("MAX_PAGES atteint; export interrompu pour éviter un fichier incomplet")


def export_rows(rows, destination):
    if not rows:
        raise RuntimeError("Aucun produit reçu. Aucun fichier Excel existant n'a été remplacé.")
    book = Workbook()
    sheet = book.active
    sheet.title = "Produits"
    sheet.append(COLUMNS)
    for row in rows:
        sheet.append([row[column] for column in COLUMNS])
        # Keep externally supplied text as text, including leading = characters.
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
        for col in (6, 7):
            sheet.cell(sheet.max_row, col).number_format = "0.000"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    destination = Path(destination).resolve()
    temporary = destination.with_name(destination.stem + ".tmp.xlsx")
    book.save(temporary)
    temporary.replace(destination)
    return destination


def main():
    products = collect_products()
    rows = [product_row(product) for product in products]
    destination = export_rows(rows, OUTPUT_FILE)
    print(f"Export terminé : {len(rows)} produits -> {destination}")


if __name__ == "__main__":
    try:
        main()
    except (requests.RequestException, OSError, RuntimeError, ValueError) as exc:
        print(f"ERREUR: {exc}", file=sys.stderr)
        print("Export non terminé. Si Excel est ouvert, fermez-le puis réessayez.", file=sys.stderr)
        sys.exit(1)
