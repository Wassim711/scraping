"""Export iPhone 16 and 18 products and their photo URLs from SpaceNet to Excel.

Install dependencies: pip install beautifulsoup4 openpyxl
Run: python iphone_scraping_spacenet.py --workers 8
"""
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
import re
import sys
import time
import unicodedata
from pathlib import Path
from urllib.parse import parse_qsl, urlencode, urljoin, urlsplit, urlunsplit
from urllib.request import Request, urlopen

from bs4 import BeautifulSoup
from openpyxl import Workbook

BASE_URL = "https://spacenet.tn/211-iphone-tunisie?categories=iphone-16,iphone-16-pro,iphone-16-pro-max,iphone-16e,iphone-18,iphone-18-pro,iphone-18-pro-max"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"}
COLUMNS = ["Reference", "Name fr", "Meta Title fr", "Meta Description fr", "URL SIMPLIFIÉE",
           "Price Tax Inc", "prix reduit", "Brand", "IMAGE DE COUVERTURE URL", "Image URLs",
           "Caractéristiques", "Reference Supplier"]
SPEC_ALIASES = {
    "Marque": ("fabricant",),
    "GTIN": ("gtin8", "gtin12", "gtin13", "gtin14", "ean", "ean13", "code ean", "code barre"),
    "Modèle smartphone": ("modèle iphone", "modèle", "model"),
    "Système d'exploitation": ("système exploitation", "os"),
    "Processeur": ("cpu", "chipset"),
    "Référence Processeur": ("référence du processeur", "modèle processeur"),
    "Mémoire RAM": ("mémoire", "ram", "mémoire vive"),
    "Stockage": ("capacité de stockage", "mémoire interne", "rom"),
    "Taille Écran": ("taille de l'écran", "taille écran", "taille d'écran"),
    "Résolution écran": ("résolution d'écran", "résolution de l'écran", "résolution écran", "résolution"),
    "Taux de rafraîchissement": ("rafraîchissement", "refresh rate"),
    "Appareil photo principal": ("appareil photo", "appareil photo arrière", "caméra principale"),
    "Appareil Photo Frontale": ("appareil avant", "appareil photo avant", "caméra frontale", "caméra avant"),
    "SIM": ("nombre de sim", "nombre sim"),
    "Capacité batterie": ("capacité de la batterie", "capacité batterie", "batterie"),
    "Connectivité": ("connectivité sans-fil", "connectivité", "technologie de connectivité"),
    "Dimensions": ("dimension",),
    "Couleur": (),
    "Interface": ("interface de connexion", "interface", "port"),
    "Poids": (),
    "Garantie": (),
}


def normalize(text):
    plain = unicodedata.normalize("NFKD", text.casefold())
    return re.sub(r"[^a-z0-9]+", " ", "".join(c for c in plain if not unicodedata.combining(c))).strip()


def fetch(url):
    for attempt in range(3):
        try:
            with urlopen(Request(url, headers=HEADERS), timeout=25) as response:
                return BeautifulSoup(response.read().decode("utf-8", errors="replace"), "html.parser")
        except Exception:
            if attempt == 2:
                raise
            time.sleep(0.5 * (attempt + 1))


def page_url(page):
    if page == 1:
        return BASE_URL
    parts = urlsplit(BASE_URL)
    query = dict(parse_qsl(parts.query))
    query['page'] = str(page)
    return urlunsplit((parts.scheme, parts.netloc, parts.path, urlencode(query), parts.fragment))


def price_number(text):
    value = re.sub(r'[^\d,.]', '', text)
    if not value:
        return 0.0
    if ',' in value and '.' in value:
        decimal = ',' if value.rfind(',') > value.rfind('.') else '.'
        value = value.replace('.' if decimal == ',' else ',', '').replace(decimal, '.')
    elif ',' in value:
        value = value.replace(',', '.')
    try:
        return float(value)
    except ValueError:
        return 0.0


def listing_products(soup, url):
    products = []
    container = soup.select_one('#js-product-list')
    if container is None:
        raise ValueError('Product listing missing')
    for item in container.select('div.field-product-item, article.product-miniature'):
        link = item.select_one('h2.product_name a, .product-title a, h2 a, h3 a')
        if not link or not link.get('href'):
            continue
        name = link.get_text(' ', strip=True)
        brand = item.select_one('img.manufacturer-logo')
        brand_name = brand.get('alt', '').strip() if brand else ''
        normalized_name = normalize(name)
        if not re.search(r'\biphone\s+(?:16e?|18)(?:\b|(?=\s))', normalized_name):
            continue
        ref = item.select_one('div.product-reference span, .product-reference span')
        price = item.select_one('span.price, .price')
        cover = item.select_one('img.product_image, .product-thumbnail img')
        products.append({
            'url': urljoin(url, link['href']), 'name': name,
            'reference': ref.get_text(' ', strip=True) if ref else '', 'brand': brand_name,
            'price': price_number(price.get_text(' ', strip=True)) if price else 0.0,
            'cover': urljoin(url, cover.get('data-src') or cover['src']) if cover and (cover.get('data-src') or cover.get('src')) else '',
        })
    return products


def image_urls(soup, product_url, schema, listing_cover):
    images = []
    seen = set()

    def add(src):
        if not isinstance(src, str) or not src.strip() or src.startswith('data:'):
            return
        src = urljoin(product_url, src.strip())
        if urlsplit(src).scheme not in ('http', 'https'):
            return
        # PrestaShop serves different sizes of the same image under the same ID.
        path = urlsplit(src).path
        match = re.search(r'/(\d+)(?:-[\w-]+)?/[^/]+\.(?:jpe?g|png|webp)', path, re.I)
        key = ('prestashop', match.group(1)) if match else ('url', src.split('?')[0])
        if key not in seen:
            seen.add(key)
            images.append(src)

    cover = soup.select_one('img.js-qv-product-cover, #bigpic, .product-cover img')
    if cover:
        add(cover.get('data-image-large-src') or cover.get('data-zoom-image') or cover.get('src'))
    if not images:
        add(listing_cover)
    gallery = schema.get('image', [])
    for value in gallery if isinstance(gallery, list) else [gallery]:
        add(value.get('url') if isinstance(value, dict) else value)
    for img in soup.select('.product-images img, img.thumb.js-thumb'):
        add(img.get('data-image-large-src') or img.get('data-zoom-image') or img.get('data-large-image') or img.get('data-src') or img.get('src'))
    for link in soup.select('.product-images a[href], .product-cover a[href]'):
        if re.search(r'\.(?:jpe?g|png|webp)(?:\?|$)', link['href'], re.I):
            add(link['href'])
    return images


def product_schema(soup):
    for script in soup.select('script[type="application/ld+json"]'):
        try:
            data = json.loads(script.get_text())
        except (ValueError, TypeError):
            continue
        nodes = data if isinstance(data, list) else [data]
        for node in nodes:
            if isinstance(node, dict):
                if node.get('@type') == 'Product':
                    return node
                nodes.extend(node.get('@graph', []))
    return {}


def extract_specs(soup, schema, name, brand):
    fields = {}
    for label in soup.select('dl.data-sheet dt'):
        value = label.find_next_sibling()
        if value and value.name == 'dd':
            key = normalize(label.get_text(strip=True))
            fields.setdefault(key, []).append(' '.join(value.stripped_strings))
    summary_fields = {}
    summary = soup.select_one('[id^="product-description-short"]')
    if summary:
        for part in re.split(r'\s+[-–]\s+', summary.get_text(' ', strip=True)):
            label, sep, value = part.partition(':')
            if sep and value.strip():
                summary_fields.setdefault(normalize(label), [value.strip()])
    if 'stockage' in summary_fields:
        fields['stockage'] = summary_fields['stockage']
    for key, values in summary_fields.items():
        fields.setdefault(key, values)
    specs = {}
    for key, aliases in SPEC_ALIASES.items():
        for label in (key, *aliases):
            values = [value for value in fields.get(normalize(label), [])
                      if normalize(value) not in ('autre', 'autres', 'non renseigne', 'n a')]
            if values:
                specs[key] = ', '.join(dict.fromkeys(values))
                break
    candidates = [specs.pop('GTIN', ''), *(schema.get(key, '') for key in ('gtin', 'gtin13', 'gtin14', 'gtin12', 'gtin8'))]
    for candidate in candidates:
        code = str(candidate).strip()
        if re.fullmatch(r'(?:[0-9]{8}|[0-9]{12,14})', code) and code.strip('0'):
            specs['GTIN'] = code
            break
    if brand:
        specs.setdefault('Marque', brand)
    designation = re.split(r'\b' + re.escape(brand) + r'\b', name, maxsplit=1, flags=re.I)[-1].strip() if brand else name
    if specs.get('Couleur'):
        designation = re.sub(r'\s+' + re.escape(specs['Couleur']) + r'$', '', designation, flags=re.I)
    specs.setdefault('Modèle smartphone', designation.strip(' -/') or name)
    if specs.get('Garantie'):
        specs['Garantie'] = specs['Garantie'].split(' + ')[0].strip()
    return ' | '.join(f"{k}:{specs[k].replace('|', '/')}" for k in SPEC_ALIASES if specs.get(k))


def storage_discrepancy(soup):
    title = soup.select_one('h1')
    if not title:
        return ''
    title_storage = re.search(r'\b(\d+)\s*(go|to)\b', title.get_text(' ', strip=True), re.I)
    if not title_storage:
        return ''
    for label in soup.select('dl.data-sheet dt'):
        if normalize(label.get_text(' ', strip=True)) == 'stockage':
            value = label.find_next_sibling('dd')
            sheet_storage = re.search(r'\b(\d+)\s*(go|to)\b', value.get_text(' ', strip=True), re.I) if value else None
            if sheet_storage and (title_storage.group(1), title_storage.group(2).lower()) != (sheet_storage.group(1), sheet_storage.group(2).lower()):
                return f"Titre: {title_storage.group(0)}; fiche technique: {sheet_storage.group(0)}"
    return ''


def base_row(product):
    name, ref, price = product['name'], product['reference'], product['price']
    return {
        'Reference': ref, 'Name fr': name, 'Meta Title fr': name,
        'Meta Description fr': f"{name}, référence {ref}. Caractéristiques et photos sur SpaceNet.",
        'URL SIMPLIFIÉE': normalize(name).replace(' ', '-'),
        'Price Tax Inc': round(price * 1.19, 3) if price else None, 'prix reduit': price or None,
        'Brand': product['brand'], 'Reference Supplier': ref,
        'IMAGE DE COUVERTURE URL': product['cover'], 'Image URLs': product['cover'],
    }


def make_row(product):
    soup = fetch(product['url'])
    schema = product_schema(soup)
    row = base_row(product)
    ref = schema.get('sku') or product['reference']
    name = schema.get('name') or product['name']
    brand = schema.get('brand') or row['Brand']
    if isinstance(brand, dict):
        brand = brand.get('name') or row['Brand']
    images = image_urls(soup, product['url'], schema, product['cover'])
    meta = soup.select_one('meta[name="description"][content]')
    row.update({'Reference': ref, 'Reference Supplier': ref, 'Name fr': name, 'Brand': brand,
                'Meta Title fr': soup.title.get_text(strip=True) if soup.title else name,
                'Caractéristiques': extract_specs(soup, schema, name, brand),
                '_storage_conflict': storage_discrepancy(soup), '_url': product['url'],
                'IMAGE DE COUVERTURE URL': images[0] if images else '', 'Image URLs': ' | '.join(images)})
    if meta and meta['content'].strip():
        row['Meta Description fr'] = meta['content'].strip()
    if not ref or not soup.select_one('dl.data-sheet dt, [id^="product-description-short"]'):
        return row, 'Missing product reference or specifications'
    if not images or not (schema.get('image') or soup.select_one('.product-images img, img.thumb.js-thumb, img.js-qv-product-cover')):
        return row, 'Product gallery missing'
    return row, None


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workers', type=int, default=8, help='Concurrent product requests (default: 8)')
    parser.add_argument('--output', default='spacenet_iphone_16_18.xlsx')
    args = parser.parse_args()
    if args.workers < 1:
        parser.error('--workers must be at least 1')
    products, seen = [], set()
    page = 1
    try:
        while True:
            url = page_url(page)
            print(f'Listing page {page}: {url}', flush=True)
            listing = fetch(url)
            found = listing_products(listing, url)
            new = [p for p in found if p['url'] not in seen]
            if not new:
                raise RuntimeError(f'Expected iPhone 16 or 18 products on listing page {page}, found no new products.')
            for product in new:
                if product['url'] not in seen:
                    products.append(product)
                    seen.add(product['url'])
            pagination = listing.select_one('#js-product-list nav.pagination')
            if pagination is None or not pagination.select_one('a.next[href], a[rel~=next][href]'):
                break
            page += 1
    except Exception as exc:
        print(f'Listing failed: {exc}', file=sys.stderr)
        return 1

    rows = [None] * len(products)
    failures = []
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(make_row, product): (i, product) for i, product in enumerate(products)}
        for future in as_completed(futures):
            i, product = futures[future]
            try:
                rows[i], error = future.result()
                print(f"[{i + 1}/{len(products)}] {product['name']}", flush=True)
                if error:
                    failures.append((product['url'], error))
            except Exception as exc:
                failures.append((product['url'], str(exc)))
                rows[i] = base_row(product)
                print(f"Failed: {product['url']}: {exc}", file=sys.stderr)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'iPhone 16 et 18'
    sheet.append(COLUMNS)
    for row in rows:
        if row is not None:
            sheet.append([row.get(column) for column in COLUMNS])
    conflicts = [row for row in rows if row and row.get('_storage_conflict')]
    if conflicts:
        review = workbook.create_sheet('Stockage à vérifier')
        review.append(['Reference', 'Name fr', 'URL', 'Différence'])
        for row in conflicts:
            review.append([row['Reference'], row['Name fr'], row['_url'], row['_storage_conflict']])
    target = Path(args.output)
    if failures:
        errors = workbook.create_sheet('Fiches incomplètes')
        errors.append(['URL', 'Erreur'])
        for url, error in failures:
            errors.append([url, error])
        target = target.with_name(target.stem + '.partial' + target.suffix)
    workbook.save(target)
    print(f"Saved {sum(row is not None for row in rows)} of {len(products)} products to {target}")
    if failures:
        for url, error in failures:
            print(f'Incomplete: {url}: {error}', file=sys.stderr)
        return 1
    return 0


if __name__ == '__main__':
    sys.exit(main())
