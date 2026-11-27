"""Export t dagger headsets and their product photo URLs from Spacenet to Excel.

Install dependencies: pip install beautifulsoup4 openpyxl
Run: python scraper-spacenet.py --workers 8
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

BASE_URL = "https://spacenet.tn/259-micro-casque-gamer?marques=t-dagger"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"}
COLUMNS = ["Reference", "Name fr", "Meta Title fr", "Meta Description fr", "URL SIMPLIFIÉE",
           "Price Tax Inc", "prix reduit", "Brand", "IMAGE DE COUVERTURE URL", "Image URLs",
           "Caractéristiques", "Reference Supplier"]
SPEC_ALIASES = {
    "Modèle Casque": ("modèle", "modèle de casque"),
    "Marque": ("fabricant",),
    "gtin": ("gtin8", "gtin12", "gtin13", "gtin14", "ean", "ean13", "code ean"),
    "Gamer": ("gaming",),
    "Connectivités": ("connectivité", "technologie de connectivité"),
    "Type de Micro Casque": ("type de casque", "type de micro-casque"),
    "Type de Câble": ("type de câble", "type du câble"),
    "Couleur": (),
    "Autonomie": ("autonomie de la batterie",),
    "Capacité de la batterie": ("capacité batterie", "capacité de batterie"),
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
        if normalize(brand_name) != 't dagger' and (brand_name or 't dagger' not in normalize(name).split()):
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
    summary = soup.select_one('[id^="product-description-short"]')
    if summary:
        for part in re.split(r'\s+[-–]\s+', summary.get_text(' ', strip=True)):
            label, sep, value = part.partition(':')
            if sep and value.strip():
                fields.setdefault(normalize(label), [value.strip()])
    specs = {}
    for key, aliases in SPEC_ALIASES.items():
        for label in (key, *aliases):
            values = fields.get(normalize(label), [])
            if values:
                specs[key] = ', '.join(dict.fromkeys(values))
                break
    specs.setdefault('Marque', brand)
    designation = re.split(r'\b' + re.escape(brand) + r'\b', name, maxsplit=1, flags=re.I)[-1].strip()
    if specs.get('Couleur'):
        designation = re.sub(r'\s+' + re.escape(specs['Couleur']) + r'$', '', designation, flags=re.I)
    specs.setdefault('Modèle Casque', designation or name)
    if re.search(r'\bmicro[ -]casque\b', name, re.I):
        specs.setdefault('Type de Micro Casque', 'Micro Casque')
    if re.search(r'\b(gamer|gaming)\b', name, re.I):
        specs.setdefault('Gamer', 'Oui')
    interfaces = fields.get('interface') or fields.get('interface de casque') or []
    if interfaces:
        connections = [specs.get('Connectivités'), *interfaces]
        specs['Connectivités'] = ', '.join(dict.fromkeys(filter(None, connections)))
    candidates = [specs.pop('gtin', ''), *(schema.get(k, '') for k in ('gtin', 'gtin13', 'gtin14', 'gtin12', 'gtin8'))]
    for value in candidates:
        code = str(value).strip()
        if re.fullmatch(r'(?:[0-9]{8}|[0-9]{12,14})', code) and code.strip('0'):
            specs['gtin'] = code
            break
    return ' | '.join(f'{k}:{specs[k]}' for k in SPEC_ALIASES if specs.get(k))


def base_row(product):
    name, ref, price = product['name'], product['reference'], product['price']
    return {
        'Reference': ref, 'Name fr': name, 'Meta Title fr': name,
        'Meta Description fr': f"{name}, référence {ref}. Caractéristiques et photos sur SpaceNet.",
        'URL SIMPLIFIÉE': normalize(name).replace(' ', '-'),
        'Price Tax Inc': round(price * 1.19, 3), 'prix reduit': price,
        'Brand': product['brand'] or 't dagger', 'Reference Supplier': ref,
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
    if normalize(brand) != 't dagger':
        raise ValueError(f'Unexpected product brand: {brand}')
    images = image_urls(soup, product['url'], schema, product['cover'])
    meta = soup.select_one('meta[name="description"][content]')
    row.update({'Reference': ref, 'Reference Supplier': ref, 'Name fr': name, 'Brand': brand,
                'Meta Title fr': soup.title.get_text(strip=True) if soup.title else name,
                'Caractéristiques': extract_specs(soup, schema, name, brand),
                'IMAGE DE COUVERTURE URL': images[0] if images else '', 'Image URLs': ' | '.join(images)})
    if meta and meta['content'].strip():
        row['Meta Description fr'] = meta['content'].strip()
    if not ref or not product['price'] or not soup.select_one('dl.data-sheet dt, [id^="product-description-short"]'):
        return row, 'Missing product reference, price or specifications'
    if not images or not (schema.get('image') or soup.select_one('.product-images img, img.thumb.js-thumb, img.js-qv-product-cover')):
        return row, 'Product gallery missing'
    return row, None


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workers', type=int, default=8, help='Concurrent product requests (default: 8)')
    parser.add_argument('--output', default='spacenet_t dagger_headsets.xlsx')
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
                raise RuntimeError(f'Expected t dagger headsets on listing page {page}, found no new products.')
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
    sheet.title = 'Casques t dagger'
    sheet.append(COLUMNS)
    for row in rows:
        if row is not None:
            sheet.append([row.get(column) for column in COLUMNS])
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
