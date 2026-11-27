"""Export Xiaomi smartphones and their product photo URLs from Spacenet to Excel.

Install dependencies: pip install beautifulsoup4 openpyxl
Run: python spacenet_xiaomi_smartphones.py --workers 8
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

BASE_URL = "https://spacenet.tn/130-smartphone-tunisie?categories=xiaomi-smartphones"
HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0 Safari/537.36"}
COLUMNS = ["Reference", "Name fr", "IMAGE DE COUVERTURE URL", "Image URLs"]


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
    container = soup.select_one('#js-product-list') or soup
    for item in container.select('div.field-product-item, article.product-miniature'):
        link = item.select_one('h2.product_name a, .product-title a, h2 a, h3 a')
        if not link or not link.get('href'):
            continue
        name = link.get_text(' ', strip=True)
        brand = item.select_one('img.manufacturer-logo')
        brand_name = brand.get('alt', '').strip() if brand else ''
        ref = item.select_one('div.product-reference span, .product-reference span')
        price = item.select_one('span.price, .price')
        cover = item.select_one('img.product_image, .product-thumbnail img')
        products.append({
            'url': urljoin(url, link['href']), 'name': name,
            'reference': ref.get_text(' ', strip=True) if ref else '', 'brand': brand_name,
            'price': price_number(price.get_text(' ', strip=True)) if price else 0.0,
            'cover': urljoin(url, cover.get('data-src') or cover.get('src', '')) if cover else '',
        })
    return products


def image_urls(soup, product_url):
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

    for img in soup.select('img.js-qv-product-cover, #bigpic, .product-cover img, .product-images img, img.thumb.js-thumb'):
        add(img.get('data-image-large-src') or img.get('data-zoom-image') or img.get('data-large-image') or img.get('data-src') or img.get('src'))
    for link in soup.select('.product-images a[href], .product-cover a[href]'):
        if re.search(r'\.(?:jpe?g|png|webp)(?:\?|$)', link['href'], re.I):
            add(link['href'])
    def json_images(obj):
        if isinstance(obj, list):
            for child in obj:
                json_images(child)
        elif isinstance(obj, dict):
            if obj.get('@type') == 'Product' or (isinstance(obj.get('@type'), list) and 'Product' in obj['@type']):
                values = obj.get('image', [])
                for value in values if isinstance(values, list) else [values]:
                    add(value.get('url') if isinstance(value, dict) else value)
            if '@graph' in obj:
                json_images(obj['@graph'])
    for script in soup.select('script[type="application/ld+json"]'):
        try:
            json_images(json.loads(script.string or script.get_text()))
        except (ValueError, TypeError):
            pass
    return images


def make_row(product):
    soup = fetch(product['url'])
    images = image_urls(soup, product['url'])
    gallery_missing = not images
    if gallery_missing and product['cover']:
        images = [product['cover']]
    reference = product['reference']
    if not reference:
        ref = soup.select_one('.product-reference span, [itemprop="sku"]')
        reference = ref.get_text(' ', strip=True) if ref else ''
    brand = product['brand']
    if not brand:
        brand_image = soup.select_one('.product-manufacturer img.manufacturer-logo')
        brand = brand_image.get('alt', '').strip() if brand_image else ''
    return [reference, product['name'], images[0] if images else '', ' | '.join(images)], gallery_missing


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workers', type=int, default=8, help='Concurrent product requests (default: 8)')
    parser.add_argument('--output', default='spacenet_xiaomi_smartphones.xlsx')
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
                if page == 1:
                    raise RuntimeError('No Xiaomi smartphones found. The site may have changed or blocked the request.')
                break
            for product in new:
                if product['url'] not in seen:
                    products.append(product)
                    seen.add(product['url'])
            pagination = listing.select_one('#js-product-list nav.pagination')
            if pagination is not None and not pagination.select('a[href]'):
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
                rows[i], gallery_missing = future.result()
                print(f"[{sum(row is not None for row in rows)}/{len(products)}] {product['name']} ({len(rows[i][3].split(' | ')) if rows[i][3] else 0} photos)", flush=True)
                if gallery_missing:
                    failures.append((product['url'], 'Product gallery not found; listing image used if available'))
            except Exception as exc:
                failures.append((product['url'], str(exc)))
                rows[i] = [product['reference'], product['name'], product['cover'], product['cover']]
                print(f"Failed: {product['url']}: {exc}", file=sys.stderr)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Smartphones Xiaomi'
    sheet.append(COLUMNS)
    for row in rows:
        if row is not None:
            sheet.append(row)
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
