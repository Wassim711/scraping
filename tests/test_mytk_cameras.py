import unittest
from unittest.mock import patch

from bs4 import BeautifulSoup

import mytk


class CameraScraperTests(unittest.TestCase):
    def test_gallery_keeps_every_full_size_image_once(self):
        soup = BeautifulSoup('''
          <div id="seo-gallery-data">
            <link itemprop="image" href="https://www.mytek.tn/media/catalog/product/a/one.jpg">
            <link itemprop="image" href="https://www.mytek.tn/media/catalog/product/a/two.jpg">
            <link itemprop="image" href="https://www.mytek.tn/media/catalog/product/a/three.jpg">
          </div>
          <div class="product media"><div id="gallery-container">
            <img src="https://mk-media.mytek.tn/media/catalog/product/cache/abc/a/one.jpg">
            <img src="https://www.mytek.tn/media/catalog/product/a/two.jpg">
          </div></div>
        ''', "html.parser")
        self.assertEqual(mytk.extract_images(soup), [
            "https://www.mytek.tn/media/catalog/product/a/one.jpg",
            "https://www.mytek.tn/media/catalog/product/a/two.jpg",
            "https://www.mytek.tn/media/catalog/product/a/three.jpg",
        ])

    def test_specs_merge_table_and_complete_overview(self):
        soup = BeautifulSoup('''
          <table id="product-attribute-specs-table">
            <tr><th>Marque</th><td>IMOU</td></tr>
            <tr><th>Résolution de Capteur</th><td>5 MP</td></tr>
            <tr><th>DISPONIBILITÉ</th><td>En stock</td></tr>
          </table>
          <div class="product attribute overview"><div class="value" itemprop="description">
            <p>IMOU Ranger 2 - Objectif: 3,6 mm - Connectivité : Wi-Fi 6
            - Audio bidirectionnel - Vision nocturne: 10 m</p>
            <p>Livraison Gratuite à partir de 300DT d'Achat</p>
          </div></div>
        ''', "html.parser")
        specs = mytk.extract_specs(soup)
        self.assertEqual(specs["Résolution de Capteur"], "5 MP")
        self.assertEqual(specs["Objectif"], "3,6 mm")
        self.assertEqual(specs["Connectivité"], "Wi-Fi 6")
        self.assertEqual(specs["Vision nocturne"], "10 m")
        self.assertEqual(specs["Fonctionnalités"], "Audio bidirectionnel")
        self.assertIn("Audio bidirectionnel", specs["Description produit"])
        self.assertNotIn("DISPONIBILITÉ", specs)
        self.assertNotIn("Livraison", specs["Description produit"])

    def test_listing_selects_only_jortan_and_imou(self):
        html = '''
          <div class="product-container"><a class="product-item-link" href="/j.html">Caméra JORTAN</a><div class="brand"><img alt="JORTAN"></div></div>
          <div class="product-container"><a class="product-item-link" href="/i.html">Caméra IMOU</a><div class="brand"><img alt="IMOU"></div></div>
          <div class="product-container"><a class="product-item-link" href="/x.html">Caméra Xiaomi</a><div class="brand"><img alt="Xiaomi"></div></div>
        '''
        with patch.object(mytk, "get_soup_rendered", return_value=BeautifulSoup(html, "html.parser")):
            cards, next_url = mytk.get_category_products(mytk.BASE_URL)
        self.assertEqual(len(cards), 2)
        self.assertIsNone(next_url)

    def test_product_retries_transient_verification(self):
        soup = BeautifulSoup('''
          <div class="product-info-main"><div class="product attribute sku">
            <div class="value" itemprop="sku">JT-8169PW</div></div></div>
          <div id="seo-gallery-data"><link itemprop="image"
            href="https://www.mytek.tn/media/catalog/product/a/one.jpg"></div>
          <table id="product-attribute-specs-table">
            <tr><th>Marque</th><td>JORTAN</td></tr></table>
        ''', "html.parser")
        with patch.object(mytk, "get_soup_rendered", side_effect=[
            RuntimeError("Mytek demande une vérification"), soup,
        ]) as fetch, patch.object(mytk.time, "sleep"):
            images, specs, sku = mytk.get_product_details("https://www.mytek.tn/example.html")
        self.assertEqual(fetch.call_count, 2)
        self.assertEqual(len(images), 1)
        self.assertEqual(specs["Marque"], "JORTAN")
        self.assertEqual(sku, "JT-8169PW")


if __name__ == "__main__":
    unittest.main()
