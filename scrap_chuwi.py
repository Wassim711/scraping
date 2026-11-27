"""Export the YOHO Chuwi catalogue, including each seller's separate listing.

Install: python -m pip install selenium beautifulsoup4 openpyxl
Run:     python scrap_chuwi.py
Sample:  python scrap_chuwi.py --limit 2 --output chuwi_sample.xlsx

Chrome must be installed; Selenium Manager locates/downloads its matching driver.
Use --headless for unattended runs. Prices are unchanged, in HKD. The historical
French column names match the other exporters; source text stays in English.
"""

import argparse
import html
import json
import re
import sys
import time
from pathlib import Path
from urllib.parse import parse_qs, urljoin, urlsplit

BASE_URL = "https://www.yohohongkong.com/en-us/brand/2445-%E9%A6%B3%E7%82%BA-Chuwi"
OUTPUT_FILE = "chuwi_products.xlsx"
COLUMNS = [
    "Reference", "Name fr", "Meta Title fr", "Meta Description fr",
    "URL SIMPLIFIÉE", "Price Tax Inc", "prix reduit", "Brand",
    "IMAGE DE COUVERTURE URL", "Image URLs", "Caractéristiques",
    "Reference Supplier", "Product Link", "Currency", "Availability",
    "Description", "Catégorie", "Seller", "Scrape Status",
    "Product Category", "GTIN", "Specification Notes",
]


def clean(value):
    return re.sub(r"\s+", " ", html.unescape(str(value or ""))).strip()


def image_url(value):
    value = urljoin(BASE_URL, value or "")
    if "/_next/image?" in value:
        value = parse_qs(urlsplit(value).query).get("url", [value])[0]
    if not value.startswith(("https://", "http://")) or "ImageFailToLoad" in value:
        return ""
    return value


def money(value):
    match = re.search(r"\d[\d,]*(?:\.\d+)?", str(value))
    return float(match[0].replace(",", "")) if match else None


def structured_nodes(value):
    if isinstance(value, list):
        for item in value:
            yield from structured_nodes(item)
    elif isinstance(value, dict):
        yield value
        yield from structured_nodes(value.get("@graph", []))


def read_schema(soup, kind):
    for script in soup.select('script[type="application/ld+json"]'):
        try:
            nodes = structured_nodes(json.loads(script.get_text()))
            for node in nodes:
                types = node.get("@type", [])
                if kind in ([types] if isinstance(types, str) else types):
                    return node
        except (ValueError, TypeError):
            continue
    return {}


def product_category(name, breadcrumb=""):
    """Prefer the sold item over gifts and occasionally incorrect breadcrumbs."""
    title = re.split(r"\b(?:free mouse|free gift|with free)\b", name, flags=re.I)[0].lower()
    if re.search(r"power adapt[oe]r|charger", title):
        return "Power Adapters"
    if re.search(r"\bmouse\b", title):
        return "Mice"
    if re.search(r"\bkeyboard\b", title):
        return "Keyboards"
    if "mk-cnbbag" in title or re.search(r"backpack|laptop bag", title):
        return "Laptop Bags"
    if re.search(r"hi\s*10|\btablet\b", title):
        return "Tablets"
    if re.search(r"all[ -]in[ -]one|\baio\b|unitech", title):
        return "All-in-One PCs"
    if re.search(r"mini\s*(?:pc|desktop)|larkbox|aubox|ubox", title):
        return "Mini PCs"
    if re.search(r"laptop|notebook|(?:mini|core|gemi|free|neo|uni|lap|game)book", title):
        return "Laptops"
    parts = [p.strip() for p in breadcrumb.split(">") if p.strip().lower() not in ("chuwi", "computer")]
    return re.sub(r"[\\/*?:\[\]]", "-", parts[-1] if parts else "Accessories")[:31]


def extract_text_specs(name, description, category, seed=None, source_lines=None):
    """Extract only stated facts. Title configuration wins over generic copy."""
    specs = dict(seed or {})
    text = clean(name + " . " + description).replace("®", "").replace("™", "")
    def find(label, pattern, transform=None, source=None):
        match = re.search(pattern, source if source is not None else text, re.I)
        if match:
            value = match.group(1) if match.lastindex else match[0]
            specs.setdefault(label, clean(transform(value) if transform else value))
    def flag(label, pattern):
        if re.search(pattern, text, re.I):
            specs.setdefault(label, "Yes")
    # Some descriptions have a complete '- Label: Value' specification list.
    # Retain each entry, including unusual fields outside our normalized rules.
    detailed_fields = {}
    for match in re.finditer(r"(?:^|\s)-\s+([^:]{1,45}):\s*(.*?)(?=\s+-\s+[^:]{1,45}:|$)", description):
        key, value = clean(match[1]).lower(), clean(match[2])
        if value:
            detailed_fields[key] = value
    find("model reference", r"\b((?:NB|CS|AI|MK)-[A-Z0-9]+)\b", source=name)
    find("model", r"\b((?:(?:Core|Gemi|Free|Mini|Neo|Uni|Lap|Game)\s*Book|Lark\s*Box|Au\s*Box|U\s*Box|Unitech|Hi\s*10)[^\"\[(]{0,28}?)(?=\s+(?:\d+(?:\.\d+)?\s*(?:\"|inch)|Intel|AMD|Ryzen|R[579][ -]|i[3579][ -]|N\d{3}|Core\s+[3579]|Ultra|\d+GB)|\s*\(|$)", source=name)
    find("color", r"\b(Black and White|Indigo Blue|Grey|Gray|Black|White|Silver|Blue)\b", source=name)
    flag("display unit", r"DISPLAY SALE")
    flag("clearance", r"clearance|清貨")
    flag("gift item", r"\(Gift(?: for Chuwi products)?\)|贈品")
    if category in ("Laptops", "Tablets", "Mini PCs", "All-in-One PCs", "Phones"):
        title_cpu = r"\b((?:Intel\s*)?(?:Core\s*)?i[3579][- ]\d{4,5}[A-Z]{0,3}|(?:AMD\s+)?Ryzen\s*(?:AI\s*)?[3579]\s*[- ]?\d{3,5}[A-Z]{0,3}|(?:Intel\s*)?(?:Core\s*)?Ultra\s*[3579]\s*(?:Processor\s*)?\d{3}[A-Z]|(?:Intel\s*)?N\d{3,4}|U300|(?:Intel\s*)?Core\s*3\s*(?:Processor\s*)?(?:304|100U)|R[579][- ]\d{4,5}[A-Z]{1,3}|U5\s*125U|100U)\b"
        find("processor", title_cpu, source=name.replace("®", "").replace("™", ""))
        find("processor", r"\b((?:AMD\s+)?Ryzen\s*(?:AI\s*)?[3579]\s*[- ]?\d{3,5}[A-Z]{0,3})\b")
        find("processor", r"\b((?:Intel\s*)?(?:Core\s*)?Ultra\s*[3579]\s*(?:Processor\s*)?\d{3}[A-Z])\b")
        find("processor", r"\b((?:Intel\s*)?(?:Core\s*)?i[3579]\s*[- ]\s*\d{4,5}[A-Z]{0,3})\b")
        find("processor", r"\b((?:Intel\s*)?(?:Alder Lake\s*|Twin Lake\s*)?N\d{3,4})\b")
        find("processor", r"\b((?:Intel\s*)?(?:Processor\s*)?U300)\b")
        find("processor", r"\b((?:Intel\s*)?Core\s*3\s*(?:Processor\s*)?304)\b")
        find("processor", r"\b((?:Intel\s*)?Core\s*3\s*Processor\s*100U)\b")
        find("processor", r"\b((?:AMD\s*)?R[579][- ]\d{4,5}[A-Z]{1,3})\b")
        find("processor", r"\b((?:Intel\s*(?:Core\s*)?(?:Processor\s*)?)?100U)\b")
        find("processor", r"\b(U5\s*125U)\b")
        find("processor cores", r"\b(\d+)\s*(?:Cores?|C(?=\d+T))\b")
        find("processor threads", r"\b(\d+)\s*Threads?\b")
        packed = re.search(r"\b(\d+)C(\d+)T\b", text, re.I)
        if packed:
            specs.setdefault("processor cores", packed[1]); specs.setdefault("processor threads", packed[2])
        find("processor frequency", r"(\d+(?:\.\d+)?\s*GHz(?:\s*[-~]\s*\d+(?:\.\d+)?\s*GHz)?)")
        find("process technology", r"\b(\d+\s*nm)\b")
        # Paired capacities avoid mistaking a generic 'up to 32GB/1TB' paragraph
        # for the actual 16GB/512GB variant named in the title.
        pair = re.search(r"\b(\d+)\s*(?:GB\s*)?(?:LPDDR\dX?|DDR\d|D5|RAM)?\s*[+/]\s*(\d+)\s*(GB|TB|G)\b", name, re.I)
        if pair:
            specs["ram"] = pair[1] + " GB"
            specs["storage capacity"] = pair[2] + " " + ("GB" if pair[3].upper() == "G" else pair[3].upper())
        find("ram", r"\b(\d+\s*GB)\s*(?:(?:LPDDR\dX?|DDR\d)\s*)?(?:RAM|Memory)\b")
        find("ram", r"\b(\d+\s*GB)\s*(?:LPDDR\dX?|DDR\d)\b")
        find("ram", r"\b((?:4|8|12|16|24|32|64|96|128)\s*GB)\b", source=name)
        find("memory type", r"\b(LPDDR[345]X?|DDR[345])\b")
        find("memory type", r"\b(D5)\s*\d+GB", lambda _: "DDR5")
        find("storage capacity", r"\b(\d+\s*(?:GB|TB))\s*(?:M\.2\s*)?(?:SSD|eMMC|HDD)\b")
        find("storage type", r"\b(SSD|eMMC|HDD)\b")
        flag("M.2 storage", r"\bm\.?2\b")
        flag("NVMe", r"\bNVMe\b")
        find("graphics", r"\b((?:NVIDIA\s*)?(?:GeForce\s*)?RTX\s*\d{4}\s*(?:Ti)?)\b")
        find("graphics", r"\b((?:AMD\s*)?Radeon\s*\d{3}M)\b")
        find("graphics", r"\b((?:Intel\s*)?Arc\s*\d{3}V(?:\s*GPU)?)\b")
        find("graphics", r"\b((?:Intel\s*)?Iris\s*XE(?:\s*Graphics)?)\b")
        find("graphics", r"\b((?:Intel\s*)?UHD(?:\s*Graphics)?)\b")
        find("graphics", r"\b((?:AMD\s*)?Radeon(?:\s*Graphics)?)\b")
        find("operating system", r"\b((?:Windows?|Win)\s*11\s*(?:Pro|Home|P\b)?)", lambda v: re.sub(r"^(?:Windows?|Win)\s*11\s*", "Windows 11 ", v, flags=re.I).strip())
        if specs.get("operating system") == "Windows 11 P":
            specs["operating system"] = "Windows 11 Pro"
        if specs.get("operating system") == "Windows 11":
            os_detail = re.search(r"(?:Windows?|Win)\s*11\s*(Pro|Home)\b", description, re.I)
            if os_detail:
                specs["operating system"] = "Windows 11 " + os_detail[1].title()
        find("operating system", r"\b(W11P)\b", lambda _: "Windows 11 Pro")
        find("Wi-Fi", r"\b(Wi[ -]?Fi[ -]?\s*[4567]E?)\b")
        find("Wi-Fi standard", r"(802\.11[a-z0-9]+)")
        find("Bluetooth", r"\b(?:Bluetooth\s*v?|BT\s*)(\d+(?:\.\d+)?)\b")
        find("Ethernet", r"\b(2\.5G\s*LAN|Gigabit\s*(?:Ethernet|LAN))\b")
        find("Ethernet", r"\b(RJ45\s*Gigabit\s*\*?\s*\d*)\b")
        find("dimensions", r"(\d+(?:\.\d+)?\s*[x*×]\s*\d+(?:\.\d+)?\s*[x*×]\s*\d+(?:\.\d+)?\s*mm)\b")
        find("weight", r"\b(\d+(?:\.\d+)?\s*kg)\b")
        find("weight", r"\bWeight\s*[:,]?\s*(\d{2,4}\s*g)\b")
        find("weight", r"\b(\d{3,4}\s*g)\s*(?:Light|weight)")
        find("warranty", r"\bWarranty\s*[:,]?\s*(\d+\s*Years?)\b")
        find("camera", r"\bCamera\s*:\s*(\d+(?:\.\d+)?\s*MP(?:\s*Pop-up)?)")
        find("front camera", r"\b(\d+(?:\.\d+)?\s*MP)\s*\(front\)")
        find("rear camera", r"\b(\d+(?:\.\d+)?\s*MP)\s*\(rear\)")
        flag("USB-C", r"USB[ -]?(?:Type[ -]?)?C\b")
        flag("HDMI", r"\bHDMI\b")
        flag("DisplayPort", r"\bDisplayPort\b|\bDP\b")
        find("USB 2.0 ports", r"\b(\d+)\s*x\s*USB\s*2\.0")
        find("USB 3.2 Gen2 ports", r"\b(\d+)\s*x\s*USB\s*3\.2\s*Gen\s*2")
        flag("USB Power Delivery", r"PD Power Delivery|USB[ -]C\s+PD")
        if category in ("Laptops", "Tablets", "All-in-One PCs", "Phones"):
            find("screen size", r"(?<![\d.])(\d{1,2}(?:\.\d+)?)\s*(?:[\"\u201d\u2033]|-?\s*inch|吋)", lambda v:v + " inch")
            exact_size = re.search(r"\b(\d{1,2}\.\d+)\s*(?:\"|inch)", description, re.I)
            if exact_size and not re.search(r"\d+\.\d+\s*(?:\"|inch)", name, re.I):
                specs["screen size"] = exact_size[1] + " inch"
            find("screen resolution", r"\b(\d{4}\s*[x*×]\s*\d{3,4})\b")
            find("display class", r"\b(WUXGA|WQHD|QHD|FHD|3K|4K)\b", source=name)
            find("panel type", r"\b(IPS|OLED|AMOLED|TN)\b")
            find("aspect ratio", r"\b(16:10|16:9|3:2)\b")
            find("refresh rate", r"\b(\d{2,3}\s*Hz)\b")
            find("brightness", r"\b(\d+(?:\.\d+)?\s*nits)\b")
            find("color gamut", r"\b(\d+\s*%\s*sRGB)\b")
            flag("touchscreen", r"touch\s*screen|熒幕觸控|觸控螢幕")
            flag("convertible", r"\b360\s*°|\bYoga\b|2\s*(?:in|-)\s*1|2in1")
            flag("backlit keyboard", r"backlit keyboard")
            find("stylus pressure levels", r"\b(\d{3,5})\s*Pressure Level")
            find("stylus pressure levels", r"\b(\d{3,5})\s*Level Stylus")
            find("battery energy", r"\b(\d+(?:\.\d+)?\s*Wh)\b")
            find("battery capacity", r"\b(\d{3,5}\s*mAh)\b")
            find("battery voltage", r"\b(\d+(?:\.\d+)?\s*V)\s*/\s*\d+\s*mAh")
            find("weight", r"\b(\d+(?:\.\d+)?\s*kg)\b")
            find("weight", r"\b(\d{3,4}\s*g)\s*(?:Light|weight)")
            find("thickness", r"\b(\d+(?:\.\d+)?\s*mm)\s*(?:Thin|thick)")
            find("minimum thickness", r"thinnest part at\s*(\d+(?:\.\d+)?\s*mm)")
            find("weight", r"\b(\d{3,4}\s*g)\s*of weight")
            find("body material", r"\b(Metal Unibody|Metal Case)\b")
            find("body material", r"\bMaterial\s*[:,]?\s*(Metal|Aluminium|Aluminum|Plastic)\b")
            find("battery runtime", r"\b(?:Up to\s*)?(\d+(?:\.\d+)?\s*hours?)\s*(?:of usage|of continuous use|of battery life)")
            find("battery standby time", r"\b(\d+(?:\.\d+)?\s*hours?)\s*of standby")
            find("keyboard", r"\b(Detachable magnetic keyboard)\b")
            find("processor cache", r"\b(\d+\s*MB\s*(?:Intel\s*)?(?:Smart\s*)?Cache)\b")
            find("graphics memory", r"\b(\d+\s*GB)\s*of dedicated memory")
            find("graphics maximum TDP", r"\b(\d+\s*W)\s*max TDP")
            find("memory speed", r"\bDDR\d\s+(\d+\s*MHz)\b")
            find("camera", r"\b(\d+\s*MP\s*(?:IR\s*)?(?:dual-sensor\s*)?camera)\b")
            flag("camera privacy shutter", r"privacy shutter")
            flag("numeric keypad", r"numeric keypad")
            flag("per-key RGB lighting", r"per-key RGB")
            find("USB-C PD charging power", r"\b(\d+\s*W)\s*Type-C PD charging")
            find("Power Delivery version", r"\bPD\s*(\d+\.\d+)\s*fast charging")
            flag("stylus sold separately", r"stylus pen should be ordered separately")
        find("warranty", r"\b(\d+\s*Years?)\s*Warranty\b")
    elif category in ("Mice", "Keyboards"):
        flag("wireless", r"\bwireless\b|無線")
        find("Bluetooth", r"\b(?:Bluetooth\s*v?|BT\s*)(\d+(?:\.\d+)?)\b")
        find("connection", r"\b(USB|Bluetooth|2\.4\s*GHz)\b")
        find("resolution", r"\b(\d{3,5}\s*DPI)\b")
        find("buttons", r"\b(\d+)\s*buttons?\b")
        find("model", r"\b(WS\d+)\b", source=name)
    elif category == "Power Adapters":
        find("compatible with", r"\bfor\s+([A-Za-z0-9 -]+)", source=name)
        find("power", r"\b(\d+(?:\.\d+)?\s*W)\b")
        find("output voltage", r"(?:output|輸出)\s*[:：]?\s*(\d+(?:\.\d+)?\s*V)")
    for key, value in detailed_fields.items():
        specs.setdefault("source " + key, value)
    # Preserve complete technical blocks, including slots, port counts, maximum
    # supported capacities, accessories, cooling, and device-specific fields.
    # These source details stay separate from the title's sold configuration.
    if source_lines and not detailed_fields:
        labels = ["Operating System", "Wireless Connectivity", "External Display Support", "External Display",
                  "Display Support", "Display (Size, Resolution)", "Display type", "Battery & Charging",
                  "Overall TOPS", "NPU TOPS", "GPU Peak TOPS (Int8)", "NPU Peak TOPS (Int8)",
                  "I/O Ports", "I/O Port", "Video Output", "Audio Output", "Cooling System", "Power Adapter",
                  "What's in the Box", "Screen Ratio", "Form factor", "Dimensions (L x W x H)",
                  "Model", "Processor", "CPU", "GPU", "Graphics", "Memory", "RAM", "Storage", "LAN",
                  "Ethernet", "Wireless", "Connectivity", "Audio", "Power", "Material", "Color",
                  "Dimensions", "Size", "Weight", "Battery", "Camera", "Webcam", "Keyboard", "Stand",
                  "Input Device", "Display", "Brightness", "NPU", "Ports", "Warranty"]
        labels += ["Display Size", "Type", "Resolution", "Aspect Ratio", "VESA Mount", "Accessories",
                   "Size (W x D x H)", "Colour", "Network", "Screen", "Refresh Rate", "Color Gamut",
                   "Speakers", "Input/output ports", "Charger", "Graphics processor", "Screen type",
                   "Dimensions (LxWxH)", "Bluetooth", "USB", "Camera", "Weight (Net)", "Port"]
        label_set = {label.casefold() for label in labels}
        current, pieces = None, []
        def save_field():
            if current and pieces:
                specs.setdefault("source " + current, clean(" ".join(pieces)))
        for line in source_lines:
            line = clean(line)
            key = line.strip(" :：-").casefold()
            inline = re.match(r"^([^:：]{1,45})[:：]\s*(.*)$", line)
            if inline and inline[1].strip().casefold() in label_set:
                save_field()
                current = inline[1].strip().casefold()
                pieces = [inline[2]] if inline[2] else []
                continue
            if key in label_set:
                save_field()
                current, pieces = key, []
            elif current and line not in ("Show More", "Show Less"):
                pieces.append(line)
        save_field()
    cpu_details = specs.get("source cpu") or specs.get("source processor", "")
    for label, pattern in (("processor cores", r"\b(\d+)[ -]*cores?\b"),
                           ("processor threads", r"\b(\d+)[ -]*threads?\b")):
        match = re.search(pattern, cpu_details, re.I)
        if match:
            specs[label] = match[1]
    source_os = specs.get("source operating system") or specs.get("source os")
    if source_os and not re.search(r"(?:Win(?:dows?)?\s*11)\s*(?:Pro|Home|P\b)|\bW11P\b", name, re.I):
        specs["operating system"] = source_os
    title_gpu = re.search(r"RTX|Radeon|UHD|Iris|Arc", name, re.I)
    if not title_gpu:
        for key in ("source gpu", "source graphics", "source graphics processor"):
            if key in specs:
                specs["graphics"] = specs[key]
                break
    if specs.get("source model"):
        specs["model"] = specs["source model"]
    elif specs.get("model"):
        specs["model"] = re.split(r"\s+(?:Mini PC|Notebook|Laptop|All-in-One PC|Desktop)\b", specs["model"], flags=re.I)[0]
    return {clean(k).replace("|", "/"): clean(v).replace("|", "/") for k,v in specs.items() if clean(v)}


def source_gtin(data):
    """YOHO sometimes pads an internal SKU into gtin13; do not export it as GTIN."""
    value = clean(data.get("gtin13") or data.get("gtin"))
    if not value:
        return "", "GTIN not supplied by source"
    numeric = value.isdigit() and len(value) in (8,12,13,14)
    synthetic = value.lstrip("0") == str(data.get("sku", "")).lstrip("0")
    checksum = numeric and (sum(int(n)*(3 if i%2==0 else 1) for i,n in enumerate(reversed(value[:-1]))) + int(value[-1])) % 10 == 0
    if not checksum or synthetic:
        return "", "Source gtin is an internal identifier, not a verified product GTIN: " + value
    return value, ""


def full_description(soup, introduction):
    sections = [introduction] if introduction else []
    heading = next((h for h in soup.select("h5") if clean(h.get_text()) == "Product Description"), None)
    if heading:
        section = heading.parent
        for unwanted in section.select("script,style"):
            unwanted.decompose()
        content = section.get_text("\n", strip=True)
        content = re.sub(r"^Product Description\s*", "", content)
        if clean(content) and clean(content) not in sections:
            sections.append(clean(content))
    return clean(" . ".join(sections))


def description_lines(soup):
    heading = next((h for h in soup.select("h5") if clean(h.get_text()) == "Product Description"), None)
    if not heading:
        return []
    return [clean(line) for line in heading.parent.get_text("\n", strip=True).splitlines() if clean(line)]


def listing_products(soup):
    """Use semantic markup; YOHO's generated jss class names change per page."""
    products = {}
    for anchor in soup.select('a[href*="/en-us/product/"]'):
        match = re.search(r"/product/(\d+)-", anchor.get("href", ""))
        image = anchor.find("img", alt=True)
        if not match or not image or not clean(image.get("alt")):
            continue
        name = clean(image["alt"])
        price_heading = next((h for h in anchor.select("h5") if "HK$" in h.get_text()), None)
        prices = re.findall(r"\d[\d,]*(?:\.\d+)?", price_heading.parent.get_text(" ", strip=True)) if price_heading else []
        products[match[1]] = {
            "id": match[1], "name": name,
            "url": urljoin(BASE_URL, anchor["href"]).split("?")[0],
            "price": money(prices[0]) if prices else None,
            "original": money(prices[1]) if len(prices) > 1 else None,
            "image": image_url(image.get("src")),
        }
    return products


def product_row(soup, listing):
    data = read_schema(soup, "Product")
    if str(data.get("sku", "")) != listing["id"]:
        raise RuntimeError("Product structured data missing or SKU does not match URL")
    offers = data.get("offers", [])
    if isinstance(offers, dict):
        offers = [offers]
    offer = offers[0] if offers else {}
    current = money(offer.get("price"))
    if current is None:
        current = listing["price"]
    original = listing["original"]
    name = clean(data.get("name")) or listing["name"]
    description = full_description(soup, clean(data.get("description")))
    raw_images = data.get("image", [])
    if isinstance(raw_images, (str, dict)):
        raw_images = [raw_images]
    images = list(dict.fromkeys(filter(None, (
        image_url(item.get("url", "") if isinstance(item, dict) else item)
        for item in raw_images
    ))))
    if not images and listing["image"]:
        images = [listing["image"]]
    specs = {}
    for row in soup.select("table tr"):
        cells = row.find_all(["th", "td"], recursive=False)
        if len(cells) == 2:
            specs[clean(cells[0].get_text(" "))] = clean(cells[1].get_text(" "))
    for prop in data.get("additionalProperty", []):
        if isinstance(prop, dict) and prop.get("name"):
            specs[clean(prop["name"])] = clean(prop.get("value"))
    breadcrumb = read_schema(soup, "BreadcrumbList")
    category = " > ".join(clean(part.get("item", {}).get("name"))
                          for part in breadcrumb.get("itemListElement", [])
                          if isinstance(part.get("item"), dict))
    meta = soup.select_one('meta[name="description"]')
    # Seller in schema can be YOHO even for marketplace listings; prefer visible seller.
    seller_link = soup.select_one('a[href*="/en-us/store/"]')
    schema_seller = offer.get("seller") or {}
    seller = clean(seller_link.get_text(" ")) if seller_link else clean(
        schema_seller.get("name") if isinstance(schema_seller, dict) else schema_seller)
    category_name = product_category(name, category)
    gtin, specification_notes = source_gtin(data)
    specs = extract_text_specs(name, description, category_name, {
        "brand": "Chuwi", "sku": listing["id"],
        "gtin": gtin,
        "product type": category_name, **specs,
    }, source_lines=description_lines(soup))
    title_os = re.search(r"(?:Win(?:dows?)?\s*11)\s*(Pro|Home)", name, re.I)
    source_os = specs.get("source operating system") or specs.get("source os")
    if title_os and source_os and title_os[1].lower() not in source_os.lower():
        specification_notes += "; Operating system differs between title and description; title configuration retained"
    return {
        "Reference": listing["id"], "Name fr": name, "Meta Title fr": name,
        "Meta Description fr": clean(meta.get("content")) if meta else description,
        "URL SIMPLIFIÉE": urlsplit(listing["url"]).path.rsplit("/", 1)[-1],
        "Price Tax Inc": original if original and current is not None and original > current else current,
        "prix reduit": current if original and current is not None and original > current else None,
        "Brand": "Chuwi", "IMAGE DE COUVERTURE URL": images[0] if images else "",
        "Image URLs": " | ".join(images),
        "Caractéristiques": " | ".join(f"{key}:{value}" for key, value in specs.items()),
        "Reference Supplier": clean(data.get("mpn")) or specs.get("model reference", ""), "Product Link": listing["url"],
        "Currency": offer.get("priceCurrency", "HKD"),
        "Availability": str(offer.get("availability", "")).rsplit("/", 1)[-1],
        "Description": description, "Catégorie": category, "Seller": seller,
        "Scrape Status": "OK",
        "Product Category": category_name,
        "GTIN": gtin, "Specification Notes": specification_notes,
    }


def collect_listing(driver, timeout, max_scrolls):
    from bs4 import BeautifulSoup
    from selenium.webdriver.support.ui import WebDriverWait
    driver.get(BASE_URL)
    WebDriverWait(driver, timeout).until(
        lambda d: listing_products(BeautifulSoup(d.page_source, "html.parser")))
    products, stable = {}, 0
    for _ in range(max_scrolls):
        soup = BeautifulSoup(driver.page_source, "html.parser")
        batch = listing_products(soup)
        previous = len(products)
        products.update(batch)
        stable = stable + 1 if len(products) == previous else 0
        text = soup.get_text(" ", strip=True)
        count = re.search(r"(\d+)\s+item\(s\)", text)
        expected = int(count[1]) if count else None
        if expected and len(products) >= expected:
            return list(products.values())
        at_bottom = driver.execute_script(
            "return window.scrollY + window.innerHeight >= document.body.scrollHeight - 10")
        if stable >= 4 and at_bottom and "You have read all Chuwi item(s)" in text:
            if expected and len(products) < expected:
                raise RuntimeError(f"Catalogue incomplete: {len(products)}/{expected} products")
            return list(products.values())
        # Cards are populated as they enter the viewport. Jumping to the bottom
        # skips the intermediate cards and leaves only their empty links.
        driver.execute_script("window.scrollBy(0, window.innerHeight * 0.8)")
        time.sleep(1.5)
    raise RuntimeError("Catalogue did not finish loading; increase --max-scrolls")


def export_rows(rows, destination):
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    book = Workbook()
    book.remove(book.active)
    groups = {}
    for row in rows:
        groups.setdefault(row.get("Product Category") or product_category(row["Name fr"], row.get("Catégorie", "")), []).append(row)
    for category, products in groups.items():
        sheet = book.create_sheet(category)
        sheet.append(COLUMNS)
        _append_export_rows(sheet, products, ILLEGAL_CHARACTERS_RE)
    destination = Path(destination).resolve()
    temporary = destination.with_name(destination.stem + ".tmp.xlsx")
    book.save(temporary)
    temporary.replace(destination)
    return destination


def _append_export_rows(sheet, rows, illegal):
    from openpyxl.styles import Alignment, Font, PatternFill
    for row in rows:
        sheet.append([illegal.sub("", value)[:32767]
                      if isinstance(value, str) else value for value in (row.get(c) for c in COLUMNS)])
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
        lines = max(2, len(row.get("Caractéristiques", "")) // 145 + 1,
                    len(row.get("Description", "")) // 180 + 1)
        sheet.row_dimensions[sheet.max_row].height = min(400, max(42, lines * 13))
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="243B53")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    sheet.row_dimensions[1].height = 32
    for column in sheet.columns:
        sheet.column_dimensions[column[0].column_letter].width = 22
    for key, width in (("Name fr", 68), ("Caractéristiques", 130), ("Description", 160), ("Image URLs", 80), ("Specification Notes", 65)):
        index = COLUMNS.index(key) + 1
        for row in sheet.iter_rows(min_row=2):
            row[index-1].alignment = Alignment(wrap_text=True, vertical="top")
        sheet.column_dimensions[sheet.cell(1,index).column_letter].width = width
    for column in ("F", "G"):
        for cell in sheet[column][1:]:
            cell.number_format = "0.00"


def main():
    # Windows terminals may use a legacy code page; product titles can be Chinese.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(errors="replace")
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--output", default=OUTPUT_FILE)
    parser.add_argument("--limit", type=int, help="Only fetch this many products (sample run)")
    parser.add_argument("--headless", action="store_true")
    parser.add_argument("--timeout", type=int, default=45)
    parser.add_argument("--delay", type=float, default=1.5)
    parser.add_argument("--max-scrolls", type=int, default=100)
    args = parser.parse_args()
    if args.timeout <= 0 or args.delay < 0 or args.max_scrolls <= 0 or (args.limit is not None and args.limit <= 0):
        parser.error("Timeout, limit and max-scrolls must be positive; delay must be nonnegative")
    try:
        from bs4 import BeautifulSoup
        from selenium import webdriver
        from selenium.webdriver.support.ui import WebDriverWait
        import openpyxl  # Validate dependency before starting the browser.
    except ImportError as exc:
        raise RuntimeError("Install dependencies: python -m pip install selenium beautifulsoup4 openpyxl") from exc
    options = webdriver.ChromeOptions()
    if args.headless:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1440,1000")
    options.add_argument("--lang=en-US")
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(args.timeout)
    rows, failures = [], []
    try:
        listings = collect_listing(driver, args.timeout, args.max_scrolls)
        print(f"Found {len(listings)} Chuwi listings.", flush=True)
        if args.limit:
            listings = listings[:args.limit]
        for index, listing in enumerate(listings, 1):
            print(f"[{index}/{len(listings)}] {listing['name']}", flush=True)
            error = None
            for attempt in range(2):
                try:
                    time.sleep(args.delay)
                    driver.get(listing["url"])
                    def loaded(d):
                        soup = BeautifulSoup(d.page_source, "html.parser")
                        data = read_schema(soup, "Product")
                        return soup if str(data.get("sku", "")) == listing["id"] else False
                    WebDriverWait(driver, args.timeout).until(loaded)
                    headings = driver.find_elements("xpath", "//h5[normalize-space()='Product Description']")
                    if headings:
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'})", headings[0])
                        time.sleep(1.5)
                    soup = BeautifulSoup(driver.page_source, "html.parser")
                    rows.append(product_row(soup, listing))
                    error = None
                    break
                except Exception as exc:
                    error = f"{type(exc).__name__}: {exc}"
                    print(f"  Attempt {attempt + 1} failed: {error}", file=sys.stderr)
            if error:
                failures.append({"url": listing["url"], "error": error})
    finally:
        driver.quit()
    if failures:
        # Never silently replace a complete export with an incomplete result.
        report = Path(args.output).with_suffix(".errors.json")
        report.write_text(json.dumps(failures, indent=2, ensure_ascii=False), encoding="utf-8")
        if rows:
            partial = Path(args.output).with_name(Path(args.output).stem + ".partial.xlsx")
            export_rows(rows, partial)
            print(f"Saved {len(rows)} successful products to {partial}")
        raise RuntimeError(f"{len(failures)} products failed. See {report}; full export was not replaced")
    if not rows:
        raise RuntimeError("No products found; existing export was not replaced")
    print(f"Exported {len(rows)} products -> {export_rows(rows, args.output)}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
