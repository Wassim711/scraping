import json
import re
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parent
rows = json.loads((ROOT / 'existing.json').read_text(encoding='utf-8'))
quotes = json.loads((ROOT / 'quoted_rows.json').read_text(encoding='utf-8'))
PDF_NAME = 'Sera Huijie Speaker Quotation-2026.10.18-canton fair.pdf'

def clean(text):
    return re.sub(r'\s+', ' ', str(text or '')).strip()

def normalize(text):
    # Punctuation differences are harmless; suffix letters/numbers are retained.
    return re.sub(r'[^A-Z0-9]', '', str(text or '').upper())

def field(text, name):
    match = re.search(r'(?:^|\n)\s*\*?\s*' + name + r'\s*:\s*([^\n]+)', text, re.I)
    return clean(match[1]) if match else ''

for quote in quotes:
    ids = re.findall(r'HJ\s*-\s*[A-Z0-9]+', quote['model_raw'], re.I)
    quote['base'] = ids[0]
    quote['aliases'] = ids[1:]
    quote['power'] = field(quote['characteristics'], r'(?:RMS\s+)?POWER')
    quote['battery'] = field(quote['characteristics'], r'BATTERY')
    quote['qualifier'] = ''
    if re.search(r'\bSE\b', quote['model_raw']):
        quote['qualifier'] = 'SE'
    elif re.search(r'\bPRO\b', quote['model_raw']):
        quote['qualifier'] = 'PRO AURACAST'
    elif re.search(r'\d+(?:\.\d+)?V\b', quote['model_raw']):
        quote['qualifier'] = re.search(r'\d+(?:\.\d+)?V\b', quote['model_raw'])[0]
    quote['quoted_model'] = quote['base'] + (' ' + quote['qualifier'] if quote['qualifier'] else '')
    if quote['aliases']:
        quote['quoted_model'] += ' (catalogue ' + ', '.join(quote['aliases']) + ')'

kept, removed = [], []
for row in rows:
    key = normalize(row.get('Reference Supplier') or row.get('Reference'))
    candidates = [q for q in quotes if key and key in {normalize(q['base']), *(normalize(a) for a in q['aliases'])}]
    if not candidates:
        removed.append(row)
        continue
    source_specs = dict(part.split(':', 1) for part in row['Caractéristiques'].split(' | ') if ':' in part)
    notes = []
    match_basis = 'Model reference; punctuation and spacing normalized'
    if len(candidates) > 1:
        standard = [q for q in candidates if not q['qualifier']]
        if len(standard) == 1:
            candidates = standard
            notes.append('Standard model selected; separate SE variant excluded')
        else:
            voltage = re.search(r'(\d+(?:\.\d+)?)\s*V', source_specs.get('battery', ''), re.I)
            if voltage:
                voltage_matches = [q for q in candidates if re.fullmatch(re.escape(voltage[1]) + 'V', q['qualifier'], re.I)]
                if len(voltage_matches) == 1:
                    candidates = voltage_matches
                    match_basis = 'Model plus ' + voltage[1] + 'V battery specification'
                    notes.append('Battery voltage distinguishes the two quoted versions')
    if len(candidates) != 1:
        raise RuntimeError('Unresolved price variants: ' + str(row['Reference']))
    q = candidates[0]
    if key != normalize(q['base']):
        match_basis = 'Catalogue alias explicitly printed in the PDF'
        notes.append('PDF maps ' + str(row['Reference']) + ' to ' + q['base'])
    if q['qualifier'] == 'PRO AURACAST':
        match_basis = 'Base model; PDF specifies PRO AURACAST version'
        notes.append('Price applies to the quoted PRO AURACAST version; original website reference has no variant suffix')
    old_power = source_specs.get('power')
    if old_power:
        source_power = re.search(r'\d+(?:\.\d+)?', old_power)
        quote_power = re.search(r'\d+(?:\.\d+)?', q['power'])
        if source_power and quote_power and source_power[0] != quote_power[0]:
            notes.append('Website power ' + old_power + '; quotation power ' + q['power'])
    if re.search(r'APP\s+READY\s+SOON', q['model_raw']):
        notes.append('Quotation annotation: APP READY SOON')
    result = {k:v for k,v in row.items() if k not in ('sheet', 'row')}
    result.update({
        'Price': q['price'], 'Price Max': None, 'Currency': 'USD',
        'Price Status': 'Quoted PRO AURACAST variant - FOB SZ/GZ' if q['qualifier'] == 'PRO AURACAST' else 'Quoted unit price - FOB SZ/GZ',
        'Quoted Model': q['quoted_model'], 'Quotation Page': q['page'],
        'Quotation Date': '2026-10-18', 'Quotation Validity': '7 days from quotation date',
        'Quoted Power': q['power'], 'Quoted Battery': q['battery'],
        'Match Basis': match_basis, 'Quotation Notes': '; '.join(notes),
        'Price Source': PDF_NAME,
    })
    kept.append(result)

assert len(kept) + len(removed) == len(rows)
assert len(kept) == 35
assert all(r['Currency'] == 'USD' and isinstance(r['Price'], (int, float)) and r['Price'] > 0 for r in kept)
assert next(r['Price'] for r in kept if r['Reference'] == 'HJ-111S') == 16
assert next(r['Price'] for r in kept if r['Reference'] == 'HJ-BM115') == 49
assert next(r['Price'] for r in kept if r['Reference'] == 'HJ-BM325') == 50
assert next(r['Price'] for r in kept if r['Reference'] == 'HJP-2829') == 58
(ROOT / 'cleaned.json').write_text(json.dumps(kept, ensure_ascii=False, indent=2), encoding='utf-8')
(ROOT / 'removed.json').write_text(json.dumps(removed, ensure_ascii=False, indent=2), encoding='utf-8')
(ROOT / 'quote_index.json').write_text(json.dumps(quotes, ensure_ascii=False, indent=2), encoding='utf-8')
print('Retained:', len(kept), 'Removed:', len(removed))
print('Categories:', dict(Counter(r['Category'] for r in kept)))
for row in kept:
    print(row['Reference'], row['Price'], row['Quoted Model'], row['Quotation Page'])
