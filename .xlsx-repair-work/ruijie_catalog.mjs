import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const sourcePath = 'C:/Users/oxtek/Downloads/Switch_Ruijie_corrected.xlsx';
const templatePath = 'outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/smartphone_xiaomi_price_free.xlsx';
const outputPath = 'outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/Switch_Ruijie_catalog_price_free.xlsx';
const [source, catalog] = await Promise.all([
  SpreadsheetFile.importXlsx(await FileBlob.load(sourcePath)),
  SpreadsheetFile.importXlsx(await FileBlob.load(templatePath)),
]);
const sourceSheet = source.worksheets.getItem('Switchs Ruijie');
const outputSheet = catalog.worksheets.getItem('Feuille 1');
const sourceRows = sourceSheet.getRange('A2:M33').values;
if (sourceRows.length !== 32) throw new Error(`Expected 32 Ruijie rows, got ${sourceRows.length}`);

const value = x => x === null || x === undefined ? '' : String(x).trim();
const escapeHtml = x => value(x).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
const cleanPorts = x => value(x).replace(/\s+ports?$/i, '');
const h2 = text => `<h2 style="text-align: center; color: #e03e2d;">${escapeHtml(text)}</h2>`;
const h3 = text => `<h3 style="color: #236fa1;">${escapeHtml(text)}</h3>`;
const parseSpecs = text => {
  const map = new Map();
  for (const part of value(text).split(/\s*\|\s*/)) {
    const colon = part.indexOf(':');
    if (colon > 0) map.set(part.slice(0, colon).trim().toLocaleLowerCase('fr'), part.slice(colon + 1).trim());
  }
  return map;
};
const getSpec = (specs, key) => specs.get(key.toLocaleLowerCase('fr')) || '';

const mapped = sourceRows.map((r, i) => {
  const [ref, name, , , slug, priceInc, priceReduced, brand, cover, imageText, specText, supplier] = r;
  if (!ref || !name || !specText) throw new Error(`Missing product data on source row ${i + 2}`);
  const specs = parseSpecs(specText);
  const ports = cleanPorts(getSpec(specs, 'Nombre de Ports'));
  const interfaces = getSpec(specs, 'Interfaces');
  const speed = getSpec(specs, 'Débit de transfert des données');
  const poe = getSpec(specs, 'Compatibilité POE');
  const budget = getSpec(specs, 'Budget PoE');
  const managed = getSpec(specs, 'Administrable');
  const color = getSpec(specs, 'Couleur');
  const dimensions = getSpec(specs, 'Dimensions');
  const warranty = getSpec(specs, 'Garantie');
  const model = value(ref);
  const product = `Switch Ruijie ${model}`;
  const portPhrase = ports ? `${ports} ports` : 'des ports réseau';
  const speedPhrase = speed ? `, avec un débit indiqué de ${speed}` : '';
  const poePhrase = poe === 'Oui' ? ' Il prend en charge le PoE.' : poe === 'Non' ? ' Ce modèle est sans PoE.' : '';
  const intro = `Le <strong>${escapeHtml(product)}</strong> dispose de <strong>${escapeHtml(portPhrase)}</strong>${escapeHtml(speedPhrase)}.${escapeHtml(poePhrase)}`;

  const shortLines = [
    `<strong style="color: #e03e2d;">${escapeHtml(name)}</strong> : ${escapeHtml(portPhrase)}${speed ? `, ${escapeHtml(speed)}` : ''}.`,
    interfaces ? `<strong style="color: #236fa1;">Connectique :</strong> ${escapeHtml(interfaces)}.` : '',
    poe === 'Oui' ? `<strong style="color: #236fa1;">PoE :</strong> compatible${budget ? `, budget de ${escapeHtml(budget)}` : ''}.` : poe === 'Non' ? `<strong style="color: #236fa1;">PoE :</strong> non compatible.` : '',
  ].filter(Boolean);
  const shortDescription = `<p>${shortLines.join('<br>')}</p>`;

  const specificationRows = [
    ['Marque', brand], ['Référence', ref], ['Nombre de ports', getSpec(specs, 'Nombre de Ports')],
    ['Interfaces', interfaces], ['Débit de transfert des données', speed],
    ['Compatibilité PoE', poe], ['Budget PoE', budget], ['Administrable', managed],
    ['Couleur', color], ['Dimensions', dimensions], ['Garantie', warranty],
  ].filter(([, v]) => value(v));
  const table = `<table style="border-collapse: collapse; width: 100%;"><thead><tr style="background-color: #236fa1; color: #ffffff;"><th style="padding: 8px; text-align: left;">Caractéristique</th><th style="padding: 8px; text-align: left;">Détail</th></tr></thead><tbody>${specificationRows.map(([key, val]) => `<tr><td style="padding: 8px; border: 1px solid #dddddd;"><strong>${escapeHtml(key)}</strong></td><td style="padding: 8px; border: 1px solid #dddddd;">${escapeHtml(val)}</td></tr>`).join('')}</tbody></table>`;
  const points = [
    ports ? `${ports} ports pour les connexions réseau` : '',
    interfaces ? `Interfaces : ${interfaces}` : '',
    speed ? `Débit de transfert indiqué : ${speed}` : '',
    poe === 'Oui' ? `PoE compatible${budget ? `, budget PoE de ${budget}` : ''}` : poe === 'Non' ? 'Sans PoE' : '',
  ].filter(Boolean);
  const faq = [
    h3(`Combien de ports possède le ${product} ?`),
    `<p>Le modèle ${escapeHtml(model)} compte ${escapeHtml(portPhrase)}${interfaces ? `, avec ${escapeHtml(interfaces)}` : ''}.</p>`,
    h3(`Le ${product} prend-il en charge le PoE ?`),
    `<p>${poe === 'Oui' ? `Oui, le modèle ${escapeHtml(model)} est compatible PoE${budget ? ` avec un budget de ${escapeHtml(budget)}` : ''}.` : poe === 'Non' ? `Non, le modèle ${escapeHtml(model)} est indiqué sans PoE.` : `La compatibilité PoE n'est pas précisée pour ce modèle.`}</p>`,
  ].join('\n');
  const longDescription = [
    h2(`${product} : connectivité réseau`),
    `<p>${intro}</p>`,
    h3('Ports et connexions'),
    `<p>${interfaces ? `La configuration comprend ${escapeHtml(interfaces)}.` : `Ce switch présente ${escapeHtml(portPhrase)}.`}${speed ? ` Le débit de transfert indiqué est de ${escapeHtml(speed)}.` : ''}</p>`,
    `<ul>${points.map(point => `<li>${escapeHtml(point)}</li>`).join('')}</ul>`,
    h2('Caractéristiques techniques'),
    table,
    h2(`Questions fréquentes sur le ${product}`),
    faq,
  ].join('\n');

  const imageUrls = value(imageText).split(/\s*\|\s*/).filter(Boolean);
  if (!imageUrls.length) throw new Error(`No images for ${model}`);
  const legends = imageUrls.map((_, j) => j === 0 ? `${product} vue principale` : `${product} vue du produit ${j + 1}`).join(' | ');
  const keywords = [`switch Ruijie ${model}`, ports ? `switch ${ports} ports` : '', speed ? `switch ${speed}` : '', poe === 'Oui' ? 'switch PoE' : ''].filter(Boolean).join(', ');
  const metaTitle = `${product}${ports ? ` ${ports} ports` : ''}${poe === 'Oui' ? ' PoE' : ''} | Réseau Tunisie`;
  const metaDescription = `${product} : ${portPhrase}${speed ? `, ${speed}` : ''}${poe === 'Oui' ? ', compatible PoE' : poe === 'Non' ? ', sans PoE' : ''}${interfaces ? `. Interfaces : ${interfaces}` : ''}.`;
  for (const text of [keywords, shortDescription, longDescription, metaTitle, metaDescription, legends]) {
    if (/\b(?:prix|tarif)\b|\b\d[\d ,.]*\s*(?:DT|TND)\b/i.test(text)) throw new Error(`Price mention in ${model}`);
  }
  if (/<img\b/i.test(longDescription)) throw new Error(`Image tag in ${model}`);
  if (legends.split(' | ').length !== imageUrls.length) throw new Error(`Legend count mismatch for ${model}`);

  return [
    keywords, ref, name, '', shortDescription, longDescription, metaTitle, metaDescription,
    slug, priceReduced, 1.19, 'TVA 19%', priceInc, priceReduced, 0, 1,
    brand, supplier || ref, 'Switch', 'Accueil | Réseaux et sécurité | Réseaux | Switch',
    cover, imageText, legends, 'both', specText, 1, 1, 0, 'new', 1, 'Sur commande 24H',
  ];
});
outputSheet.getRange('A2:AE33').values = mapped;
catalog.recalculate();
const preview = await catalog.render({ sheetName: 'Feuille 1', range: 'A1:H4', scale: 1 });
await fs.writeFile('.xlsx-repair-work/ruijie-catalog-preview.png', new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(catalog)).save(outputPath);
console.log(`Created ${outputPath} with ${mapped.length} switches and ${mapped[0].length} columns.`);
