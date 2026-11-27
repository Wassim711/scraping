import fs from 'node:fs/promises';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const sourcePath = 'mytek_jortan_imou_cameras.xlsx';
const templatePath = 'outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/Switch_Ruijie_catalog_price_free.xlsx';
const outputPath = 'outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/Camera_Jortan_IMOU_catalog_price_free.xlsx';
const [source, catalog] = await Promise.all([
  SpreadsheetFile.importXlsx(await FileBlob.load(sourcePath)),
  SpreadsheetFile.importXlsx(await FileBlob.load(templatePath)),
]);
const sourceSheet = source.worksheets.getItem('Caméras Jortan IMOU');
const outputSheet = catalog.worksheets.getItem('Feuille 1');
const sourceRows = sourceSheet.getRange('A2:L22').values;
if (sourceRows.length !== 21) throw new Error(`Expected 21 cameras, got ${sourceRows.length}`);

const str = x => x === null || x === undefined ? '' : String(x).trim();
const esc = x => str(x).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;');
const norm = x => str(x).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
const h2 = x => `<h2 style="text-align: center; color: #e03e2d;">${esc(x)}</h2>`;
const h3 = x => `<h3 style="color: #236fa1;">${esc(x)}</h3>`;
const pricePattern = /\b(?:prix|tarif)\b|\b\d[\d ,.]*\s*(?:DT|TND)\b/i;
function parseSpecs(text) {
  const result = new Map();
  for (const part of str(text).split(/\s*\|\s*/)) {
    const colon = part.indexOf(':');
    if (colon < 1) continue;
    const key = norm(part.slice(0, colon));
    if (key && !result.has(key)) result.set(key, str(part.slice(colon + 1)));
  }
  return result;
}
const get = (specs, ...keys) => keys.map(k => specs.get(norm(k)) || '').find(Boolean) || '';

const mapped = sourceRows.map((row, i) => {
  const [ref, name, , , slug, priceInc, priceHt, brand, cover, imageText, specText, supplier] = row;
  if (!ref || !name || !brand || !cover || !imageText || !specText) throw new Error(`Incomplete source row ${i + 2}`);
  const specs = parseSpecs(specText);
  const usage = get(specs, 'Utilisation');
  const type = get(specs, 'Type de Caméra');
  const statedResolution = get(specs, 'Résolution');
  const sensorResolution = get(specs, 'Résolution de Capteur');
  const videoResolution = get(specs, 'Résolution Vidéos');
  const resolution = statedResolution && !/^(?:HD|Autre)$/i.test(statedResolution)
    ? statedResolution
    : sensorResolution && !/^Autre$/i.test(sensorResolution)
      ? sensorResolution : videoResolution || statedResolution;
  const narrativeVideoResolution = /\d|\b(?:HD|FHD|[2345]K)\b/i.test(videoResolution) ? videoResolution : '';
  const connectivity = get(specs, 'Connectivité', 'Connectivite');
  const night = get(specs, 'Vision nocturne');
  const storage = get(specs, 'Stockage');
  const lens = get(specs, 'Objectif');
  const rotation = get(specs, 'Rotation');
  const color = get(specs, 'Couleur');
  const warranty = get(specs, 'Garantie');
  const power = get(specs, 'Alimentation');
  const product = `${str(brand)} ${str(ref)}`;
  const kind = /^projecteur/i.test(str(name)) ? 'Projecteur solaire avec caméra' : 'Caméra de surveillance';
  const article = kind.startsWith('Projecteur') ? 'Le' : 'La';
  const subject = kind.startsWith('Projecteur') ? `le projecteur ${product}` : `la caméra ${product}`;

  const shortParts = [
    `<strong style="color: #e03e2d;">${esc(name)}</strong> : ${esc(kind.toLowerCase())}${resolution ? `, résolution ${esc(resolution)}` : ''}${usage ? `, usage ${esc(usage.toLowerCase())}` : ''}.`,
    connectivity ? `<strong style="color: #236fa1;">Connectivité :</strong> ${esc(connectivity)}.` : '',
    night ? `<strong style="color: #236fa1;">Vision nocturne :</strong> ${esc(night)}.` : '',
    storage ? `<strong style="color: #236fa1;">Stockage :</strong> ${esc(storage)}.` : '',
  ].filter(Boolean);
  const shortDescription = `<p>${shortParts.join('<br>')}</p>`;

  const specsForTable = [
    ['Marque', brand], ['Référence', ref], ['Type de caméra', type],
    ['Utilisation', usage], ['Résolution', resolution],
    ['Résolution de capteur', sensorResolution], ['Résolution vidéo', videoResolution],
    ['Objectif', lens], ['Connectivité', connectivity], ['Vision nocturne', night],
    ['Rotation', rotation], ['Stockage', storage], ['Alimentation', power],
    ['Couleur', color], ['Garantie', warranty],
  ].filter(([, v]) => str(v));
  const tableRows = specsForTable.map(([label, val]) => `<tr><td style="padding: 8px; border: 1px solid #dddddd;"><strong>${esc(label)}</strong></td><td style="padding: 8px; border: 1px solid #dddddd;">${esc(val)}</td></tr>`).join('');
  const table = `<table style="border-collapse: collapse; width: 100%;"><thead><tr style="background-color: #236fa1; color: #ffffff;"><th style="padding: 8px; text-align: left;">Caractéristique</th><th style="padding: 8px; text-align: left;">Détail</th></tr></thead><tbody>${tableRows}</tbody></table>`;

  const intro = `${article} <strong>${esc(name)}</strong> est un modèle ${esc(brand)} de référence <strong>${esc(ref)}</strong>${usage ? ` prévu pour un usage ${esc(usage.toLowerCase())}` : ''}.${resolution ? ` Sa résolution indiquée est de <strong>${esc(resolution)}</strong>.` : ''}`;
  const imageTextParagraph = `${sensorResolution && !/^Autre$/i.test(sensorResolution) ? `La résolution du capteur est de ${esc(sensorResolution)}.` : ''}${narrativeVideoResolution ? ` La résolution vidéo indiquée est de ${esc(narrativeVideoResolution)}.` : ''}${lens ? ` L'objectif est spécifié à ${esc(lens)}.` : ''}`.trim();
  const connectionText = `${connectivity ? `La connectivité indiquée est : ${esc(connectivity)}.` : ''}${night ? night.toLowerCase() === 'oui' ? ' La vision nocturne est prise en charge.' : ` La vision nocturne est indiquée comme ${esc(night)}.` : ''}${storage ? ` Le stockage mentionné est ${esc(storage)}.` : ''}`.trim();
  const bullets = [
    resolution ? `Résolution : ${resolution}` : '',
    usage ? `Utilisation : ${usage}` : '',
    connectivity ? `Connectivité : ${connectivity}` : '',
    night ? `Vision nocturne : ${night}` : '',
    storage ? `Stockage : ${storage}` : '',
  ].filter(Boolean);
  const faq = [
    h3(`Quelle est la résolution de ${subject} ?`),
    `<p>${resolution ? `La résolution indiquée pour ${esc(subject)} est de ${esc(resolution)}.` : `La fiche du modèle ${esc(ref)} ne précise pas de résolution générale.`}${narrativeVideoResolution ? ` La vidéo est spécifiée à ${esc(narrativeVideoResolution)}.` : ''}</p>`,
    h3(`Comment se connecte ${subject} ?`),
    `<p>${connectivity ? `La connectivité indiquée pour ce modèle est ${esc(connectivity)}.` : `La fiche du modèle ${esc(ref)} ne précise pas sa connectivité.`}${storage ? ` Le stockage mentionné est ${esc(storage)}.` : ''}</p>`,
  ].join('\n');
  const longDescription = [
    h2(`${kind} ${product} : présentation`),
    `<p>${intro}</p>`,
    h3('Image et utilisation'),
    `<p>${imageTextParagraph || `La fiche indique une utilisation ${esc(usage || 'de surveillance')}.`}</p>`,
    h3('Connectivité et fonctions'),
    `<p>${connectionText || `Les caractéristiques du modèle ${esc(ref)} sont détaillées dans le tableau ci-dessous.`}</p>`,
    `<ul>${bullets.map(x => `<li>${esc(x)}</li>`).join('')}</ul>`,
    h2('Caractéristiques techniques'),
    table,
    h2(`Questions fréquentes sur ${subject}`),
    faq,
  ].join('\n');

  const images = str(imageText).split(/\s*\|\s*/).filter(Boolean);
  if (!images.length || images[0] !== str(cover)) throw new Error(`Image/cover mismatch for ${ref}`);
  const legends = images.map((_, j) => j === 0 ? `${kind} ${product} vue principale` : `${kind} ${product} photo du produit ${j + 1}`).join(' | ');
  const shortResolution = (str(name).match(/\b\d+(?:[.,]\d+)?(?:\+\d+(?:[.,]\d+)?)?\s*MP\b/i) || [])[0] || (sensorResolution.match(/^\d+(?:[.,]\d+)?\s*MP/i) || [])[0] || '';
  const metaTitle = `${kind} ${product}${shortResolution ? ` ${shortResolution}` : ''} | Tunisie`;
  const metaParts = [`${kind} ${product}`, resolution ? `résolution ${resolution}` : '', usage ? `usage ${usage.toLowerCase()}` : '', connectivity ? `connectivité ${connectivity}` : '', night ? night.toLowerCase() === 'oui' ? 'vision nocturne' : `vision nocturne ${night}` : ''].filter(Boolean);
  while (metaParts.join(' ; ').length > 155 && metaParts.length > 2) metaParts.pop();
  const metaDescription = metaParts.join(' ; ') + '.';
  const keywords = [`caméra ${str(brand)} ${str(ref)}`, shortResolution ? `caméra ${shortResolution}` : '', usage ? `caméra ${usage.toLowerCase()}` : '', connectivity ? `caméra ${connectivity}` : ''].filter(Boolean).join(', ');
  for (const [field, text] of Object.entries({ keywords, shortDescription, longDescription, metaTitle, metaDescription, legends })) {
    if (pricePattern.test(text)) throw new Error(`Price mention in ${field} for ${ref}`);
  }
  if (/<img\b/i.test(longDescription)) throw new Error(`Image in long description for ${ref}`);
  if (longDescription.length > 32767) throw new Error(`Long description too large for ${ref}`);
  if (images.length !== legends.split(' | ').length) throw new Error(`Legend count mismatch for ${ref}`);

  return [
    keywords, ref, name, '', shortDescription, longDescription, metaTitle,
    metaDescription, slug, priceHt, 1.19, 'TVA 19%', priceInc, priceHt,
    0, 1, brand, supplier || ref, 'Caméra de surveillance',
    'Accueil | Réseaux et sécurité | Vidéosurveillance | Caméra de surveillance',
    cover, imageText, legends, 'both', specText, 1, 1, 0, 'new', 1,
    'Sur commande 24H',
  ];
});

// The Ruijie template contains 32 filled rows; clear the surplus products.
outputSheet.getRange('A2:AE33').values = Array.from({ length: 32 }, () => Array(31).fill(''));
outputSheet.getRange('A2:AE22').values = mapped;
catalog.recalculate();
const preview = await catalog.render({ sheetName: 'Feuille 1', range: 'A1:H4', scale: 1 });
await fs.writeFile('.xlsx-repair-work/camera-catalog-preview.png', new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(catalog)).save(outputPath);
console.log(`Created ${outputPath} with ${mapped.length} cameras and ${mapped[0].length} columns.`);
