import fs from 'node:fs/promises';
import {FileBlob, SpreadsheetFile} from '@oai/artifact-tool';
const dir='outputs/01a1c101-0655-7dc3-aee2-4dacca3f1670/';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(dir+'mytek_xiaomi_smartphones_corrected.xlsx'));
const sh=wb.worksheets.getItem('Xiaomi smartphones');
const urls=JSON.parse(await fs.readFile(new URL('./cms-urls.json',import.meta.url),'utf8'));
const alts=[
 ['Redmi A7 de face et de dos, avec son écran de 6,88 pouces et deux finitions pastel','Puce UNISOC T7250 du Redmi A7','Écran et module photo arrière du Redmi A7 à côté des chiffres des tests de qualité'],
 ['Dos des Redmi A7 Pro noir et orange avec leur module photo vertical','Écran du Redmi A7 Pro en mode paysage affichant une fleur aux couleurs vives','Gros plan sur le double appareil photo arrière du Redmi A7 Pro noir'],
 ['Vue de dos du Redmi Note 17 violet et de son bloc photo','Face avant du Redmi Note 17 avec un fragment de roche illustrant la protection de l’écran','Redmi Note 17 bleu clair au contact d’une vague, vu de dos'],
 ['Quatre finitions du Redmi 17 présentées côte à côte','Illustration de la protection en verre de l’écran du Redmi 17 face à de petits cailloux','Module photo arrière du Redmi 17 avec son capteur principal de 50 MP']
];
const profiles={
 'REDMI-A7':['Redmi A7','4G',0,'Avec sa dalle LCD de 6,88 pouces, le Redmi A7 offre une grande surface de lecture pour consulter un itinéraire ou agrandir le texte d’un message. Sa batterie de 5 200 mAh alimente cet écran et la connexion 4G.','Le processeur UNISOC T7250 fonctionne sous Android 15 Go Edition, une version du système pensée pour les configurations à mémoire limitée.','Le capteur arrière de 13 MP sert à photographier un document ou une scène du quotidien. En façade, la caméra de 8 MP prend le relais pour les appels vidéo.'],
 'REDMI-A7PRO':['Redmi A7 Pro','4G',1,'Le Redmi A7 Pro associe le processeur UNISOC T7250 à Xiaomi HyperOS 3. Sa connexion 4G permet de consulter ses messages, ses cartes et ses contenus en déplacement.','La dalle LCD de 6,9 pouces affiche 1 600 × 720 pixels. En mode paysage, cette largeur facilite la lecture des sous-titres. La batterie a une capacité de 6 000 mAh.','Pour les photos, le téléphone dispose d’un capteur principal de 13 MP au dos. La caméra avant de 8 MP permet de cadrer un selfie tout en regardant l’écran.'],
 'REDMI17':['Redmi 17','4G',3,'Le Redmi 17 4G réunit une batterie de 7 500 mAh et un processeur MediaTek Helio G91-Ultra. Il fonctionne sous Xiaomi HyperOS 3.','L’écran LCD de 6,9 pouces affiche 1 600 × 720 pixels. Son format donne de la place aux cartes de navigation comme aux vidéos en mode paysage.','Le module arrière utilise un capteur principal de 50 MP. À l’avant, une caméra de 8 MP permet de passer des appels vidéo et de prendre des autoportraits.'],
 'REDMI17-5G':['Redmi 17','5G',3,'Le Redmi 17 5G s’appuie sur le processeur Qualcomm Snapdragon 4 Gen 5. Il se connecte aux réseaux 5G compatibles et dispose d’une batterie de 7 500 mAh.','Sous Xiaomi HyperOS 3, les applications s’affichent sur une dalle LCD de 6,9 pouces. La définition de 1 600 × 720 pixels convient à la lecture des messages et à la consultation de cartes.','Le capteur principal de 50 MP se trouve au dos. Pour les selfies et les conversations vidéo, le téléphone utilise sa caméra frontale de 8 MP.'],
 'REDMI-N17':['Redmi Note 17','4G',2,'Le Redmi Note 17 4G dispose d’un capteur arrière de 50 MP et d’une caméra frontale de 16 MP. Les photos se consultent sur un grand écran AMOLED de 6,99 pouces.','Avec sa définition de 2 396 × 1 080 pixels, l’écran permet de distinguer les petits détails d’une image ou le texte d’une page web. Le processeur Snapdragon 6s 4G Gen 2 fait fonctionner Xiaomi HyperOS 3.','Une batterie de 7 700 mAh alimente le téléphone. En déplacement, la connexion 4G donne accès aux services de messagerie et de navigation.'],
 'REDMI-N17-5G':['Redmi Note 17','5G',2,'Le Redmi Note 17 5G combine un appareil photo arrière de 50 MP et une caméra frontale de 16 MP. La connexion 5G permet de partager ses clichés depuis une zone couverte.','Sa dalle AMOLED de 6,99 pouces affiche 2 396 × 1 080 pixels. Le processeur Snapdragon 4 Gen 4 prend en charge les applications et l’interface Xiaomi HyperOS 3.','La batterie de 7 700 mAh accompagne les usages mobiles, de la navigation GPS aux appels vidéo.'],
 'REDMI-15C':['Redmi 15C','4G',null,'Le Redmi 15C 4G est équipé d’un processeur MediaTek Helio G81-Ultra et de Xiaomi HyperOS 2. Sa dalle de 6,9 pouces affiche 1 600 × 720 pixels et offre de la place pour lire ou regarder une vidéo.','Le module arrière comprend un capteur principal de 50 MP. La caméra frontale de 8 MP sert aux selfies et aux appels vidéo.','Une batterie de 6 000 mAh alimente le téléphone, y compris lorsque vous utilisez la connexion 4G en déplacement.'],
 'REDMI-15C-5G':['Redmi 15C','5G',null,'Grâce au processeur MediaTek Dimensity 6300, le Redmi 15C 5G peut se connecter aux réseaux mobiles de cinquième génération. L’interface Xiaomi HyperOS 2 s’affiche sur un écran de 6,9 pouces.','La dalle de 1 600 × 720 pixels permet de cadrer les images du capteur principal de 50 MP ou les selfies de la caméra avant de 8 MP.','Le téléphone dispose d’une batterie de 6 000 mAh pour les appels, la navigation et la lecture vidéo.'],
 'REDMI-N14-5G':['Redmi Note 14','5G',null,'Le Redmi Note 14 5G associe le processeur MediaTek Dimensity 7025-Ultra à un écran AMOLED de 6,67 pouces. Avec 2 400 × 1 080 pixels, la dalle offre une image détaillée pour consulter des photos.','Les trois capteurs arrière de 108, 8 et 2 MP complètent la caméra frontale de 20 MP, destinée aux selfies et aux appels vidéo.','La batterie de 5 110 mAh alimente le téléphone sous Xiaomi HyperOS. La connexion 5G est disponible avec un forfait compatible en zone couverte.'],
 'REDMI-N15':['Redmi Note 15','4G',null,'Le Redmi Note 15 4G dispose d’un écran AMOLED de 6,77 pouces affichant 2 392 × 1 080 pixels. Le processeur MediaTek Helio G100-Ultra prend en charge les applications sous Xiaomi HyperOS 2.','Le capteur arrière de 108 MP permet de saisir les détails d’un sujet, tandis que la caméra frontale de 20 MP sert aux portraits et aux échanges vidéo.','La batterie de 6 000 mAh alimente l’écran et la connexion mobile 4G.']
};
const esc=s=>s.replaceAll('&','&amp;').replaceAll('"','&quot;').replaceAll('<','&lt;').replaceAll('>','&gt;');
sh.getRange('N1').values=[['Description fr']];
sh.getRange('N:N').format.columnWidth=85;
let imageCount=0;
for(const [i,row] of sh.getRange('A2:M49').values.entries()){
 const [,family,ram,storage]=row[0].match(/^(.+)-(\d+)\/(\d+)-[^/]+$/);
 const [model,network,group,...paragraphs]=profiles[family];
 const color=row[1].split(/\s+-\s*/).at(-1).trim();
 const title=`Xiaomi ${model} ${network} – ${ram} Go / ${storage} Go – ${color}`;
 const parts=['<h2>'+esc(title)+'</h2>'];
 paragraphs.forEach((p,k)=>{
   const variant=k===0?` Cette version en coloris ${color} dispose de ${ram} Go de RAM et de ${storage} Go de stockage.`:'';
   parts.push('<p>'+esc(p+variant)+'</p>');
   if(group!==null){
     parts.push('<p><img src="'+esc(urls[group][k])+'" alt="'+esc(alts[group][k])+'" style="max-width:100%;height:auto;" /></p>');
     imageCount++;
   }
 });
 const cell=sh.getRange('N'+(i+2));
 cell.values=[[parts.join('\n')]];
 if(row[12]==='Fixed')cell.format.fill='#FFF2B3';
}
if(imageCount!==93)throw Error('Unexpected family coverage');
wb.recalculate();
const preview=await wb.render({sheetName:'Xiaomi smartphones',range:'M1:N3',scale:1});
await fs.writeFile('.xlsx-repair-work/cms-preview.png',new Uint8Array(await preview.arrayBuffer()));
await (await SpreadsheetFile.exportXlsx(wb)).save(dir+'mytek_xiaomi_smartphones_descriptions.xlsx');
