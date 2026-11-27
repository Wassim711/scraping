import json
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ROWS = json.loads((ROOT/'debug/chuwi_language_input.json').read_text(encoding='utf-8'))
RATE = Decimal('8.7339')
RATE_DATE = '2026-10-28'
RATE_SOURCE = 'https://www.ecb.europa.eu/stats/policy_and_exchange_rates/euro_reference_exchange_rates/html/index.cs.html'
LANGS = {'fr':0, 'esp':1, 'ita':2}

def read_pack(filename):
    result={}
    for line in (ROOT/'debug'/filename).read_text(encoding='utf-8').splitlines():
        if line.strip():
            key,*translations=line.split('|')
            assert len(translations)==3
            result[key]=translations
    return result

LEADS=read_pack('chuwi_language_leads.txt')
KEYS={k.casefold():v for k,v in read_pack('chuwi_language_keys.txt').items()}
TERMS=read_pack('chuwi_language_terms.txt')
assert len(LEADS)==55
source=(ROOT/'debug/write_chuwi_seo.py').read_text(encoding='utf-8')
brieftext=re.search(r"BRIEFS = '''(.*?)'''",source,re.S)[1]
MODELS={line.split('|')[0]:line.split('|')[1] for line in brieftext.splitlines()}

def local_number(value):
    return re.sub(r'(?<=\d)\.(?=\d)',',',str(value))

def words(text,lang):
    if text is None:return None
    index=LANGS[lang]
    pairs={k.casefold():v[index] for k,v in TERMS.items()}
    pattern=r'(?<!\w)('+'|'.join(re.escape(k) for k in sorted(TERMS,key=len,reverse=True))+r')(?!\w)'
    value=re.sub(pattern,lambda m:pairs[m[0].casefold()],str(text),flags=re.I)
    value=re.sub(r'(\d+(?:\.\d+)?)-inch',lambda m:local_number(m[1])+{'fr':' pouces','esp':' pulgadas','ita':' pollici'}[lang],value,flags=re.I)
    value=re.sub(r'(\d+(?:\.\d+)?)\s*inch(?:es)?\b',lambda m:local_number(m[1])+{'fr':' pouces','esp':' pulgadas','ita':' pollici'}[lang],value,flags=re.I)
    if lang=='fr':
        value=re.sub(r'(\d+)\s*GB\b',r'\1 Go',value)
        value=re.sub(r'(\d+)\s*TB\b',r'\1 To',value)
    else:
        value=re.sub(r'(\d+)\s*(GB|TB)\b',r'\1 \2',value)
    return value

def meta_title(row,lang):
    title=words(row['Meta Title fr'],lang)
    nouns={
        'Laptops':['PC portable gaming','PC portable','Portátil gaming','Portátil','Notebook gaming','Notebook'],
        'Tablets':['Tablette','Tableta','Tablet'],
        'Mini PCs':['Mini PC'],
        'All-in-One PCs':['Tout-en-un','Todo en uno','All-in-one'],
        'Mice':['Souris','Ratón','Mouse'],
        'Keyboards':['Clavier','Teclado','Tastiera'],
        'Laptop Bags':['Sac pour portable','Bolsa para portátil','Borsa per notebook'],
        'Power Adapters':['Adaptateur secteur','Adaptador de corriente','Alimentatore'],
    }[row['Product Category']]
    for noun in nouns:
        match=re.search(r'(?<!\w)'+re.escape(noun)+r'(?!\w)',title,re.I)
        if match:
            title=(title[:match.start()]+title[match.end():]).strip()
            title=re.sub(r'\s+',' ',title)
            prefix=noun
            if noun in ['Tout-en-un','Todo en uno','All-in-one']:prefix='PC '+noun.lower()
            title=prefix+' '+title
            break
    return title

def spec_key(key,lang):
    index=LANGS[lang]
    if key.startswith('source '):
        return ['source ','fuente ','fonte '][index]+spec_key(key[7:],lang)
    return KEYS[key.casefold()][index] if key.casefold() in KEYS else key

def translate_specs(text,lang):
    parts=[]
    for part in text.split(' | '):
        key,value=part.split(':',1)
        parts.append(spec_key(key,lang)+':'+words(value,lang))
    return ' | '.join(parts)

def specs(row):
    return dict(p.split(':',1) for p in row['Caractéristiques'].split(' | '))

def drive_phrase(text,lang):
    text=re.sub(r'^a\s+','',text)
    capacity=re.search(r'\d+\s*(?:GB|TB)',text)[0]
    capacity=words(capacity,lang)
    if 'SSD' in text:
        return {'fr':f'un SSD de {capacity}','esp':f'un SSD de {capacity}','ita':f'un SSD da {capacity}'}[lang]
    return {'fr':f'{capacity} de stockage','esp':f'{capacity} de almacenamiento','ita':f'{capacity} di archiviazione'}[lang]

ACCESSORIES={
'130354':[
"La référence MK-CWLMSE permet d'identifier cette souris dans la gamme d'accessoires Chuwi. Utilisez ce code pour sélectionner un accessoire correspondant à votre commande ou à votre équipement.",
"La referencia MK-CWLMSE identifica este ratón dentro de la gama de accesorios Chuwi. Utiliza este código para seleccionar un accesorio que corresponda a tu pedido o equipo.",
"Il codice MK-CWLMSE identifica questo mouse nella gamma di accessori Chuwi. Usalo per scegliere un accessorio corrispondente al tuo ordine o alla tua postazione."],
'361642':[
"Sa conception sans fil convient à un bureau où vous préférez utiliser une souris séparée sans câble. La référence WS202 distingue cet accessoire des autres souris Chuwi.",
"Su diseño inalámbrico resulta adecuado para un escritorio en el que prefieras un ratón independiente sin cable. La referencia WS202 distingue este accesorio de otros ratones Chuwi.",
"Il design wireless è adatto a una scrivania dove preferisci un mouse separato senza cavo. Il codice WS202 distingue questo accessorio dagli altri mouse Chuwi."],
'146462':[
"La référence MK-CH10KB distingue ce clavier des autres périphériques de saisie Chuwi. Vérifiez l'appareil compatible et les exigences de connexion avant de le choisir pour une installation existante.",
"La referencia MK-CH10KB distingue este teclado de otros accesorios de entrada Chuwi. Comprueba el dispositivo compatible y los requisitos de conexión antes de elegirlo para un equipo existente.",
"Il codice MK-CH10KB distingue questa tastiera dagli altri accessori di input Chuwi. Verifica il dispositivo compatibile e i requisiti di connessione prima di sceglierla per una postazione esistente."],
'113078':[
"Utilisez la référence MK-CNBBAG pour identifier ce sac parmi les accessoires pour ordinateur portable. Comparez ses dimensions à celles de votre appareil avant de choisir le format.",
"Utiliza la referencia MK-CNBBAG para identificar esta bolsa entre los accesorios para portátil. Compara sus dimensiones con las de tu dispositivo antes de elegir el tamaño.",
"Usa il codice MK-CNBBAG per identificare questa borsa tra gli accessori per notebook. Confronta le dimensioni della borsa con quelle del dispositivo prima di scegliere il formato."],
'175509':[
"Utilisez le nom de gamme UBox pour identifier l'ordinateur concerné. Vérifiez le connecteur, la puissance de sortie et le modèle UBox exact avant de sélectionner une alimentation pour un appareil existant.",
"Utiliza el nombre de gama UBox para identificar el ordenador correspondiente. Comprueba el conector, la salida requerida y el modelo UBox exacto antes de elegir una fuente de alimentación.",
"Usa il nome della gamma UBox per identificare il computer interessato. Verifica il connettore, i valori di uscita e il modello UBox esatto prima di scegliere un alimentatore."],
}

def paragraph(text,row,lang):
    i=LANGS[lang];s=specs(row)
    if text.startswith('This configuration combines '):
        m=re.match(r'This configuration combines (.*?) processing with (.*?) of RAM and (.*?)\. Keep',text)
        cpu,ram,disk=m.groups();ram=words(ram,lang);disk=drive_phrase(disk,lang)
        return [f"Cette configuration associe le processeur {cpu} à {ram} de RAM et {disk}. Conservez applications, documents et médias sur le disque installé, tandis que la mémoire prend en charge vos programmes ouverts.",
                f"Esta configuración combina el procesador {cpu} con {ram} de RAM y {disk}. Guarda aplicaciones, documentos y contenido multimedia en la unidad instalada mientras la memoria se utiliza para los programas abiertos.",
                f"Questa configurazione abbina il processore {cpu} a {ram} di RAM e {disk}. Conserva applicazioni, documenti e contenuti multimediali sull'unità installata, mentre la memoria viene utilizzata per i programmi aperti."][i]
    if text.startswith('Inside this version, '):
        m=re.match(r'Inside this version, (?:a|an) (.*?) processor is paired with (.*?) of RAM\. The (.*?) provides',text)
        cpu,ram,disk=m.groups();ram=words(ram,lang);disk=drive_phrase(disk,lang)
        return [f"Cette version intègre un processeur {cpu}, {ram} de RAM et {disk}. Le stockage local accueille les applications installées, les fichiers de travail et vos médias personnels.",
                f"Esta versión incorpora un procesador {cpu}, {ram} de RAM y {disk}. El almacenamiento local permite guardar aplicaciones instaladas, archivos de trabajo y contenido multimedia personal.",
                f"Questa versione integra un processore {cpu}, {ram} di RAM e {disk}. L'archiviazione locale ospita applicazioni installate, file di lavoro e contenuti multimediali personali."][i]
    if text.startswith('For applications and local files, '):
        m=re.match(r'For applications and local files, this version supplies (.*?) of RAM alongside (.*?)\. The (.*?) processor',text)
        ram,disk,cpu=m.groups();ram=words(ram,lang);disk=drive_phrase(disk,lang)
        return [f"Pour les applications et les fichiers locaux, cette version propose {ram} de RAM et {disk}. Le processeur {cpu} constitue le cœur de cette configuration, tandis que le disque installé assure le stockage local.",
                f"Para aplicaciones y archivos locales, esta versión ofrece {ram} de RAM y {disk}. El procesador {cpu} constituye la base de esta configuración, mientras la unidad instalada se encarga del almacenamiento local.",
                f"Per applicazioni e file locali, questa versione offre {ram} di RAM e {disk}. Il processore {cpu} è al centro della configurazione, mentre l'unità installata gestisce l'archiviazione locale."][i]
    if text.startswith('The ') and ' screen ' in text:
        screen=local_number(s['screen size'].replace(' inch',''))
        panel=s.get('panel type','');res=re.sub(r'\s*[x*×]\s*',' x ',s.get('screen resolution',''))
        refresh=s.get('refresh rate','')
        starts=[f"L'écran {panel+' ' if panel else ''}de {screen} pouces",f"La pantalla {panel+' ' if panel else ''}de {screen} pulgadas",f"Lo schermo {panel+' ' if panel else ''}da {screen} pollici"]
        if res:
            ends=[f" affiche une résolution de {res}",f" tiene una resolución de {res}",f" ha una risoluzione di {res}"]
        else:
            ends=[" définit la surface d'affichage de cette configuration"," define el área de visualización de esta configuración"," definisce l'area di visualizzazione di questa configurazione"]
        value=starts[i]+ends[i]
        if refresh:value += [f" et une fréquence de rafraîchissement de {refresh}",f" y una frecuencia de actualización de {refresh}",f" e una frequenza di aggiornamento di {refresh}"][i]
        value+='.'
        if 'Touch input adds' in text:value+=' '+["La saisie tactile complète la navigation au clavier.","La entrada táctil complementa la navegación con teclado.","L'input touch completa la navigazione con tastiera."][i]
        if 'aspect ratio sets' in text:
            ratio=s['aspect ratio'];value+=' '+[f"Le format {ratio} définit les proportions de l'espace de travail.",f"La relación {ratio} define las proporciones del espacio de trabajo.",f"Il rapporto {ratio} definisce le proporzioni dello spazio di lavoro."][i]
        return value
    if text.startswith('Graphics are handled by '):
        graphics=text.split('Graphics are handled by ',1)[1].split('. The mini PC')[0]
        return [f"Les graphismes sont assurés par {graphics}. Le format mini PC vous permet de choisir l'écran séparé, le clavier et la souris adaptés à votre bureau.",
                f"Los gráficos están a cargo de {graphics}. El formato mini PC permite elegir el monitor independiente, el teclado y el ratón adecuados para tu escritorio.",
                f"La grafica è gestita da {graphics}. Il formato mini PC consente di scegliere monitor separato, tastiera e mouse adatti alla tua postazione."][i]
    if text.startswith('The mini PC format leaves'):
        return ["Le format mini PC laisse le choix de l'écran et des périphériques d'entrée à votre installation de bureau, au lieu de les intégrer à un écran incorporé.",
                "El formato mini PC permite elegir la pantalla y los dispositivos de entrada para tu escritorio, en lugar de integrarlos con una pantalla incorporada.",
                "Il formato mini PC lascia la scelta dello schermo e dei dispositivi di input alla tua postazione, anziché integrarli con uno schermo incorporato."][i]
    if text.startswith('The GeForce RTX 5070 Ti'):
        return ["La configuration GeForce RTX 5070 Ti dispose de 12 Go de mémoire graphique dédiée. Un clavier rétroéclairé avec éclairage RVB par touche et pavé numérique complète l'équipement destiné au jeu.",
                "La configuración GeForce RTX 5070 Ti incluye 12 GB de memoria gráfica dedicada. Un teclado retroiluminado con iluminación RGB por tecla y teclado numérico completa el equipamiento para juegos.",
                "La configurazione GeForce RTX 5070 Ti include 12 GB di memoria grafica dedicata. Una tastiera retroilluminata con illuminazione RGB per tasto e tastierino numerico completa la dotazione dedicata al gioco."][i]
    if text.endswith('provide the listed wireless connections.'):
        network=text.split(' provide the listed')[0].replace(' and ',[' et ',' y ',' e '][i])
        return [network+' assurent les connexions sans fil annoncées.',network+' proporcionan las conexiones inalámbricas indicadas.',network+' forniscono le connessioni wireless indicate.'][i]
    if text.endswith('is included for wireless networking.'):
        network=text.split(' is included')[0]
        return [network+' est inclus pour la connexion au réseau sans fil.',network+' está incluido para la conexión a la red inalámbrica.',network+' è incluso per la connessione alla rete wireless.'][i]
    if text.endswith('completes the software configuration.'):
        os=text.split(' completes')[0]
        return [os+' complète la configuration logicielle.',os+' completa la configuración de software.',os+' completa la configurazione software.'][i]
    if text.startswith('This is a display-sale unit;'):
        return ["Il s'agit d'un modèle d'exposition : consultez son état et les accessoires inclus avant de commander.","Se trata de una unidad de exposición: revisa su estado y los accesorios incluidos antes de realizar el pedido.","Si tratta di un'unità da esposizione: verifica le condizioni e gli accessori inclusi prima di ordinare."][i]
    if text=='This version is offered as a clearance listing.':
        return ["Cette version est proposée en déstockage.","Esta versión se ofrece en liquidación.","Questa versione è proposta in liquidazione."][i]
    raise ValueError('Untranslated paragraph: '+text)

def translate_description(row,lang):
    paragraphs=row['Description'].split('\n\n')
    result=[LEADS[row['Reference']][LANGS[lang]]]
    if row['Reference'] in ACCESSORIES:
        result.append(ACCESSORIES[row['Reference']][LANGS[lang]])
    else:
        result.extend(paragraph(p,row,lang) for p in paragraphs[1:])
    return '\n\n'.join(result)

ACCESSORY_META={
'130354':["Identifiez la souris Chuwi MK-CWLMSE pour votre installation informatique. Sa référence précise permet de retrouver l'accessoire correspondant à votre équipement.","Identifica el ratón Chuwi MK-CWLMSE para tu equipo informático. Su referencia precisa permite localizar el accesorio correspondiente a tu instalación.","Identifica il mouse Chuwi MK-CWLMSE per la tua postazione. Il codice preciso consente di trovare l'accessorio corrispondente alla tua dotazione."],
'361642':["Ajoutez la souris sans fil Chuwi WS202 à votre équipement. Consultez sa référence et ses caractéristiques avant de choisir un accessoire pour votre bureau.","Añade el ratón inalámbrico Chuwi WS202 a tu equipo. Consulta su referencia y los detalles del accesorio antes de elegir un dispositivo para tu escritorio.","Aggiungi il mouse wireless Chuwi WS202 alla tua postazione. Consulta il codice e i dettagli dell'accessorio prima di scegliere un dispositivo per la scrivania."],
'146462':["Retrouvez le clavier Chuwi MK-CH10KB pour une installation compatible. Consultez la référence de l'accessoire et les détails de l'offre avant de commander.","Encuentra el teclado Chuwi MK-CH10KB para un equipo compatible. Consulta la referencia del accesorio y los detalles de la oferta antes de realizar el pedido.","Trova la tastiera Chuwi MK-CH10KB per una postazione compatibile. Consulta il codice dell'accessorio e i dettagli dell'offerta prima di ordinare."],
'113078':["Transportez votre portable avec le sac Chuwi MK-CNBBAG. Vérifiez sa référence et ses dimensions pour choisir un accessoire adapté à votre appareil.","Transporta tu portátil con la bolsa Chuwi MK-CNBBAG. Comprueba su referencia y dimensiones para elegir un accesorio adecuado para tu dispositivo.","Trasporta il notebook con la borsa Chuwi MK-CNBBAG. Verifica il codice e le dimensioni per scegliere un accessorio adatto al tuo dispositivo."],
'175509':["Retrouvez un adaptateur secteur Chuwi pour la gamme UBox. Vérifiez le modèle, le connecteur et la sortie requise avant de choisir l'alimentation.","Encuentra un adaptador de corriente Chuwi para la gama UBox. Comprueba el modelo, el conector y la salida necesaria antes de elegir la alimentación.","Trova un alimentatore Chuwi per la gamma UBox. Verifica il modello del computer, il connettore e l'uscita richiesta prima di scegliere l'alimentazione."],
}

def translate_meta(row,index,lang):
    i=LANGS[lang]
    if row['Reference'] in ACCESSORY_META:return ACCESSORY_META[row['Reference']][i]
    s=specs(row);model='Chuwi '+MODELS[row['Reference']]
    cpu=s.get('processor','').replace('Intel Core ','').replace('AMD ','')
    cpu=re.sub(r'\bR([579])[- ]',r'Ryzen \1 ',cpu)
    ram=words(s.get('ram',''),lang);storage=words(s.get('storage capacity',''),lang)
    disk=storage+(' SSD' if s.get('storage type')=='SSD' else [' de stockage',' de almacenamiento',' di archiviazione'][i])
    if index%2==0:
        value=[f"{model} : {cpu}, {ram} de RAM et {disk}.",f"{model}: {cpu}, {ram} de RAM y {disk}.",f"{model}: {cpu}, {ram} di RAM e {disk}."][i]
    else:
        value=[f"Découvrez {model} avec {cpu}, {ram} de RAM et {disk}.",f"Descubre {model} con {cpu}, {ram} de RAM y {disk}.",f"Scopri {model} con {cpu}, {ram} di RAM e {disk}."][i]
    screen=s.get('screen size','').replace(' inch','')
    if screen:
        value+=' '+[f"Écran de {local_number(screen)} pouces.",f"Pantalla de {local_number(screen)} pulgadas.",f"Schermo da {local_number(screen)} pollici."][i]
    if s.get('display unit')=='Yes':value+=' '+["Modèle d'exposition.","Unidad de exposición.","Unità da esposizione."][i]
    elif s.get('clearance')=='Yes':value+=' '+["Version en déstockage.","Versión en liquidación.","Versione in liquidazione."][i]
    else:
        match=re.search(r'Windows 11(?:\s+(?:Home|Pro))?',s.get('operating system',''))
        if match and len(value+' '+match[0]+'.')<=170:value+=' '+match[0]+'.'
    if row['Reference']=='399745':
        value=["Chuwi Hi10 Max : tablette Windows de 12,96 pouces, 12 Go de RAM et SSD de 512 Go. Écran de 2880 x 1920 pixels et processeur Intel Ultra 5 125U.",
               "Chuwi Hi10 Max: tableta Windows de 12,96 pulgadas, 12 GB de RAM y SSD de 512 GB. Pantalla de 2880 x 1920 píxeles e Intel Ultra 5 125U.",
               "Chuwi Hi10 Max: tablet Windows da 12,96 pollici, 12 GB di RAM e SSD da 512 GB. Schermo da 2880 x 1920 pixel e Intel Ultra 5 125U."][i]
    return value

def translate_note(text,lang):
    if not text:return text
    index=LANGS[lang]
    phrases={
        'Source gtin is an internal identifier, not a verified product GTIN: ':['Le GTIN de la source est un identifiant interne, pas un GTIN produit vérifié : ','El GTIN de la fuente es un identificador interno, no un GTIN de producto verificado: ','Il GTIN della fonte è un identificatore interno, non un GTIN di prodotto verificato: '],
        'GTIN not supplied by source':['GTIN non fourni par la source','GTIN no facilitado por la fuente','GTIN non fornito dalla fonte'],
        'Operating system differs between title and description; title configuration retained':["Le système d'exploitation diffère entre le titre et la description ; configuration du titre conservée","El sistema operativo difiere entre el título y la descripción; se conserva la configuración del título","Il sistema operativo differisce tra titolo e descrizione; mantenuta la configurazione del titolo"],
    }
    for old,values in phrases.items():text=text.replace(old,values[index])
    return text

packs={}
for lang in ['eng','fr','esp','ita']:
    result=[]
    for index,row in enumerate(ROWS):
        new=dict(row)
        for key in ['Price Tax Inc','prix reduit']:
            if row[key] is not None:
                new[key]=float((Decimal(str(row[key]))/RATE).quantize(Decimal('.01'),rounding=ROUND_HALF_UP))
        new['Currency']='EUR'
        new['FX HKD per EUR']=float(RATE)
        new['FX Date']=RATE_DATE
        new['FX Source']=RATE_SOURCE
        if lang!='eng':
            for key in ['Name fr','Meta Title fr','Catégorie','Product Category']:
                new[key]=words(row[key],lang)
            new['Meta Title fr']=meta_title(row,lang)
            new['sheet']=words(row['sheet'],lang)
            new['Meta Description fr']=translate_meta(row,index,lang)
            new['Description']=translate_description(row,lang)
            new['Caractéristiques']=translate_specs(row['Caractéristiques'],lang)
            new['Specification Notes']=translate_note(row['Specification Notes'],lang)
        result.append(new)
    assert len(result)==55
    assert all(r['Currency']=='EUR' for r in result)
    for r,source_row in zip(result,ROWS):
        for key in ['Reference','Reference Supplier','Product Link','GTIN','Image URLs','IMAGE DE COUVERTURE URL','Brand']:
            assert r[key]==source_row[key]
        assert len(r['Caractéristiques'].split(' | '))==len(source_row['Caractéristiques'].split(' | '))
    packs[lang]=result
    print(lang,'records',len(result),'meta title max',max(len(r['Meta Title fr']) for r in result),'meta description max',max(len(r['Meta Description fr']) for r in result))
(ROOT/'debug/chuwi_language_packs.json').write_text(json.dumps(packs,ensure_ascii=False,indent=2),encoding='utf-8')
print('Example converted prices:',packs['eng'][0]['Price Tax Inc'],packs['eng'][0]['prix reduit'])
