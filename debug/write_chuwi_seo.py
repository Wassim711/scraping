"""Create original English catalogue copy from a restricted set of product facts."""
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ROWS = json.loads((ROOT/'debug/chuwi_seo_input.json').read_text(encoding='utf-8'))
# Product-specific editorial direction. No source descriptions are reused here.
BRIEFS = '''130354|Mouse MK-CWLMSE|Chuwi MK-CWLMSE Mouse - Computer Accessory|Complete a computer setup with the Chuwi MK-CWLMSE mouse, a separately identified accessory for Chuwi products.
478753|MiniBook X|Chuwi MiniBook X 10.51-inch Laptop - U300, 16GB, 512GB|Keep your laptop footprint small with the Chuwi MiniBook X, built around a 10.51-inch touch display and an Intel U300 processor.
491012|MiniBook X|Chuwi MiniBook X U300 - 16GB RAM, 512GB SSD Laptop|The Chuwi MiniBook X brings a 16GB memory configuration to a 10.51-inch laptop for users who prefer a smaller screen format.
175508|UBox|Chuwi UBox Mini PC - Ryzen 5 6600H, 16GB, 512GB|Build your desktop around the Chuwi UBox, combining a Ryzen 5 6600H processor with Radeon 660M graphics in a mini PC.
113078|Laptop Bag MK-CNBBAG|Chuwi MK-CNBBAG Laptop Bag - Carrying Accessory|The Chuwi MK-CNBBAG laptop bag adds a dedicated carrying accessory to your computer setup.
463396|Hi10 Max|Chuwi Hi10 Max 2-in-1 Tablet - 125U, 12GB, 512GB|Switch between a tablet format and keyboard-based work with the Chuwi Hi10 Max, a Windows device designed for a detachable magnetic keyboard.
500621|LarkBox X|Chuwi LarkBox X 100U Mini PC - 16GB RAM, 512GB SSD|The Chuwi LarkBox X keeps desktop hardware compact with a 100U processor and a case measuring 127 x 127 x 49mm.
500634|Unitech 27|Chuwi Unitech 27 All-in-One - QHD, 16GB, 512GB|Bring the display and computer together with the Chuwi Unitech 27, a 27-inch all-in-one with a 120Hz QHD screen.
500625|NeoBook|Chuwi NeoBook 14-inch Laptop - 100U, 16GB, 512GB SSD|Choose a 14-inch format for daily documents, browsing and study with the Chuwi NeoBook, supplied with 16GB of RAM.
500619|AuBox i9|Chuwi AuBox i9 Mini PC - Core i9-13900HK, 16GB, 512GB|The Chuwi AuBox i9 puts an Intel Core i9-13900HK configuration into a mini desktop for users building a separate-monitor workspace.
478754|UniBook|Chuwi UniBook 14-inch Laptop - Core 3, 8GB, 256GB SSD|The Chuwi UniBook combines a 14-inch display with an Intel Core 3 304 processor for an everyday Windows laptop setup.
465205|Unitech 24|Chuwi Unitech 24 All-in-One PC - Ryzen 5, 16GB, 512GB|Create a desk setup around one integrated computer and screen with the 24-inch Chuwi Unitech 24.
399746|AuBox X|Chuwi AuBox X Mini PC - Ultra 5 226V, 16GB, 512GB|The Chuwi AuBox X pairs an Intel Core Ultra 5 226V processor with Arc 130V graphics in a mini PC format.
116797|FreeBook|Chuwi FreeBook N100 13.5-inch Laptop - Display Unit|This Chuwi FreeBook is a display-sale unit with an Intel N100 processor, 12GB of RAM and a 13.5-inch touch screen.
257298|Unitech 27|Chuwi Unitech 27 All-in-One - 180Hz, 16GB RAM, 1TB SSD|Give documents, media and desktop applications a 27-inch workspace with this Chuwi Unitech 27 all-in-one configuration.
478376|UniBook|Chuwi UniBook Core 3 304 - 14-inch, 8GB, 256GB Laptop|The Chuwi UniBook balances a 14-inch screen with a listed weight of 1.2kg, giving this configuration a portable notebook format.
463413|Unitech 24|Chuwi Unitech 24 Ryzen 5 PC - 16GB DDR5, 512GB SSD|This Chuwi Unitech 24 combines a Ryzen 5 6600H processor and 16GB of DDR5 memory in an all-in-one desktop.
463406|CoreBook Air Plus|Chuwi CoreBook Air Plus 16-inch - 16GB RAM, 512GB SSD|Choose a wider laptop workspace with the Chuwi CoreBook Air Plus, featuring a 16-inch screen in a 16:10 format.
499029|NeoBook NB-CNEOBK|Chuwi NB-CNEOBK 14-inch Laptop - 100U, 16GB, 512GB|The Chuwi NB-CNEOBK brings a 100U processor, 16GB of RAM and 512GB SSD storage together in a 14-inch laptop.
458812|Hi10 Max|Chuwi Hi10 Max 12.96-inch Tablet - Ultra 5, 12GB, 512GB|The Chuwi Hi10 Max offers a 12.96-inch IPS display in a Windows tablet format, with an Intel Ultra 5 125U processor at its core.
443974|AuBox X|Chuwi AuBox X Ultra 5 Mini Desktop - 16GB, 512GB SSD|Arrange a multi-screen desktop around the Chuwi AuBox X, with HDMI, DisplayPort and USB-C connections listed for this configuration.
443982|LarkBox X|Chuwi LarkBox X i3-1220P Mini PC - 8GB, 256GB SSD|Start with a compact desktop base using the Chuwi LarkBox X, configured with an Intel Core i3-1220P and 8GB of DDR4 memory.
391138|UBox|Chuwi UBox Ryzen 5 Mini PC - 16GB RAM, 512GB SSD|The Chuwi UBox combines a Ryzen 5 6600H processor with a range of desktop connections in a compact computer chassis.
146462|Keyboard MK-CH10KB|Chuwi MK-CH10KB Keyboard - Computer Input Accessory|Add the Chuwi MK-CH10KB keyboard to a compatible computer setup when you need a separately identified typing accessory.
228575|MiniBook X|Chuwi MiniBook X N150 Laptop - 10.51-inch, 16GB, 512GB|The Chuwi MiniBook X N150 offers a 10.51-inch laptop format with 16GB of LPDDR5 memory and a 512GB SSD.
169629|CoreBook X|Chuwi CoreBook X 14-inch Laptop - i5, 16GB, 1TB SSD|This Chuwi CoreBook X pairs a 14-inch display with 1TB of SSD storage for users who want room for projects and files.
128237|CoreBook X|Chuwi CoreBook X i5-12450H - 16GB, 512GB, Grey Laptop|The grey Chuwi CoreBook X brings an Intel Core i5-12450H processor to a 14-inch laptop with a 3:2 display format.
209647|GemiBook X Pro|Chuwi GemiBook X Pro N150 - 14.1-inch, 16GB, 512GB|Choose the 16GB memory version of the Chuwi GemiBook X Pro for a 14.1-inch Windows laptop with Intel N150 processing.
198918|Hi10 Max|Chuwi Hi10 Max N150 Tablet - 3K, 12GB RAM, 512GB SSD|Take a 3K screen into a tablet-based workspace with this Intel N150 version of the Chuwi Hi10 Max.
212430|CoreBook X|Chuwi CoreBook X i5 Laptop - 32GB RAM, 1TB SSD|This CoreBook X configuration combines an Intel Core i5-12450H processor with 32GB of RAM and a 1TB SSD.
209625|GemiBook X Pro|Chuwi GemiBook X Pro N150 - 14.1-inch, 8GB, 256GB|The Chuwi GemiBook X Pro offers an Intel N150 processor, 8GB of RAM and a 256GB SSD in this 14.1-inch configuration.
198914|CoreBook X|Chuwi CoreBook X i9-13900HK Laptop - 32GB, 1TB SSD|Choose the 32GB memory configuration of the Chuwi CoreBook X with an Intel Core i9-13900HK processor and 1TB of SSD storage.
167158|LapBook Air|Chuwi LapBook Air N3450 Laptop - 8GB, 128GB Clearance|The Chuwi LapBook Air N3450 is a clearance laptop configuration with 8GB of RAM and 128GB of storage.
308657|CoreBook Air|Chuwi CoreBook Air 14-inch Laptop - Ryzen 5, Indigo Blue|The indigo blue Chuwi CoreBook Air combines a 14-inch IPS screen with a Ryzen 5 6600H processor and 16GB of memory.
95515|LarkBox X 2023|Chuwi LarkBox X 2023 Mini PC - N100, 12GB, 512GB|The Chuwi LarkBox X 2023 offers an Intel N100 desktop configuration in a black-and-white mini PC.
198908|LarkBox S|Chuwi LarkBox S Mini PC - i3-1220P, 16GB, 512GB SSD|Set up a desktop around the Chuwi LarkBox S, a mini PC measuring 118 x 118 x 41.3mm in this configuration.
437748|AuBox AI 365|Chuwi AuBox AI 365 Mini PC - Ryzen AI 9, 32GB, 1TB|The Chuwi AuBox AI 365 combines a Ryzen AI 9 365 processor, Radeon 880M graphics and 32GB of memory in a mini desktop.
244815|UBox 7430U|Chuwi UBox 7430U Mini PC - Ryzen 5, 16GB, 512GB SSD|Choose the Ryzen 5 7430U version of the Chuwi UBox for a mini desktop supplied with 16GB of memory and 512GB SSD storage.
175509|UBox Power Adapter|Chuwi UBox Power Adapter - Desktop Power Accessory|The Chuwi UBox power adapter is a power accessory identified for the UBox desktop range.
443980|AuBox AI 365|Chuwi AuBox AI 365 Desktop - 32GB RAM, 1TB SSD|Build a compact Ryzen AI desktop with the Chuwi AuBox AI 365, combining 32GB of DDR5 memory with a 1TB SSD.
116870|FreeBook|Chuwi FreeBook i3-1215U Laptop - Touch, 12GB, 512GB SSD|Use the Chuwi FreeBook's 13.5-inch touch display for a laptop setup that also supports a convertible screen position.
116794|CoreBook X|Chuwi CoreBook X i3 Laptop - 16GB, 512GB Display Unit|This display-sale Chuwi CoreBook X combines an Intel Core i3-1215U processor with a 14-inch IPS screen.
324447|FreeBook N150|Chuwi FreeBook N150 13.5-inch Laptop - 16GB, 512GB SSD|The Chuwi FreeBook N150 pairs a 13.5-inch display with 16GB of LPDDR5 RAM for a Windows 11 Home laptop configuration.
211272|GameBook|Chuwi GameBook 16-inch Gaming Laptop - RTX 5070 Ti|The Chuwi GameBook combines a 300Hz 16-inch screen with Ryzen 9 9955HX processing and GeForce RTX 5070 Ti graphics.
211281|AuBox R7|Chuwi AuBox R7 Mini PC - Ryzen 7 8745HS, 16GB, 512GB|The Chuwi AuBox R7 brings Ryzen 7 8745HS processing and Radeon 780M graphics to a mini desktop configuration.
211299|AuBox i9|Chuwi AuBox i9-13900HK Mini PC - 32GB RAM, 1TB SSD|This Chuwi AuBox i9 version combines an Intel Core i9-13900HK processor with 32GB of memory and a 1TB SSD.
336214|CoreBook X|Chuwi CoreBook X i9 Laptop - 16GB RAM, 1TB SSD|The Chuwi CoreBook X offers a 14-inch laptop configuration with an Intel Core i9-13900HK processor, 16GB of RAM and a 1TB SSD.
169625|CoreBook X Pro|Chuwi CoreBook X Pro 15.6-inch Laptop - i5, 16GB, 512GB|Choose a 15.6-inch workspace with the Chuwi CoreBook X Pro, supplied with an Intel Core i5-12450H processor and 16GB of RAM.
180956|LapBook Pro|Chuwi LapBook Pro N4100 - 8GB, 256GB Clearance Laptop|This grey Chuwi LapBook Pro is a clearance configuration pairing an Intel N4100 processor with 8GB of RAM and 256GB of storage.
437735|CoreBook Air|Chuwi CoreBook Air Ryzen 5 Laptop - 14-inch, 16GB, 512GB|The Chuwi CoreBook Air places a Ryzen 5 6600H processor and 16GB of LPDDR5 memory behind a 14-inch display.
437739|LarkBox X|Chuwi LarkBox X i3 Mini Desktop - 8GB RAM, 256GB SSD|The Chuwi LarkBox X offers a Core i3-1220P desktop configuration with 8GB of RAM and 256GB of SSD storage.
437724|CoreBook X|Chuwi CoreBook X i3-1220P Laptop - 16GB, 512GB SSD|This Chuwi CoreBook X pairs Intel Core i3-1220P processing with 16GB of DDR4 memory in a 14-inch laptop format.
437740|AuBox i7|Chuwi AuBox i7-13620H Mini PC - 32GB RAM, 1TB SSD|The Chuwi AuBox i7 combines an Intel Core i7-13620H processor with 32GB of memory and a 1TB SSD in a mini desktop.
399745|Hi10 Max|Chuwi Hi10 Max Windows Tablet - 12.96-inch, 12GB, 512GB|The Chuwi Hi10 Max brings a 12.96-inch, 2880 x 1920 screen to a Windows tablet configuration with 12GB of memory.
361642|WS202 Wireless Mouse|Chuwi WS202 Wireless Mouse - Computer Accessory|The Chuwi WS202 is a wireless mouse for users adding a separate pointing device to their computer setup.'''

briefs={}
for line in BRIEFS.splitlines():
    key,model,title,lead=line.split('|',3)
    briefs[key]={'model':model,'title':title,'lead':lead}
assert len(briefs)==55

def tidy(value):
    value=re.sub(r'\s+', ' ',str(value or '')).strip()
    return value.replace('®','').replace('™','')

def capacity(value):
    return re.sub(r'\s*(GB|TB)\b',r'\1',tidy(value),flags=re.I)

def facts(row):
    return {k:tidy(v) for k,v in (bit.split(':',1) for bit in row['Caractéristiques'].split(' | '))}

def cpu_name(value):
    value=tidy(value)
    value=re.sub(r'\bR([579])[- ]',r'Ryzen \1 ',value)
    value=re.sub(r'\b(i[3579])\s+(\d)',r'\1-\2',value,flags=re.I)
    value=re.sub(r'Ryzen([3579])',r'Ryzen \1',value)
    value=re.sub(r'^(?:Intel\s+)?U5\s+', 'Intel Core Ultra 5 ',value)
    if value=='U300':value='Intel U300'
    if re.fullmatch(r'N\d+|100U',value):value='Intel '+value
    if re.match(r'^i[3579]-',value,re.I):value='Intel Core '+value
    elif re.match(r'^Core\s',value):value='Intel '+value
    elif re.match(r'^Ultra\s',value):value='Intel Core '+value
    value=re.sub(r'([UPH])\b',lambda m:m[1].upper(),value)
    return value

def os_name(value):
    # A few source fields contain adjacent text; only use the OS phrase itself.
    match=re.search(r'Windows 11(?:\s+(?:Home|Pro))?',value or '',re.I)
    return match[0] if match else ''

def join_words(values):
    if len(values)<2:return ''.join(values)
    return ', '.join(values[:-1])+' and '+values[-1]

def describe(row,index):
    b=briefs[row['Reference']];s=facts(row)
    model='Chuwi '+b['model'];category=row['Product Category']
    cpu=cpu_name(s.get('processor',''))
    ram=capacity(s.get('ram',''))
    storage=capacity(s.get('storage capacity',''))
    disk=storage+(' SSD' if s.get('storage type')=='SSD' else ' storage')
    disk_phrase='a '+disk if s.get('storage type')=='SSD' else storage+' of storage'
    os=os_name(s.get('operating system',''))
    paras=[b['lead']]
    if category in ['Mice','Keyboards','Laptop Bags','Power Adapters']:
        extras={
            '130354':'Model MK-CWLMSE identifies this mouse within the Chuwi accessory range. Use this reference when matching an accessory to your existing order or computer setup.',
            '361642':'Its wireless design suits a desk where you prefer a separate mouse without a mouse cable. The WS202 model reference distinguishes this accessory from other Chuwi mice.',
            '146462':'The MK-CH10KB reference makes this keyboard easy to distinguish from other Chuwi input accessories. Confirm the matching device and connection requirements when selecting it for an existing setup.',
            '113078':'Use the MK-CNBBAG reference to identify this bag when selecting accessories alongside your laptop. Check the bag dimensions against your device before choosing a fit.',
            '175509':'Use the UBox range name when identifying the intended computer. Match the adapter connector, output rating and exact UBox model before selecting a power supply for an existing machine.',
        }
        paras.append(extras[row['Reference']])
        return '\n\n'.join(paras)
    if index%3==0:
        paras.append(f'This configuration combines {cpu} processing with {ram} of RAM and {disk_phrase}. Keep applications, documents and media on the installed drive while using the supplied memory for your open programs.')
    elif index%3==1:
        article='an' if cpu.lower().startswith(('intel','amd','ultra','i3','i5','i7','i9')) else 'a'
        paras.append(f'Inside this version, {article} {cpu} processor is paired with {ram} of RAM. The {disk} provides local space for installed applications, work files and personal media.')
    else:
        paras.append(f'For applications and local files, this version supplies {ram} of RAM alongside {disk_phrase}. The {cpu} processor sits at the centre of this configuration, with the installed drive handling local storage.')
    if category in ['Laptops','Tablets','All-in-One PCs']:
        screen=s.get('screen size','').replace(' inch','-inch')
        res=re.sub(r'\s*[x*×]\s*',' x ',s.get('screen resolution',''))
        panel=s.get('panel type','')
        refresh=s.get('refresh rate','')
        if screen:
            sentence=f'The {screen}'+(f' {panel}' if panel else '')+' screen'
            sentence+=f' has a resolution of {res}' if res else ' defines the viewing area of this configuration'
            if refresh:sentence+=f' and a {refresh} refresh rate'
            sentence+='.'
            if s.get('touchscreen')=='Yes':sentence+=' Touch input adds another way to navigate alongside the keyboard.'
            if s.get('aspect ratio'):sentence+=f' Its {s["aspect ratio"]} aspect ratio sets the shape of the workspace.'
            paras.append(sentence)
    if category=='Mini PCs':
        graphics=s.get('graphics','').split('(')[0].strip()
        if graphics:paras.append(f'Graphics are handled by {graphics}. The mini PC format lets you choose the separate monitor, keyboard and mouse that suit your workspace.')
        else:paras.append('The mini PC format leaves the display and input-device choices to your desk setup, rather than combining them with a built-in screen.')
    if row['Reference']=='211272':
        paras.append('The GeForce RTX 5070 Ti graphics configuration includes 12GB of dedicated graphics memory. A backlit keyboard with per-key RGB lighting and a numeric keypad completes the gaming-focused layout.')
    connections=[]
    if s.get('Wi-Fi'):connections.append(re.sub(r'Wi[ -]?Fi[ -]?\s*','Wi-Fi ',s['Wi-Fi'],flags=re.I))
    if s.get('Bluetooth'):connections.append('Bluetooth '+s['Bluetooth'])
    if connections:paras.append(join_words(connections)+' provide the listed wireless connections.' if len(connections)>1 else connections[0]+' is included for wireless networking.')
    if os:paras.append(f'{os} completes the software configuration.')
    if s.get('display unit')=='Yes':paras.append('This is a display-sale unit; review its condition and included accessories before ordering.')
    if s.get('clearance')=='Yes':paras.append('This version is offered as a clearance listing.')
    return '\n\n'.join(paras)

def metadata(row,index):
    s=facts(row);b=briefs[row['Reference']]
    cpu=cpu_name(s.get('processor','')).replace('Intel Core ','').replace('AMD ','')
    ram=capacity(s.get('ram',''));storage=capacity(s.get('storage capacity',''))
    category=row['Product Category']
    if row['Reference']=='399745':
        return 'Chuwi Hi10 Max Windows tablet with a 12.96-inch display, 12GB RAM and 512GB SSD. Explore the 2880 x 1920 screen and Intel Ultra 5 125U configuration.'
    if category in ['Mice','Keyboards','Laptop Bags','Power Adapters']:
        manual={
            '130354':'Identify the Chuwi MK-CWLMSE mouse for your computer setup. A Chuwi accessory listing with a clear model reference for matching your selected package.',
            '361642':'Add a Chuwi WS202 wireless mouse to your computer setup. Find the model reference and accessory details before choosing the right item for your desk.',
            '146462':'Find the Chuwi MK-CH10KB keyboard for a compatible computer setup. Review the accessory reference and selected package details before placing an order.',
            '113078':'Carry your laptop with the Chuwi MK-CNBBAG bag. Check the model reference and bag dimensions to choose a carrying accessory that suits your device.',
            '175509':'Find a Chuwi power adapter for the UBox range. Match your computer model, connector and required output rating when choosing a desktop power accessory.',
        }
        return manual[row['Reference']]
    bits=[cpu,ram+' RAM',storage+(' SSD' if s.get('storage type')=='SSD' else ' storage')]
    os=os_name(s.get('operating system',''))
    screen=s.get('screen size','').replace(' inch','-inch')
    type_name={'Laptops':'laptop','Tablets':'tablet','Mini PCs':'mini PC','All-in-One PCs':'all-in-one PC'}[category]
    start=f'Chuwi {b["model"]}'
    if index%3==0:text=f'{start} {type_name} with {join_words(bits)}.'
    elif index%3==1:text=f'Choose the {start}: {", ".join(bits)} in a'+(f' {screen}' if screen else ' compact')+f' {type_name}.'
    else:text=f'Explore the {start} {type_name}, pairing {cpu} with {ram} RAM and {storage}'+(' SSD storage.' if s.get('storage type')=='SSD' else ' storage.')
    if s.get('display unit')=='Yes':text+=' Display-sale unit.'
    elif s.get('clearance')=='Yes':text+=' Clearance configuration.'
    elif os and len(text+' '+os+'.')<=158:text+=' '+os+'.'
    if len(text)<125:
        for tail in [f' View the {screen} screen and configuration details.' if screen else ' Review the configuration and connection options.', ' Compare the product specifications.']:
            if len(text+tail)<=160:
                text+=tail
                break
    # Tighten editorial phrasing before trimming; never cut a fact or a word.
    text=text.replace('Explore the ','').replace('Choose the ','').replace('Intel Core Ultra ','Ultra ')
    if len(text)>165:
        text=text.replace(' SSD storage',' SSD').replace(' configuration','').replace(' with ',' - ',1)
    return text

content={}
for index,row in enumerate(ROWS):
    b=briefs[row['Reference']]
    content[row['Reference']]={'Meta Title fr':b['title'],'Meta Description fr':metadata(row,index),'Description':describe(row,index)}
assert len(content)==55
for field in ['Meta Title fr','Meta Description fr','Description']:
    values=[v[field] for v in content.values()]
    if len(set(values))!=55:
        print('Duplicate values:',[(key,v[field]) for key,v in content.items() if values.count(v[field])>1])
    assert len(set(values))==55,(field,'Duplicate content')
    assert all('yoho' not in value.lower() and 'free shipping' not in value.lower() for value in values)
    for row in ROWS:
        assert content[row['Reference']][field] != row[field]
(ROOT/'debug/chuwi_seo_content.json').write_text(json.dumps(content,ensure_ascii=False,indent=2),encoding='utf-8')
print('Prepared original SEO copy for',len(content),'products')
print('Title lengths:',min(len(v['Meta Title fr']) for v in content.values()),max(len(v['Meta Title fr']) for v in content.values()))
print('Meta description lengths:',min(len(v['Meta Description fr']) for v in content.values()),max(len(v['Meta Description fr']) for v in content.values()))
for key in ['478753','463396','211272','130354','175509']:
    print(key,json.dumps(content[key],ensure_ascii=True))
