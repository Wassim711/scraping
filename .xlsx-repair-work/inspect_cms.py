import json,io
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
from urllib.request import Request,urlopen
from PIL import Image,ImageDraw
base=Path(__file__).parent
urls=sum(json.loads((base/'cms-urls.json').read_text()),[])
canvas=Image.new('RGB',(1050,800),'white')
def inspect(u):
    try:
        with urlopen(Request(u,headers={'User-Agent':'Mozilla/5.0'}),timeout=15) as r:
            im=Image.open(io.BytesIO(r.read())).convert('RGB')
        im.thumbnail((340,177))
        return im
    except Exception as e:
        print(str(e))
with ThreadPoolExecutor(4) as ex:
    for i,im in enumerate(ex.map(inspect,urls)):
        x,y=i%3*350,i//3*200
        if im: canvas.paste(im,(x,y+20))
        ImageDraw.Draw(canvas).text((x,y),str(i+1),fill='black')
canvas.save(base/'cms-inspect.jpg')
