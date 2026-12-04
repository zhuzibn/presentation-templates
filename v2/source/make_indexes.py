"""Contact sheets from Microsoft PowerPoint-rendered PNGs; no slide modification."""
from pathlib import Path
from PIL import Image, ImageDraw

ROOT=Path(__file__).resolve().parents[1]
for name in ['Research_Blue_CN','Research_Blue_EN','Management_Blue_CN']:
    folder=ROOT/'artifacts/render'/name
    files=sorted(folder.glob('*.png'))
    rows=(len(files)+2)//3
    canvas=Image.new('RGB',(1500,rows*302),'#E8ECEC')
    draw=ImageDraw.Draw(canvas)
    for i,file in enumerate(files):
        im=Image.open(file); im.thumbnail((480,270))
        x=(i%3)*500+10; y=(i//3)*302+25
        canvas.paste(im,(x,y))
        draw.text((x,y-19),f'{folder.name} / {i+1:02}',fill='#242D34')
    canvas.save(ROOT/'artifacts/previews'/f'{folder.name}_index.jpg',quality=92)
print('Created slide and layout indexes from native renders.')
