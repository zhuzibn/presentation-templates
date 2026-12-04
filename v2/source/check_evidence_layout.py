"""Exercise the added layout's actual text and picture placeholders on copies."""
from pathlib import Path
from PIL import Image
from pptx import Presentation

ROOT=Path(__file__).resolve().parents[1]
for kind,languages in [('Research_Blue',['CN','EN']),('Management_Blue',['CN'])]:
    for lang in languages:
        name=f'{kind}_{lang}';cn=lang=='CN'
        p=Presentation(ROOT/'intermediates'/f'{name}.pptx')
        assert len(p.slide_layouts)==12
        s=p.slides.add_slide(p.slide_layouts[11])
        values={0:'版式复用检查' if cn else 'Layout reuse check',
                20:'本页需要回答的核心问题' if cn else 'The question or objective addressed here',
                21:'说明方法、创新或改进举措' if cn else 'Describe the method, innovation or action',
                40:'（a）主要证据' if cn else '(a) Main evidence',
                41:'（b）机制或验证' if cn else '(b) Mechanism or validation',
                50:'200 nm',51:'数值与适用条件' if cn else 'Metric and applicable conditions',
                30:'版式测试用图，不作为新增结果' if cn else 'Layout test only; no new scientific result'}
        for ph in list(s.placeholders):
            idx=ph.placeholder_format.idx
            if idx in (10,11):
                path=ROOT/'source/assets'/('fegd_switching.png' if idx==10 else 'soliton_mechanism.png')
                x,y,w,h=ph.left,ph.top,ph.width,ph.height
                with Image.open(path) as im: iw,ih=im.size
                pic=ph.insert_picture(str(path))
                scale=min(w/iw,h/ih);nw,nh=int(iw*scale),int(ih*scale)
                pic.left=x+(w-nw)//2;pic.top=y+(h-nh)//2;pic.width=nw;pic.height=nh
                pic.crop_left=pic.crop_right=pic.crop_top=pic.crop_bottom=0
            elif idx in values: ph.text=values[idx]
        assert {ph.placeholder_format.idx for ph in s.placeholders}==set(values)|{10,11}
        out=ROOT/'roundtrip'/f'{name}_layout12.pptx';p.save(out)
        assert len(Presentation(out).slides)==(17 if kind.startswith('Research') else 15)
        print('PASS text and picture insertion:',name)
