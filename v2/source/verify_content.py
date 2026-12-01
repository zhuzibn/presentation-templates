"""Compare final and native round-trip files with generated content, read-only."""
from pathlib import Path
from zipfile import ZipFile
from hashlib import sha256
import json
import posixpath
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
NS = {'a':'http://schemas.openxmlformats.org/drawingml/2006/main',
      'p':'http://schemas.openxmlformats.org/presentationml/2006/main',
      'c':'http://schemas.openxmlformats.org/drawingml/2006/chart',
      'r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}


def snapshot(path):
    with ZipFile(path) as z:
        assert z.testzip() is None, path
        def xml(name): return etree.fromstring(z.read(name))
        def rels(name):
            folder, base=posixpath.split(name)
            rp=posixpath.join(folder,'_rels',base+'.rels')
            if rp not in z.namelist(): return {}
            return {r.get('Id'):(r.get('Type').rsplit('/',1)[-1],
                               posixpath.normpath(posixpath.join(folder,r.get('Target'))).lstrip('/'))
                    for r in xml(rp) if r.get('TargetMode')!='External'}
        def text(root): return root.xpath('.//a:t/text()',namespaces=NS)
        main=xml('ppt/presentation.xml');links=rels('ppt/presentation.xml')
        slides=[]
        for sid in main.xpath('./p:sldIdLst/p:sldId',namespaces=NS):
            name=links[sid.get('{'+NS['r']+'}id')][1];s=xml(name);sr=rels(name)
            rec={'text':text(s),'shapes':len(s.xpath('.//p:cNvPr',namespaces=NS))-1,
                 'tables':len(s.xpath('.//a:tbl',namespaces=NS)),'pictures':[],'charts':[],'notes':[]}
            for pic in s.xpath('.//p:pic',namespaces=NS):
                for rid in pic.xpath('.//a:blip/@r:embed',namespaces=NS):
                    rec['pictures'].append(sha256(z.read(sr[rid][1])).hexdigest())
            for ref in s.xpath('.//c:chart/@r:id',namespaces=NS):
                chart=xml(sr[ref][1]);series=[]
                for ser in chart.xpath('.//c:ser',namespaces=NS):
                    item={}
                    for tag in ['tx','cat','val','xVal','yVal']:
                        vals=ser.xpath('./c:'+tag+'//c:v/text()',namespaces=NS)
                        item[tag]=[round(float(v),12) if tag in ('val','xVal','yVal') else v for v in vals]
                    series.append(item)
                rec['charts'].append(series)
            for typ,target in sr.values():
                if typ=='notesSlide':
                    for body in xml(target).xpath('.//p:sp[p:nvSpPr/p:nvPr/p:ph[@type="body"]]',namespaces=NS):
                        rec['notes'].extend(text(body))
            slides.append(rec)
        # Also check the reusable layouts, including branding images and prompt text.
        layouts=[]
        for typ,target in links.values():
            if typ!='slideMaster':continue
            master=xml(target);mr=rels(target)
            for lid in master.xpath('./p:sldLayoutIdLst/p:sldLayoutId',namespaces=NS):
                ln=mr[lid.get('{'+NS['r']+'}id')][1];layout=xml(ln);lr=rels(ln)
                layouts.append({'text':text(layout),'pictures':[sha256(z.read(lr[rid][1])).hexdigest()
                    for rid in layout.xpath('.//p:pic//a:blip/@r:embed',namespaces=NS)]})
        return {'slides':slides,'layouts':layouts}


if __name__=='__main__':
    records=[]
    for source in sorted((ROOT/'intermediates').glob('*.pptx')):
        if source.name.startswith('~$'):
            continue
        expected=snapshot(source)
        count=16 if source.stem.startswith('Research') else 14
        assert len(expected['slides'])==count and len(expected['layouts'])==12
        for ext in ['pptx','potx']:
            final=ROOT/'artifacts'/f'{source.stem}.{ext}'
            actual=snapshot(final)
            if actual!=expected:
                (ROOT/'source/content_mismatch.json').write_text(json.dumps({'expected':expected,'actual':actual},ensure_ascii=False,indent=2))
                raise AssertionError(f'Content changed: {final}')
            roundtrip=ROOT/'roundtrip'/f'{source.stem}{ext}_roundtrip.pptx'
            assert snapshot(roundtrip)==expected, f'Round-trip content changed: {roundtrip}'
            with ZipFile(final) as z:
                ct=z.read('[Content_Types].xml')
                required=b'presentationml.template.main+xml' if ext=='potx' else b'presentationml.presentation.main+xml'
                assert required in ct
                app=etree.fromstring(z.read('docProps/app.xml'))
                identity=app.xpath('string(*[local-name()="Application"])')
                assert identity=='Microsoft Office PowerPoint',identity
            records.append({'file':final.name,'slides':count,'layouts':12,
                            'editable_charts':sum(len(s['charts']) for s in actual['slides']),
                            'tables':sum(s['tables'] for s in actual['slides']),
                            'text_notes_chart_data_tables_and_pictures_preserved':True,
                            'roundtrip_content_preserved':True,'sha256':sha256(final.read_bytes()).hexdigest()})
    assert len(records)==12
    (ROOT/'source/content_validation.json').write_text(json.dumps(records,indent=2))
    print('PASS: all 12 final files and 12 native round-trip files preserve slide/layout text, notes, chart data, table text and pictures.')
