"""v2.2: COSMAL research and restrained red/blue management templates."""
from pathlib import Path
from copy import deepcopy
import json
import math
import uuid

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.parts.slide import SlideLayoutPart
from pptx.shapes.shapetree import SlideShapes
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
ASSETS = ROOT / 'source/assets'
W, H = 13.333333, 7.5
C = dict(ink='222222', muted='595959', red='CC0000', report='B00000',
         blue='0072B2', orange='D55E00', green='009E73', purple='CC79A7',
         pale='F4F5F6', line='D7DADD', white='FFFFFF', gray='777777')
SERIES = ['blue', 'orange', 'green', 'purple']


class Deck:
    def __init__(self, kind, lang, blue_theme=False):
        self.kind, self.lang = kind, lang
        self.blue_theme = blue_theme
        self.report_color = '092E77' if blue_theme else C['report']
        self.name = f'{kind}{"_Blue" if blue_theme else ""}_{lang}'
        self.cn = lang == 'CN'
        self.research = kind == 'Research'
        self.font = 'Microsoft YaHei' if self.cn else 'Calibri'
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.titles = []
        cp = self.prs.core_properties
        cp.title = f'{kind} template | {lang} | v2.1 QB edition'
        if not self.research:
            cp.title = f'Management template | {lang} | v2.2 {"blue" if blue_theme else "red"}'
        cp.author = 'ShanghaiTech / COSMAL'
        cp.subject = 'Editable template; bracketed content and labelled sample data must be replaced.'
        self.theme()
        self.master()
        self.layouts()

    def tr(self, cn, en):
        return cn if self.cn else en

    def col(self, key):
        return RGBColor.from_string(self.report_color if key == 'report' else C.get(key, key))

    def theme(self):
        m = self.prs.slide_master
        part = next(r.target_part for r in m.part.rels.values() if r.reltype.endswith('/theme'))
        root = etree.fromstring(part.blob)
        ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
        colors = dict(dk1=C['ink'], lt1=C['white'], dk2=C['muted'], lt2=C['pale'],
                      accent1=C['red'] if self.research else self.report_color, accent2=C['blue'],
                      accent3=C['orange'], accent4=C['green'], accent5=C['purple'], accent6=C['gray'],
                      hlink=C['blue'], folHlink=C['purple'])
        for key, value in colors.items():
            e = root.find('.//a:clrScheme/a:'+key, ns)
            for child in list(e): e.remove(child)
            etree.SubElement(e, qn('a:srgbClr'), val=value)
        for tag in ['majorFont', 'minorFont']:
            root.find('.//a:'+tag+'/a:latin', ns).set('typeface', self.font)
            root.find('.//a:'+tag+'/a:ea', ns).set('typeface', 'Microsoft YaHei')
        for e in root.findall('.//a:font[@script="Hans"]', ns): e.set('typeface', 'Microsoft YaHei')
        part._blob = etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)

    def text(self, s, content, x, y, w, h, size=22, color='ink', bold=False, align=PP_ALIGN.LEFT):
        sh = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = sh.text_frame
        tf.clear(); tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.TOP
        for i, line in enumerate(str(content).split('\n')):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = line; p.alignment = align; p.line_spacing = 1.12
            p.space_after = Pt(6); p.space_before = Pt(0)
            pp = p._p.get_or_add_pPr(); pp.append(OxmlElement('a:buNone'))
            for r in p.runs:
                r.font.name = self.font; r.font.size = Pt(size); r.font.bold = bold
                r.font.color.rgb = self.col(color)
                rp = r._r.get_or_add_rPr(); rp.set('lang', 'zh-CN' if self.cn else 'en-US')
                ea = OxmlElement('a:ea'); ea.set('typeface', 'Microsoft YaHei'); rp.append(ea)
        return sh

    def rect(self, s, x, y, w, h, fill='pale', stroke=None, shape=MSO_SHAPE.RECTANGLE):
        sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        if fill: sh.fill.solid(); sh.fill.fore_color.rgb = self.col(fill)
        else: sh.fill.background()
        if stroke: sh.line.color.rgb = self.col(stroke); sh.line.width = Pt(.8)
        else: sh.line.fill.background()
        sh._element.spPr.append(OxmlElement('a:effectLst'))
        for e in sh._element.xpath('./p:style/a:effectRef'): e.set('idx', '0')
        return sh

    def line(self, s, x1, y1, x2, y2, color='line', width=1):
        sh = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        sh.line.color.rgb = self.col(color); sh.line.width = Pt(width)
        sh._element.spPr.append(OxmlElement('a:effectLst'))
        for e in sh._element.xpath('./p:style/a:effectRef'): e.set('idx', '0')
        return sh

    def picture(self, s, name, x, y, w, h):
        path = ASSETS / name
        with Image.open(path) as im: iw, ih = im.size
        scale = min(w/iw, h/ih)
        pw, ph = iw*scale, ih*scale
        return s.shapes.add_picture(str(path), Inches(x+(w-pw)/2), Inches(y+(h-ph)/2), Inches(pw), Inches(ph))

    def ph(self, s, content, box, idx, typ='body', size=22, color='ink', bold=False):
        sh = self.text(s, content, *box, size, color, bold)
        # New slides inherit paragraph defaults, not the sample text's run format.
        # Keep typed replacement text at the intended size/color without master bullets.
        p=sh.text_frame.paragraphs[0]
        default=deepcopy(p._p.get_or_add_pPr());default.tag=qn('a:lvl1pPr')
        default.set('marL','0');default.set('indent','0')
        if p.runs:
            rpr=deepcopy(p.runs[0]._r.get_or_add_rPr());rpr.tag=qn('a:defRPr')
            default.append(rpr)
        sh._element.txBody.find(qn('a:lstStyle')).append(default)
        sh.name = f'{typ} {idx}'
        c = sh._element.nvSpPr.cNvSpPr; c.attrib.pop('txBox', None)
        lock = OxmlElement('a:spLocks'); lock.set('noGrp', '1'); c.append(lock)
        e = OxmlElement('p:ph'); e.set('type', typ); e.set('idx', str(idx))
        sh._element.nvSpPr.nvPr.append(e)
        return sh

    def slot(self, s, box, idx=10):
        prompt=self.tr('插入研究图 / 照片' if self.research else '插入图表 / 照片', 'Insert figure / image')
        sh = self.ph(s, prompt, box, idx, 'pic', 18, 'muted')
        sh.fill.solid(); sh.fill.fore_color.rgb = self.col('pale')
        sh.line.color.rgb = self.col('line'); sh.line.width = Pt(.75)
        sh.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in sh.text_frame.paragraphs: p.alignment = PP_ALIGN.CENTER
        return sh

    def master(self):
        m = self.prs.slide_master
        m.__dict__['shapes'] = SlideShapes(m._element.spTree, m)
        for sh in list(m.shapes): m._element.spTree.remove(sh._element)
        m.shapes._cached_max_shape_id = 1
        m.background.fill.solid(); m.background.fill.fore_color.rgb = self.col('white')
        self.text(m, 'COSMAL | ShanghaiTech University' if self.research else self.tr('上海科技大学  ·  部门 / 机构汇报', 'ShanghaiTech University  |  Institutional report'),
                  .55, 7.14, 10.8, .20, 10, 'muted')
        num = self.text(m, '', 12.1, 7.11, .65, .24, 11, 'muted', align=PP_ALIGN.RIGHT)
        fld = OxmlElement('a:fld'); fld.set('id', '{'+str(uuid.uuid4()).upper()+'}'); fld.set('type','slidenum')
        rp = OxmlElement('a:rPr'); rp.set('sz','1100'); fld.append(rp)
        v = OxmlElement('a:t'); v.text = '1'; fld.append(v); num.text_frame.paragraphs[0]._p.append(fld)

    def header(self, layout, cover=False):
        if self.research:
            band = self.rect(layout, 0, 0, 8.90, .86, 'red')
            sp = band._element.spPr
            for e in list(sp):
                if e.tag in (qn('a:solidFill'), qn('a:gradFill')): sp.remove(e)
            grad = OxmlElement('a:gradFill'); grad.set('rotWithShape','1')
            gs = OxmlElement('a:gsLst')
            for pos, color in [('0','CC0000'),('81000','CC0000'),('100000','FF9F9F')]:
                g = OxmlElement('a:gs'); g.set('pos',pos)
                c = OxmlElement('a:srgbClr'); c.set('val',color); g.append(c); gs.append(g)
            grad.append(gs); lin=OxmlElement('a:lin');lin.set('ang','0');lin.set('scaled','1');grad.append(lin)
            sp.insert(2,grad)
            self.picture(layout, 'cosmal.png', 9.03, .07, 1.72, .70)
            self.picture(layout, 'shanghaitech.png', 10.97, .12, 2.12, .61)
        elif cover:
            self.picture(layout, 'shanghaitech.png', 10.35, .38, 2.40, .68)
            self.rect(layout, 0, 1.24, W, .10, 'pale')
            self.rect(layout, 0, 1.65, W, 2.85, 'report')
        else:
            # The supplied annual report uses a pale gray full-width separator.
            self.rect(layout, 0, 1.04, W, .12, 'pale')
            self.picture(layout, 'shanghaitech.png', 10.76, .22, 2.03, .58)

    def title(self, s, value):
        box = (.32,.15,8.13,.56) if self.research else (.55,.22,9.7,.67)
        return self.ph(s, value, box, 0, 'title', 29 if self.research else 30,
                       'white' if self.research else 'report', True)

    def layouts(self):
        names = [self.tr('封面','Cover'), self.tr('章节','Section'), self.tr('标题与自由内容','Title / free content'),
                 self.tr('整页研究图','Large figure'),self.tr('研究图与结论','Figure / findings'),
                 self.tr('双图对照','Two figures'),self.tr('四图组合','Four figures'),self.tr('三栏','Three columns'),
                 self.tr('表格','Table'),self.tr('两栏','Two columns'),self.tr('空白','Blank')]
        for i, layout in enumerate(self.prs.slide_layouts):
            layout.__dict__['shapes'] = SlideShapes(layout._element.spTree, layout)
            for sh in list(layout.shapes): layout._element.spTree.remove(sh._element)
            layout.shapes._cached_max_shape_id = 1
            layout._element.cSld.set('name', f'{i+1:02d} | {names[i]}')
            layout._element.set('type', 'blank' if i==10 else 'cust'); layout._element.set('preserve','1')
            if i == 10: continue
            self.header(layout, cover=(i==0))
            if i == 0 and not self.research:
                self.ph(layout,self.tr('年度工作报告','Annual report'),(.8,2.40,11.7,1.0),0,'title',42,'white',True)
            else: self.title(layout,self.tr('填写本页标题','Slide title'))
            if i==0:
                self.ph(layout,self.tr('汇报人 / 单位 / 日期','Presenter / affiliation / date'),(.9,5.15,11.5,1.1),1,'subTitle',24)
                continue
            if i==1:
                self.ph(layout,self.tr('章节主题','Section title'),(1.05,2.75,11.2,1.2),1,'body',40,'ink',True)
                continue
            pics={3:[(.55,1.50,12.2,4.92)],4:[(.55,1.50,7.6,4.92)],
                  5:[(.55,1.85,5.87,4.6),(6.88,1.85,5.87,4.6)],
                  6:[(.55,1.68,5.87,2.25),(6.88,1.68,5.87,2.25),(.55,4.23,5.87,2.25),(6.88,4.23,5.87,2.25)]}
            for j, box in enumerate(pics.get(i,[])):self.slot(layout,box,10+j)
            if i==4:self.ph(layout,self.tr('观察\n\n解释\n\n适用条件','Observation\n\nInterpretation\n\nConditions'),(8.65,1.70,4.05,4.9),20)
            if i==7:
                for j in range(3):self.ph(layout,self.tr('栏目标题\n\n填写内容','Column title\n\nAdd content'),(.55+4.2*j,1.65,3.8,4.9),20+j)
            if i==9:
                for j in range(2):self.ph(layout,self.tr('栏目标题\n\n填写内容','Column title\n\nAdd content'),(.55+6.33*j,1.65,5.87,4.9),20+j)
            if i==8:self.ph(layout,self.tr('插入表格','Insert table'),(.55,1.55,12.2,4.9),20,'tbl')
            if i in (3,4,5,6,8):self.ph(layout,self.tr('图注 / 来源 / 关键条件','Caption / source / conditions'),(.55,6.62,12.2,.3),30,'body',12,'muted')
        self.evidence_layout()

    def evidence_layout(self):
        # Add one layout without replacing any of the original eleven.
        master=self.prs.slide_master
        element=deepcopy(self.prs.slide_layouts[10]._element)
        part=SlideLayoutPart(self.prs.part.package.next_partname('/ppt/slideLayouts/slideLayout%d.xml'),
                            CT.PML_SLIDE_LAYOUT,self.prs.part.package,element)
        part.relate_to(master.part,RT.SLIDE_MASTER)
        rid=master.part.relate_to(part,RT.SLIDE_LAYOUT)
        entries=master._element.sldLayoutIdLst
        entry=OxmlElement('p:sldLayoutId')
        entry.set('id',str(max(int(e.get('id')) for e in entries)+1))
        entry.set(qn('r:id'),rid);entries.append(entry)
        layout=part.slide_layout
        layout.__dict__['shapes']=SlideShapes(element.spTree,layout)
        layout.shapes._cached_max_shape_id=1
        element.set('type','cust');element.set('preserve','1')
        element.cSld.set('name','12 | '+self.tr('问题、创新与证据' if self.research else '目标、行动与成效',
                                              'Question / innovation / evidence' if self.research else 'Objective / action / evidence'))
        self.header(layout)
        self.title(layout,self.tr('成果标题','Result title'))
        self.evidence_rows(layout,self.tr('填写核心问题' if self.research else '填写工作目标',
                                          'State the question' if self.research else 'State the objective'),
                           self.tr('填写创新方法' if self.research else '填写改进举措',
                                   'State the innovation' if self.research else 'State the action'))
        panel_y=2.32 if self.research else 2.52
        picture_y=2.79 if self.research else 2.97
        picture_h=3.30 if self.research else 3.12
        for j,x in enumerate([.55,6.88]):
            self.ph(layout,self.tr('证据与条件','Evidence and conditions'),(x,panel_y,5.87,.38),40+j,'body',19,'blue' if self.research else 'ink',True)
            self.slot(layout,(x,picture_y,5.87,picture_h),10+j)
        self.result_band(layout,self.tr('[数值]','[Value]'),self.tr('[指标与适用条件]','[Metric and conditions]'))
        self.ph(layout,self.tr('来源 / 数据口径','Source / reporting basis'),(.55,6.80,12.2,.26),30,'body',11,'muted')

    def evidence_rows(self,s,question,approach):
        y=1.12 if self.research else 1.38
        labels=[self.tr('科学问题','Question') if self.research else self.tr('工作目标','Objective'),
                self.tr('创新点','Innovation') if self.research else self.tr('改进举措','Action')]
        for i,(label,value) in enumerate(zip(labels,[question,approach])):
            yy=y+i*(.62 if self.research else .56)
            color = ('red' if i==0 else 'blue') if self.research else 'ink'
            self.text(s,label,.55,yy,1.40,.43,21,color,True)
            self.ph(s,value,(2.03,yy,10.70,.45),20+i,'body',23 if i==0 else 21,'ink',i==0)

    def result_band(self,s,value,description):
        self.rect(s,.55,6.25,12.20,.45,'pale')
        self.text(s,self.tr('关键结果','Key result'),.76,6.32,1.40,.32,18,'red' if self.research else 'ink',True)
        self.ph(s,value,(2.25,6.25,1.72,.44),50,'body',27,'red' if self.research else 'report',True)
        self.ph(s,description,(4.18,6.31,8.22,.39),51,'body',22,'ink',True)

    def slide(self, title, layout=2, note=''):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[layout])
        for sh in list(s.shapes):s.shapes._spTree.remove(sh._element)
        if not(layout==0 and not self.research):self.title(s,title)
        self.titles.append(title)
        s.notes_slide.notes_text_frame.text = note or self.tr(
            '模板示例：方括号是待填写内容；示例数据是虚构数据，不能当作真实研究或管理结果。复制页面保留图表组件，或从“新建幻灯片”选择命名版式。图表可右键编辑数据，图片可右键更改图片。',
            'Template example. Replace bracketed content. Labelled example values are synthetic, not research or institutional results. Duplicate this slide to keep components, or select a named layout under New Slide. Charts support Edit Data; pictures support Change Picture.')
        return s

    def foot(self,s,content=None):
        self.text(s,content or self.tr('来源：[文献 / 数据文件]    条件：[样本、单位、参数范围]',
                                    'Source: [reference / data file]    Conditions: [sample, units, parameter range]'),.55,6.74,12.1,.27,11,'muted')

    def claim(self,s,cn,en,y=6.10):
        self.rect(s,.55,y,12.2,.47,'pale')
        self.text(s,self.tr(cn,en),.75,y+.08,11.8,.31,17,'ink',True)

    def table(self,s,headers,rows,x=.55,y=1.65,widths=None,rowh=.72,size=18):
        widths=widths or [12.2/len(headers)]*len(headers)
        tab=s.shapes.add_table(len(rows)+1,len(headers),Inches(x),Inches(y),Inches(sum(widths)),Inches(rowh*(len(rows)+1))).table
        for j,w in enumerate(widths):tab.columns[j].width=Inches(w)
        for i,row in enumerate([headers]+rows):
            tab.rows[i].height=Inches(rowh)
            for j,value in enumerate(row):
                c=tab.cell(i,j);value=str(value)
                if self.cn:value=value.replace('[value]','[数值]').replace('[unit]','[单位]')
                c.text=value;c.margin_left=c.margin_right=Inches(.14)
                c.margin_top=c.margin_bottom=Inches(.10);c.vertical_anchor=MSO_ANCHOR.MIDDLE
                c.fill.solid();c.fill.fore_color.rgb=self.col('red' if self.research and i==0 else 'report' if i==0 else 'pale' if i%2 else 'white')
                for p in c.text_frame.paragraphs:
                    p.space_after=Pt(0);p.line_spacing=1.05
                    for r in p.runs:
                        r.font.name=self.font;r.font.size=Pt(size);r.font.bold=i==0;r.font.color.rgb=self.col('white' if i==0 else 'ink')
                        ea=OxmlElement('a:ea');ea.set('typeface','Microsoft YaHei');r._r.get_or_add_rPr().append(ea)
                tc=c._tc.get_or_add_tcPr()
                for tag in ['a:lnL','a:lnR','a:lnT','a:lnB']:
                    e=OxmlElement(tag);e.set('w','5000');f=OxmlElement('a:solidFill');cl=OxmlElement('a:srgbClr');cl.set('val','FFFFFF');f.append(cl);e.append(f);tc.append(e)
        return tab

    def chart(self,s,data,typ,box,xt='',yt='',limits=None):
        x,y,w,h=box
        c=s.shapes.add_chart(typ,Inches(x),Inches(y),Inches(w),Inches(h),data).chart
        c.font.name=self.font;c.font.size=Pt(15)
        c.has_legend=len(data)>1
        if c.has_legend:
            c.legend.position=XL_LEGEND_POSITION.BOTTOM;c.legend.include_in_layout=False
            c.legend.font.name=self.font;c.legend.font.size=Pt(14)
        for i,series in enumerate(c.series):
            color=self.col(SERIES[i%4]);series.format.line.color.rgb=color;series.format.line.width=Pt(2.1)
            series.format.fill.solid();series.format.fill.fore_color.rgb=color
            if typ in (XL_CHART_TYPE.XY_SCATTER_LINES,XL_CHART_TYPE.LINE_MARKERS):
                series.marker.style=[XL_MARKER_STYLE.CIRCLE,XL_MARKER_STYLE.SQUARE,XL_MARKER_STYLE.TRIANGLE,XL_MARKER_STYLE.DIAMOND][i%4]
                series.marker.size=6;series.marker.format.fill.solid();series.marker.format.fill.fore_color.rgb=self.col('white')
                series.marker.format.line.color.rgb=color
                if i==1:series.format.line.dash_style=MSO_LINE_DASH_STYLE.DASH
        for ax,title in [(c.category_axis,xt),(c.value_axis,yt)]:
            ax.tick_labels.font.name=self.font;ax.tick_labels.font.size=Pt(14);ax.tick_labels.font.color.rgb=self.col('ink')
            ax.format.line.color.rgb=self.col('muted');ax.format.line.width=Pt(.8)
            ax.major_tick_mark=XL_TICK_MARK.OUTSIDE;ax.minor_tick_mark=XL_TICK_MARK.NONE
            if title:
                ax.has_title=True;ax.axis_title.text_frame.text=title
                for p in ax.axis_title.text_frame.paragraphs:
                    for r in p.runs:r.font.name=self.font;r.font.size=Pt(15);r.font.color.rgb=self.col('ink')
        c.value_axis.has_major_gridlines=True
        c.value_axis.major_gridlines.format.line.color.rgb=self.col('line');c.value_axis.major_gridlines.format.line.width=Pt(.5)
        if typ==XL_CHART_TYPE.XY_SCATTER_LINES:
            c.category_axis.minimum_scale=0;c.category_axis.maximum_scale=8;c.category_axis.major_unit=2
        if limits:c.value_axis.minimum_scale,c.value_axis.maximum_scale=limits
        if typ==XL_CHART_TYPE.COLUMN_CLUSTERED:c.plots[0].gap_width=90
        ids={}
        for e in c._chartSpace.xpath('.//c:axId'):ids.setdefault(e.get('val'),str(len(ids)+1))
        for e in c._chartSpace.xpath('.//c:axId | .//c:crossAx'):e.set('val',ids[e.get('val')])
        return c

    def curve(self,s,box,variant=0):
        data=XyChartData()
        for j,name in enumerate([self.tr('条件 A','Condition A'),self.tr('条件 B','Condition B')]):
            ser=data.add_series(name)
            for i in range(17):
                x=i*.5
                yy=(math.tanh((x-3.3-j*.7)*(1.2-variant*.25))+1)/2
                ser.add_data_point(x,yy)
        return self.chart(s,data,XL_CHART_TYPE.XY_SCATTER_LINES,box,self.tr('驱动量（归一化）','Drive (normalized)'),self.tr('响应（归一化）','Response (normalized)'),(0,1.1))

    def save(self):
        path=ROOT/'intermediates'/f'{self.name}.pptx';self.prs.save(path)
        return dict(file=path.name,slides=self.titles,layouts=[l.name for l in self.prs.slide_layouts])


def evidence_example(t,worked=False):
    L=t.tr
    title=L('代表成果：磁孤子诱导超厚翻转','Featured result: soliton-driven switching') if worked else L('[成果标题：写出核心贡献]','[Result title: state the contribution]')
    note=('Worked example from the user-supplied QB-.pptx slides 8–9. Both scientific images '
          'were extracted unchanged from slide 9 and fitted without cropping. Scientific claims '
          'are retained from the supplied presentation, not independently revalidated here. '
          'Native text and the result band are editable; figures remain original bitmap images. '
          'Original Chinese annotations inside the figures are retained in both language variants. '
          'Duplicate the adjacent generic evidence example for a different project.') if worked else ''
    s=t.slide(title,11,note)
    t.evidence_rows(s,L('如何利用自旋轨道力矩实现超厚翻转？','How can spin-orbit torque reverse a thick film?') if worked else
                   L('[本页要回答的科学问题]','[The scientific question addressed on this slide]'),
                   L('建立三维原子尺度模型，揭示沿厚度方向的磁孤子',
                     'A 3D atomistic model reveals a soliton along the thickness') if worked else
                   L('[本工作采用的方法或关键创新]','[The method or innovation introduced in this work]'))
    labels=[L('（a）厚度依赖的翻转证据','(a) Thickness-dependent switching'),
            L('（b）磁孤子成核与传播机制','(b) Soliton nucleation and propagation')] if worked else [
            L('（a）[结果与对照条件]','(a) [Result and control condition]'),
            L('（b）[机制与独立验证]','(b) [Mechanism and independent test]')]
    for i,x in enumerate([.55,6.88]):
        t.ph(s,labels[i],(x,2.32,5.87,.38),40+i,'body',19,'blue',True)
        if worked:t.picture(s,['fegd_switching.png','soliton_mechanism.png'][i],x,2.79,5.87,3.30)
        else:t.slot(s,(x,2.79,5.87,3.30),10+i)
    t.result_band(s,'200 nm' if worked else L('[数值]','[Value]'),
                  L('FeGd 亚铁磁薄膜的超厚反转','Thick-film reversal in ferrimagnetic FeGd') if worked else
                  L('[关键指标、比较基线与适用条件]','[Key metric, comparison baseline and conditions]'))
    t.ph(s,'Xu, Zhu* et al., Phys. Rev. Lett. 135, 126703 (2025)' if worked else
         L('来源：[文献 / 数据]    条件：[样本、单位、适用范围]',
           'Source: [reference / data]    Conditions: [sample, units, scope]'),
         (.55,6.80,12.2,.26),30,'body',11,'muted')


def research(t):
    L=t.tr
    s=t.slide(L('[研究汇报标题]','[Research presentation title]'),0)
    t.text(s,L('[一句话说明研究主题与贡献]','[One sentence describing the research contribution]'),.8,1.55,11.7,.85,32,'ink',True,PP_ALIGN.CENTER)
    t.text(s,L('[汇报人]  ·  [合作者 / 导师]','[Presenter]  ·  [Collaborators / supervisor]'),1,2.65,11.3,.48,23,align=PP_ALIGN.CENTER)
    t.text(s,L('上海科技大学  ·  计算自旋电子实验室','ShanghaiTech University  ·  COSMAL'),1,3.20,11.3,.42,21,align=PP_ALIGN.CENTER)
    t.picture(s,'campus.jpg',.65,4.0,5.3,2.75)
    t.picture(s,'cosmal.png',7.0,4.35,5.3,2.15)
    t.text(s,L('[会议 / 场合]  ·  [日期]','[Meeting / occasion]  ·  [Date]'),6.8,6.36,5.7,.38,18,'muted',align=PP_ALIGN.CENTER)

    s=t.slide(L('汇报提纲','Contents'))
    for i,(cn,en,subcn,suben) in enumerate([
        ('研究背景与问题','Background & question','为什么需要这项研究','Why this question matters'),
        ('研究方法与创新点','Approach & innovation','如何回答问题、有哪些新方法','How the approach answers the question'),
        ('主要结果与证据','Results & evidence','对照、机制与定量结论','Controls, mechanisms and quantitative findings'),
        ('总结与下一步','Conclusions & outlook','贡献、边界与待解决问题','Contributions, limits and open questions')]):
        y=1.60+i*1.18
        t.text(s,f'{i+1:02}',1.15,y,.75,.62,32,'red',True)
        t.text(s,L(cn,en),2.25,y+.02,8.9,.55,27,'ink',True)
        t.text(s,L(subcn,suben),2.27,y+.64,9,.36,18,'muted')

    s=t.slide(L('研究框架与研究方向','Research framework'))
    for x,y,name,cn,en in [(.7,1.55,'macro.png','宏自旋','Macrospin'),(4.9,1.55,'micro.png','微磁学','Micromagnetics'),
                           (.7,4.05,'atomistic.png','原子自旋动力学','Atomistic spin dynamics'),(4.9,4.05,'compact.png','紧凑模型','Compact model')]:
        t.text(s,L(cn,en),x,y,3.8,.45,22,'blue',True,PP_ALIGN.CENTER)
        t.picture(s,name,x+.1,y+.53,3.6,1.65)
    t.line(s,4.68,1.6,4.68,6.45);t.line(s,.7,3.88,8.7,3.88)
    t.rect(s,8.98,3.38,.65,.37,'blue',shape=MSO_SHAPE.RIGHT_ARROW)
    t.text(s,L('研究问题','Research question'),9.95,2.25,2.7,.47,24,'red',True)
    t.text(s,L('[关键物理机制]\n\n[器件性能]\n\n[应用场景]','[Physical mechanism]\n\n[Device performance]\n\n[Application]'),9.95,3.05,2.7,2.65,21)
    t.foot(s,L('研究方向示意图沿用所供 COSMAL 演示文稿；根据实际课题替换。','Illustrations retained from the supplied COSMAL deck; replace for the specific project.'))

    s=t.slide(L('研究背景与核心问题','Background & research question'),4)
    t.slot(s,(.65,1.60,7.2,3.95))
    t.text(s,L('已有认识','Established understanding'),8.45,1.65,4.15,.43,23,'blue',True)
    t.text(s,L('[已有结果与关键文献]','[Established result and key reference]'),8.45,2.22,4.15,.85,21)
    t.text(s,L('尚未解决的问题','Unresolved question'),8.45,3.43,4.15,.43,23,'red',True)
    t.text(s,L('[缺失的机制或证据]\n[本研究的切入点]','[Missing mechanism or evidence]\n[How this study addresses it]'),8.45,4.02,4.15,1.25,21)
    t.claim(s,'核心问题：[填写一个清晰、可检验的问题]','Research question: [state one clear, testable question]')
    t.foot(s)

    s=t.slide(L('模型、方法与关键参数','Model, method & parameters'))
    for i,(a,b) in enumerate([(L('输入 / 样品','Input / sample'),L('[结构与初态]','[Structure / initial state]')),
                               (L('实验 / 计算','Experiment / model'),L('[控制变量与方法]','[Controls / method]')),
                               (L('验证与输出','Validation / output'),L('[基准与观测量]','[Benchmark / observable]'))]):
        x=.65+4.25*i;t.rect(s,x,1.65,3.55,.64,'blue' if i<2 else 'orange')
        t.text(s,a,x+.18,1.78,3.2,.38,22,'white',True,PP_ALIGN.CENTER)
        t.text(s,b,x+.1,2.56,3.35,.85,20,align=PP_ALIGN.CENTER)
        if i<2:t.rect(s,x+3.70,1.86,.4,.25,'muted',shape=MSO_SHAPE.RIGHT_ARROW)
    t.table(s,[L('参数 / 符号','Parameter / symbol'),L('数值 / 范围','Value / range'),L('单位','Unit'),L('依据 / 假设','Source / assumption')],
            [['[p₁]','[value]','[unit]',L('[文献 / 实测]','[Reference / measurement]')],
             ['[p₂]','[value]','[unit]',L('[边界条件]','[Boundary condition]')],
             ['[p₃]','[value]','[unit]',L('[敏感性范围]','[Sensitivity range]')]],y=3.53,widths=[3.0,3.1,1.35,4.75],rowh=.62,size=17)
    t.foot(s,L('方程建议使用 PowerPoint“插入 → 公式”；定义变量、单位与适用条件。','Use Insert > Equation for editable mathematics; define symbols, units and assumptions.'))

    s=t.slide(L('主要结果：问题、证据与结论','Main result: question, evidence & outcome'),4)
    t.evidence_rows(s,L('[本页要回答的科学问题]','[The scientific question addressed here]'),
                   L('[用于验证问题的方法或关键创新]','[The method or innovation used to test it]'))
    t.text(s,L('示例曲线 · 请替换数据','ILLUSTRATIVE CURVES · REPLACE DATA'),.7,2.36,7.5,.26,11,'muted')
    t.curve(s,(.55,2.75,7.5,3.35))
    for y,cn,en,detailcn,detailen in [(2.81,'结果证据','Evidence','[定量描述趋势、对照与误差]','[Quantify the trend, control and uncertainty]'),
                                    (4.45,'机制解释','Interpretation','[给出证据支持的解释与边界]','[Explain the mechanism and its limits]')]:
        t.text(s,L(cn,en),8.6,y,4.0,.43,23,'blue',True)
        t.text(s,L(detailcn,detailen),8.6,y+.58,4.0,.95,21)
    t.result_band(s,L('[数值]','[Value]'),L('[核心结论与适用条件]','[Main finding and applicable conditions]'))
    t.text(s,L('示例数据；来源：[数据文件]    条件：[样本、单位、参数范围]',
               'Illustrative data; source: [data file]    Conditions: [sample, units, parameter range]'),.55,6.80,12.2,.26,11,'muted')

    evidence_example(t)
    evidence_example(t,worked=True)

    s=t.slide(L('对照结果与稳健性','Comparison & robustness'),5)
    for i,(cn,en) in enumerate([('（a）基准条件','(a) Reference condition'),('（b）改变一个参数','(b) One parameter changed')]):
        x=.55+i*6.33;t.text(s,L(cn,en),x+.15,1.45,5.6,.47,23,'ink',True)
        t.curve(s,(x,2.02,5.9,3.75),variant=i)
    t.claim(s,'比较结论：[两幅图使用相同坐标范围、单位和颜色映射]','Comparison: [keep axes, units and series colors consistent across both panels]')
    t.foot(s,L('示例数据；正式使用时补充误差、重复次数和关键控制条件。','Illustrative data; add uncertainty, repeat counts and key controls for actual results.'))

    s=t.slide(L('多图证据：[写出要验证的结论]','Multi-panel evidence: [claim to test]'),6)
    for j,(x,y) in enumerate([(.55,1.72),(6.88,1.72),(.55,4.15),(6.88,4.15)]):
        t.slot(s,(x,y+.38,5.87,1.93),10+j)
        t.text(s,f'({chr(97+j)}) '+L('[本面板支持的结论]','[Conclusion supported by this panel]'),x,y,5.87,.33,18,'blue',True)
    s.notes_slide.notes_text_frame.text+='\n'+L('多图页用标题提出待验证结论，用各面板标题串联证据；优先保留图像空间。',
        'Use the title to state the claim and panel headings to connect evidence. Preserve image space on dense multi-panel pages.')
    t.foot(s,L('各面板统一坐标字体、字号、线宽和颜色含义；在图注中说明条件。','Match panel typography, line weights and color meanings; state conditions in the caption.'))

    s=t.slide(L('与已有工作的定量比较','Quantitative comparison'),8)
    t.table(s,[L('工作','Work'),L('条件','Conditions'),L('指标 A','Metric A'),L('指标 B','Metric B'),L('主要差异','Key distinction')],
            [[L('文献 [1]','Reference [1]'),'[...]','[...]','[...]','[...]'],[L('文献 [2]','Reference [2]'),'[...]','[...]','[...]','[...]'],
             [L('本工作','This work'),'[...]','[...]','[...]','[...]']],widths=[2.0,2.7,2.0,2.0,3.5],rowh=.92,size=18)
    t.claim(s,'比较原则：先对齐条件与指标定义，再讨论优势和局限。','Compare under matched conditions and metric definitions; include limitations.')
    t.foot(s,L('[1] 作者，期刊，卷，页（年份）；[2] 作者，期刊，卷，页（年份）。','[1] Author, Journal, volume, page (year).  [2] Author, Journal, volume, page (year).'))

    s=t.slide(L('总结与展望','Conclusions & outlook'))
    for i,(cn,en) in enumerate([('[结论一：明确回答研究问题]','[Finding 1: answer the research question]'),('[结论二：给出关键定量证据]','[Finding 2: provide quantitative evidence]'),('[结论三：说明贡献与适用范围]','[Finding 3: state the contribution and scope]')]):
        y=1.65+i*1.28;t.text(s,f'{i+1:02}',.8,y,.70,.65,32,'red',True);t.text(s,L(cn,en),1.85,y+.07,10.6,.88,25)
    t.rect(s,.65,5.78,12.05,.68,'pale');t.text(s,L('下一步  [最关键的一个验证或研究方向]','Next step  [the most important test or research direction]'),.9,5.94,11.55,.40,21,'blue',True)

    s=t.slide(L('致谢与讨论','Acknowledgements & discussion'))
    t.text(s,L('谢谢！','Thank you'),.8,2.0,11.7,.88,48,'red',True,PP_ALIGN.CENTER)
    t.text(s,L('[合作者 / 团队 / 资助项目]','[Collaborators / team / funding]'),1.1,3.33,11.1,.55,24,align=PP_ALIGN.CENTER)
    t.text(s,L('[姓名]  ·  [邮箱 / 网站]','[Name]  ·  [Email / website]'),1.1,4.18,11.1,.55,22,'muted',align=PP_ALIGN.CENTER)
    t.picture(s,'cosmal.png',4.45,5.23,4.45,1.55)

    s=t.slide(L('补充材料与复现信息','Appendix & reproducibility'),9)
    t.slot(s,(.65,1.65,6.55,4.63))
    t.text(s,L('复现信息','Reproduction details'),7.8,1.68,4.8,.45,24,'blue',True)
    t.text(s,L('[数据 / 代码位置]\n\n[仪器 / 软件版本]\n\n[完整参数与初始条件]\n\n[补充推导 / 收敛检查]',
              '[Data / code location]\n\n[Instrument / software version]\n\n[Full parameters / initial state]\n\n[Derivation / convergence check]'),7.8,2.42,4.8,3.9,21)
    t.foot(s)
    color_slides(t)


def color_slides(t):
    L=t.tr
    s=t.slide(L('科研图配色建议','Research figure colors'))
    t.text(s,L('推荐顺序：蓝 → 朱橙 → 青绿 → 紫红','Suggested order: blue → vermillion → teal → purple'),.65,1.35,12,.48,23,'ink',True)
    for i,(key,cn,en) in enumerate([('blue','条件 A','Condition A'),('orange','条件 B','Condition B'),('green','条件 C','Condition C'),('purple','条件 D','Condition D')]):
        x=.65+i*3.15;t.rect(s,x,2.08,.55,.55,key)
        t.text(s,L(cn,en),x+.73,2.06,2.1,.35,19,'ink',True)
        t.text(s,'#'+C[key],x+.73,2.50,2.1,.3,16,'muted')
    t.curve(s,(.55,3.21,6.35,3.2))
    t.text(s,L('颜色 + 线型 + 标记','Color + line style + marker'),7.4,3.38,5.25,.45,24,'blue',True)
    t.text(s,L('同一变量跨页保持同色。\n两组比较优先用蓝 / 朱橙。\n基准用灰色，轴与标签用深灰。\n不要仅靠红 / 绿区分状态。',
              'Keep each variable the same color.\nStart with blue / vermillion for a pair.\nUse gray for references; dark axes.\nDo not encode status by red / green alone.'),7.4,4.11,5.25,2.22,20)
    t.foot(s,L('配色参考：Okabe–Ito，Color Universal Design。示例曲线为虚构数据；本页正式汇报前删除。','Palette: Okabe–Ito, Color Universal Design. Curves are synthetic; remove this guide before presenting.'))
    s.notes_slide.notes_text_frame.text += '\nhttps://jfly.uni-koeln.de/color/'

    s=t.slide(L('文字、色图与视觉层级','Text colors & colormaps'))
    for y,key,cn,en in [(1.50,'ink','正文 / 坐标  #222222','Body / axes  #222222'),(2.22,'muted','图注 / 引用  #595959','Captions / citations  #595959'),(2.94,'red','标题 / 关键结论  #CC0000','Headings / emphasis  #CC0000')]:
        t.rect(s,.65,y,.35,.35,key);t.text(s,L(cn,en),1.2,y-.04,5.1,.47,22,key,True)
    t.text(s,L('白底；每页只强调少量关键词。\n正文 22–26 pt，图注建议 ≥14 pt。\n公式、变量与单位保持深色。',
              'White background; emphasize sparingly.\nBody: 22–26 pt; figure captions: ≥14 pt.\nKeep equations, variables and units dark.'),.65,4.1,5.8,1.75,20)
    for y,cn,en,colors,labels in [
        (1.48,'强度 / 数值大小：顺序色图','Magnitude: sequential map',['440154','414487','2A788E','22A884','7AD151','FDE725'],('低','高','Low','High')),
        (3.17,'正负偏差：以零为中心的发散色图','Signed deviation: diverging map',['2166AC','67A9CF','D1E5F0','F7F7F7','FDDBC7','EF8A62','B2182B'],('负','正','−','+'))]:
        t.text(s,L(cn,en),7.08,y,5.65,.62,21,'ink',True)
        for i,c in enumerate(colors):t.rect(s,7.1+i*5.5/len(colors),y+.74,5.5/len(colors),.40,c)
        t.text(s,L(labels[0],labels[2]),7.10,y+1.20,2,.3,14,'muted')
        t.text(s,L(labels[1],labels[3]),10.65,y+1.20,1.95,.3,14,'muted',align=PP_ALIGN.RIGHT)
    t.text(s,L('相位 / 角度用循环色图；定量强度图不建议默认使用彩虹色。',
              'Use a cyclic map for phase / angle; avoid rainbow as the default for quantitative intensity.'),7.08,5.37,5.65,.95,19,'muted')
    t.foot(s,L('色条为离散示意；实际数据使用连续色图并标明数值、单位和中心值。详见配色指南。','Color strips are schematic. Use continuous maps with labelled values, units and center; see the color guide.'))
    s.notes_slide.notes_text_frame.text += '\nhttps://matplotlib.org/stable/users/explain/colors/colormaps.html'


def management(t):
    L=t.tr
    s=t.slide(L('年度工作与发展报告','Annual review & development'),0)
    t.text(s,L('[年度] 年度工作报告','[Year] Annual report'),.8,2.32,11.73,.95,42,'white',True,PP_ALIGN.CENTER)
    t.text(s,L('[学院 / 部门 / 机构名称]','[School / department / institution]'),1.0,3.52,11.33,.55,26,'white',align=PP_ALIGN.CENTER)
    t.text(s,L('汇报人：[姓名 / 职务]','Presenter: [Name / role]'),1.1,5.22,11.1,.55,25,align=PP_ALIGN.CENTER)
    t.text(s,L('上海科技大学  ·  [日期]','ShanghaiTech University  ·  [Date]'),1.1,5.99,11.1,.5,23,align=PP_ALIGN.CENTER)

    s=t.slide(L('汇报提纲','Report outline'))
    for i,(cn,en) in enumerate([('年度目标与总体情况','Annual objectives & overview'),('重点工作与绩效指标','Major initiatives & performance'),('资源、问题与改进措施','Resources, issues & improvements'),('下一年度计划与决策事项','Next-year plan & decisions')]):
        y=1.72+i*1.17;t.text(s,f'{i+1:02}',1.08,y,.76,.62,32,'ink',True);t.text(s,L(cn,en),2.3,y+.07,9.8,.65,28)

    s=t.slide(L('年度总体情况','Annual overview'))
    for i,(cn,en,value) in enumerate([('重点任务完成','Priority tasks completed','[n / N]'),('年度目标达成','Annual target attainment','[xx%]'),('重点事项推进','Major initiatives advanced','[n]')]):
        x=.7+i*4.15
        t.text(s,value,x,1.62,3.8,.95,43,'report' if i==1 else 'ink',True)
        t.text(s,L(cn,en),x,2.80,3.8,.64,22,'ink',True)
    t.table(s,[L('方面','Area'),L('年度进展','Annual progress'),L('需要关注','Attention needed')],
            [[L('人才与团队','People & teams'),'[... ]','[... ]'],[L('科研与平台','Research & facilities'),'[... ]','[... ]'],[L('运行与服务','Operations & services'),'[... ]','[... ]']],
            y=3.74,widths=[2.5,5.2,4.5],rowh=.62,size=18)
    t.foot(s,L('统计口径：[定义 / 截止日期 / 数据来源]；百分比必须注明分母。','Reporting basis: [definition / cutoff date / data source]; state denominators for percentages.'))

    s=t.slide(L('年度目标与重点任务','Objectives & priority tasks'),7)
    columns=[('人才与学科','People & disciplines','blue'),('科研与平台','Research & facilities','orange'),('治理与服务','Governance & services','green')]
    for i,(cn,en,col) in enumerate(columns):
        x=.55+i*4.22
        t.rect(s,x,1.65,3.76,.73,col);t.text(s,L(cn,en),x+.15,1.82,3.46,.42,22,'white',True,PP_ALIGN.CENTER)
        for y,a,b,c,d in [(2.76,'年度目标','Annual objective','[明确产出与目标值]','[Output and target]'),(4.0,'关键任务','Key task','[行动与交付成果]','[Action and deliverable]'),(5.24,'责任与考核','Accountability','[负责人 / 时间 / 证据]','[Owner / date / evidence]')]:
            t.text(s,L(a,b),x+.1,y,3.56,.40,21,'ink',True);t.text(s,L(c,d),x+.1,y+.53,3.56,.70,19)
    t.foot(s,L('沿用年度报告的三栏任务结构；每栏只保留一个主目标和一组可核验任务。','Three-column structure follows the supplied annual report; keep one objective and a verifiable task set per column.'))

    s=t.slide(L('考核指标与完成情况','Targets & completion'),8)
    t.table(s,[L('指标','Indicator'),L('年度目标','Target'),L('实际完成','Actual'),L('状态','Status'),L('证据 / 说明','Evidence / note')],
            [[L('[指标 1]','[Indicator 1]'),'[...]','[...]',L('[完成]','[Complete]'),'[...]'],
             [L('[指标 2]','[Indicator 2]'),'[...]','[...]',L('[推进中]','[In progress]'),'[...]'],
             [L('[指标 3]','[Indicator 3]'),'[...]','[...]',L('[需关注]','[Attention]'),'[...]'],
             [L('[指标 4]','[Indicator 4]'),'[...]','[...]','[...]','[...]']],widths=[2.5,2.1,2.1,1.85,3.65],rowh=.78,size=18)
    t.claim(s,'总体判断：[概括完成情况、主要差距及对年度目标的影响]','Assessment: [summarize completion, material gaps and their impact]')
    t.foot(s,L('状态同时使用文字；对延期、未达标或口径变化给出说明。','Use explicit status labels; explain delays, shortfalls and changes in definitions.'))

    s=t.slide(L('重点工作：目标、举措与成效','Major initiative: objective, action & impact'),11)
    t.evidence_rows(s,L('[需要解决的问题与年度目标]','[The problem to resolve and the annual objective]'),
                   L('[采取的关键行动与改进方法]','[The action and improvement approach]'))
    for i,(cn,en) in enumerate([('（a）[交付成果与数据]','(a) [Deliverable and supporting data]'),
                                ('（b）[验收与反馈证据]','(b) [Acceptance and feedback]')]):
        x=.55+i*6.33
        t.ph(s,L(cn,en),(x,2.52,5.87,.38),40+i,'body',19,'ink',True)
        t.slot(s,(x,2.97,5.87,3.12),10+i)
    t.result_band(s,L('[数值]','[Value]'),L('[核心成效、统计范围与周期]','[Main impact, reporting scope and period]'))
    t.ph(s,L('来源：[验收记录 / 数据]    责任人：[姓名]    统计周期：[起止日期]',
             'Source: [acceptance record / data]    Owner: [name]    Reporting period: [dates]'),
         (.55,6.80,12.2,.26),30,'body',11,'muted')

    s=t.slide(L('建设成效：前后对照','Impact: before & after'),5)
    t.text(s,L('对照目标：[需要改善的问题与衡量指标]','Comparison objective: [problem and success measure]'),
           .55,1.38,12.2,.43,23,'ink',True)
    for i,(cn,en,dc,de) in enumerate([('实施前','Before','[原有问题 / 基线]','[Problem / baseline]'),('实施后','After','[改进结果 / 当前状态]','[Improvement / current state]')]):
        x=.55+i*6.33;t.text(s,L(cn,en)+'  '+L(dc,de),x,2.02,5.87,.45,21,'ink',True)
        t.slot(s,(x,2.65,5.87,3.44),10+i)
    t.result_band(s,L('[变化]','[Change]'),L('[改善幅度、比较基线与适用范围]','[Improvement, comparison baseline and scope]'))
    t.text(s,L('对照口径：[可比的时间段、样本或服务范围]    数据来源：[记录]',
               'Comparison basis: [comparable periods, samples or service scope]    Source: [record]'),.55,6.80,12.2,.26,11,'muted')

    s=t.slide(L('人员、平台与服务能力','People, facilities & services'),8)
    t.table(s,[L('资源 / 能力','Resource / capacity'),L('当前情况','Current position'),L('年度变化','Annual change'),L('下一步需求','Next need')],
            [[L('人员与梯队','People & succession'),'[...]','[...]','[...]'],[L('平台与设备','Facilities & equipment'),'[...]','[...]','[...]'],[L('公共服务','Shared services'),'[...]','[...]','[...]'],[L('流程与制度','Processes & policies'),'[...]','[...]','[...]']],
            widths=[3.0,3.0,3.0,3.2],rowh=.78,size=18)
    t.claim(s,'资源配置重点：[说明最影响目标实现的一项能力缺口]','Resource priority: [identify the capacity gap most relevant to the objectives]')
    t.foot(s,L('数据来源：[人员、资产或服务台账]；注明统计日期。','Source: [people, asset or service records]; state the reporting date.'))

    s=t.slide(L('经费执行与资源使用','Budget & resource use'))
    data=CategoryChartData();data.categories=[L('人员','People'),L('设备','Equipment'),L('运行','Operations')]
    data.add_series(L('预算','Budget'),[100,100,100]);data.add_series(L('执行','Actual'),[86,71,92])
    t.text(s,L('管理目标：[预算执行要求与资源配置重点]','Objective: [budget requirements and resource priorities]'),.55,1.38,12.2,.43,23,'ink',True)
    t.text(s,L('示例数据 · 预算归一化为 100','ILLUSTRATIVE DATA · BUDGET = 100'),.6,2.08,7.3,.3,11,'muted')
    t.chart(s,data,XL_CHART_TYPE.COLUMN_CLUSTERED,(.55,2.56,7.2,3.50),'',L('预算占比（%）','Share of budget (%)'),(0,120))
    for y,cn,en,dc,de in [(2.12,'执行证据','Execution evidence','[总预算、支出与主要偏差]','[Budget, spend and material variance]'),
                         (4.12,'改进措施','Corrective action','[调整方案、审批事项与责任人]','[Adjustment, approval and owner]')]:
        t.text(s,L(cn,en),8.35,y,4.3,.46,23,'ink',True)
        t.text(s,L(dc,de),8.35,y+.64,4.3,1.10,21)
    t.result_band(s,L('[数值]','[Value]'),L('[执行判断与关键调整事项]','[Execution assessment and main adjustment]'))
    t.text(s,L('示例数据；替换真实预算口径，另行列示各科目的绝对金额。',
               'Illustrative data; replace reporting definitions and show absolute amounts separately.'),.55,6.80,12.2,.26,11,'muted')

    s=t.slide(L('主要问题与改进措施','Issues & improvement actions'),8)
    t.table(s,[L('问题 / 风险','Issue / risk'),L('影响','Impact'),L('改进措施','Action'),L('责任人','Owner'),L('期限','Due')],
            [[L('[问题 1]','[Issue 1]'),'[...]','[...]','[...]','[...]'],[L('[问题 2]','[Issue 2]'),'[...]','[...]','[...]','[...]'],[L('[问题 3]','[Issue 3]'),'[...]','[...]','[...]','[...]']],
            widths=[2.65,2.6,3.65,1.6,1.7],rowh=1.0,size=18)
    t.claim(s,'需要协调：[列出跨部门依赖或需要上级支持的关键事项]','Coordination needed: [cross-department dependency or institutional support]')
    t.foot(s,L('措施应可追踪、有明确责任人与验收条件。','Actions should be traceable, with a named owner and acceptance criteria.'))

    s=t.slide(L('下一年度工作计划','Next-year work plan'))
    x0,gridw=4.08,8.64
    t.text(s,L('重点任务 / 责任部门','Priority / owner'),.65,1.62,3.15,.55,22,'report',True)
    for j in range(4):
        x=x0+j*gridw/4;t.rect(s,x,1.55,gridw/4-.03,.65,'report');t.text(s,f'Q{j+1}',x,1.70,gridw/4-.03,.4,21,'white',True,PP_ALIGN.CENTER)
    for i,(start,length,col) in enumerate([(0,2,'blue'),(1,2,'orange'),(2,2,'green'),(0,4,'gray')]):
        y=2.58+i*.88;t.text(s,L(f'[任务 {i+1} / 责任部门]',f'[Priority {i+1} / owner]'),.65,y,3.15,.59,20)
        for j in range(4):t.rect(s,x0+j*gridw/4,y-.03,gridw/4-.03,.59,'pale')
        t.rect(s,x0+start*gridw/4+.08,y+.08,length*gridw/4-.20,.34,col)
    t.text(s,L('关键里程碑：[时间]  [交付成果]  [验收标准]','Key milestone: [date]  [deliverable]  [acceptance criterion]'),.65,6.32,12,.43,21,'ink',True)
    t.foot(s,L('时间安排为版式示例；以实际计划替换任务名称和条形位置。','Schedule is a layout example; replace task names and bar positions with the actual plan.'))

    s=t.slide(L('提请讨论与决策事项','Matters for decision'),8)
    t.table(s,[L('事项','Matter'),L('建议方案','Recommendation'),L('资源 / 影响','Resources / impact'),L('所需决策','Decision needed')],
            [[L('[事项 1]','[Matter 1]'),'[...]','[...]','[...]'],[L('[事项 2]','[Matter 2]'),'[...]','[...]','[...]'],[L('[事项 3]','[Matter 3]'),'[...]','[...]','[...]']],
            widths=[2.35,3.9,3.0,2.95],rowh=1.02,size=18)
    t.claim(s,'建议结论：[明确希望会议形成的决策与下一步责任安排]','Proposed conclusion: [state the decision and who will act on it]')

    s=t.slide(L('总结与讨论','Summary & discussion'))
    t.text(s,L('[用一句话概括年度工作的总体判断]','[One sentence summarizing the year]'),.85,1.83,11.65,.88,30,'ink',True)
    for y,cn,en in [(3.3,'主要成效  [一项最重要的进展]','Main achievement  [the most important result]'),(4.35,'核心问题  [一个必须解决的瓶颈]','Key issue  [the bottleneck to resolve]'),(5.4,'下一步  [一项优先行动]','Next step  [one priority action]')]:
        t.text(s,L(cn,en),.9,y,11.55,.72,25)

    s=t.slide(L('模板使用与样式','Template use & style'))
    theme_cn,theme_en = ('深蓝','navy') if t.blue_theme else ('深红','red')
    for x,cn,en,dc,de in [(.65,'排版与文字','Type & layout',f'白底；{theme_cn}标题与表头。\n正文深灰；每页只强调关键数值。\n正文建议 22–26 pt。',
                         f'White canvas; {theme_en} titles and table headers.\nDark body; highlight only key values.\nBody text: 22–26 pt.'),
                        (7.08,'替换与复用','Replace & reuse','复制相近页面并替换方括号。\n表格与图表均可编辑。\n从“新建幻灯片”选择 12 个版式。',
                         'Duplicate a page; replace bracketed text.\nTables and charts remain editable.\nChoose from 12 layouts under New Slide.')]:
        t.text(s,L(cn,en),x,1.63,5.55,.49,26,'ink',True);t.text(s,L(dc,de),x,2.40,5.55,2.4,21)
    for i,(key,cn,en) in enumerate([('report','标题 / 强调','Headings'),('ink','正文','Body'),('blue','图表 A','Series A'),('orange','图表 B','Series B'),('green','图表 C','Series C')]):
        x=.65+i*2.48;t.rect(s,x,5.30,.45,.45,key);t.text(s,L(cn,en),x+.62,5.27,1.68,.44,16,'ink',True);t.text(s,'#'+(t.report_color if key=='report' else C[key]),x+.62,5.83,1.68,.3,14,'muted')
    t.foot(s,L('本页为使用说明，正式汇报前删除。示例数据不代表真实机构绩效。','Remove this guide before presenting. Sample data do not describe actual institutional performance.'))


if __name__ == '__main__':
    manifest=[]
    for kind,build in [('Research',research),('Management',management)]:
        for lang in ['CN','EN']:
            deck=Deck(kind,lang);build(deck);manifest.append(deck.save())
    for lang in ['CN','EN']:
        deck=Deck('Management',lang,blue_theme=True);management(deck);manifest.append(deck.save())
    (ROOT/'source/manifest.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding='utf-8')
    print([(x['file'],len(x['slides'])) for x in manifest])
