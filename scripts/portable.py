"""New decks only. Python 3.10+ and python-pptx 1.0.2."""
import sys,json
from pathlib import Path
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE,MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN,MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import CategoryChartData

def color(x):return RGBColor.from_string(x.strip('#').upper())
def build(plan,out):
    pages=json.loads(plan.read_text(encoding='utf-8-sig'))
    if not pages or out.suffix.lower()!='.pptx':raise ValueError('Expected slides and a .pptx output')
    prs=Presentation()
    prs.slide_width,prs.slide_height=Pt(960),Pt(540)
    slides=[prs.slides.add_slide(prs.slide_layouts[6]) for _ in pages]
    for i,(s,p) in enumerate(zip(slides,pages),1):
        bg=s.background.fill
        bg.solid()
        bg.fore_color.rgb=color(p.get('bg','FAFAF6'))
        objs=[]
        def label(key,box,size,c,**kw):
            if p.get(key):objs.append(dict(text=p[key],name=key,box=box,size=size,color=c,**kw))
        label('section',[46,23,870,22],13,'007B73',bold=True)
        label('title',[44,53,875,54],34,'102940',bold=True,font='Georgia')
        objs.extend(p['objects'])
        label('source',[46,503,790,24],11,'354F60')
        if p.get('folio',True):objs.append(dict(text=f'{i:02}',box=[857,500,57,24],size=14,color=p.get('folioColor','007B73'),align='right',bold=True))
        for o in objs:
            x,y,w,h=map(Pt,o['box'])
            k=o.get('type','text')
            c=color(o.get('color','102940'))
            add=s.shapes
            if k=='text':
                sh=add.add_textbox(x,y,w,h)
                f=sh.text_frame
                f.word_wrap=True
                f.auto_size=MSO_AUTO_SIZE.NONE
                f.margin_bottom=f.margin_top=f.margin_left=f.margin_right=0
                f.text=o['text']
                for a in f.paragraphs:
                    a.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[o.get('align','left')]
                    a.space_after=Pt(0)
                    for r in a.runs:
                        r.font.name=o.get('font','Arial')
                        r.font.size=Pt(o.get('size',18))
                        r.font.color.rgb=c
                        r.font.bold=o.get('bold',False)
                        ea=OxmlElement('a:ea')
                        ea.set('typeface',o.get('cjk','Microsoft YaHei'))
                        r._r.get_or_add_rPr().append(ea)
            elif k=='line':
                sh=add.add_connector(MSO_CONNECTOR.STRAIGHT,x,y,x+w,y+h)
                sh.line.color.rgb=c
                sh.line.width=Pt(o.get('weight',1))
                if o.get('arrow'):
                    tip=OxmlElement('a:tailEnd')
                    tip.set('type','triangle')
                    sh.line._get_or_add_ln().append(tip)
            elif k in ('rect','ellipse'):
                sh=add.add_shape(MSO_SHAPE.RECTANGLE if k=='rect' else MSO_SHAPE.OVAL,x,y,w,h)
                sh.fill.solid()
                sh.fill.fore_color.rgb=c
                sh.line.fill.background()
            elif k=='image':
                path=(plan.parent/o['path']).resolve(strict=True)
                if not path.is_relative_to(plan.resolve().parent):raise ValueError('Copy images inside plan folder')
                sh=add.add_picture(str(path),x,y)
                factor=min(w/sh.width,h/sh.height)
                sh.width,sh.height=int(sh.width*factor),int(sh.height*factor)
                sh.left,sh.top=x+(w-sh.width)//2,y+(h-sh.height)//2
                sh._element.nvPicPr.cNvPr.set('descr',o.get('alt',''))
            elif k=='chart':
                data=CategoryChartData()
                data.categories=o['categories']
                for name,values in o['series'].items():
                    if len(values)!=len(o['categories']):raise ValueError('chart length')
                    data.add_series(name,values)
                sh=add.add_chart(XL_CHART_TYPE.LINE_MARKERS if o.get('line') else XL_CHART_TYPE.COLUMN_CLUSTERED,x,y,w,h,data)
                sh.chart.has_legend=len(o['series'])>1
            elif k=='table':
                grid=o['rows']
                sh=add.add_table(len(grid),len(grid[0]),x,y,w,h)
                for j,row in enumerate(grid):
                    if len(row)!=len(grid[0]):raise ValueError('ragged table')
                    for l,val in enumerate(row):sh.table.cell(j,l).text=str(val)
            else:raise ValueError(k)
            if o.get('name'):sh.name=o['name']
            if 'jump' in o:
                if not 1<=o['jump']<=len(slides):raise ValueError('jump')
                sh.click_action.target_slide=slides[o['jump']-1]
        if p.get('notes'):s.notes_slide.notes_text_frame.text=p['notes']
    out.parent.mkdir(parents=True,exist_ok=True)
    with out.open('xb') as f:prs.save(f)
if __name__=='__main__':build(*map(Path,sys.argv[1:]))
