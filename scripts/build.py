"""Build a native PowerPoint deck from a trusted local JSON plan on Windows."""
import argparse, json, re
from pathlib import Path
import win32com.client as com

def rgb(s):
    return int.from_bytes(bytes.fromhex(s.lstrip('#')), 'little')

def build(src, dst):
    pages=json.loads(src.read_text(encoding='utf-8-sig'))
    if not pages or dst.exists() or dst.suffix.lower()!='.pptx':
        raise ValueError('Use a nonempty plan and a new .pptx path')
    dst.parent.mkdir(parents=True,exist_ok=True)
    targets={}
    app=com.Dispatch('PowerPoint.Application')
    deck=app.Presentations.Add(0)
    try:
        deck.PageSetup.SlideWidth=960
        deck.PageSetup.SlideHeight=540
        slides=[deck.Slides.Add(i+1,12) for i in range(len(pages))]
        for i,(s,p) in enumerate(zip(slides,pages),1):
            s.FollowMasterBackground=0
            s.Background.Fill.Solid()
            s.Background.Fill.ForeColor.RGB=rgb(p.get('bg','FAFAF6'))
            def put(o):
                x,y,w,h=o['box']
                kind=o.get('type','text')
                color=rgb(o.get('color','102940'))
                if kind=='text':
                    shape=s.Shapes.AddTextbox(1,x,y,w,h)
                    f=shape.TextFrame
                    f.AutoSize=0
                    f.WordWrap=-1
                    f.MarginLeft=f.MarginRight=f.MarginTop=f.MarginBottom=0
                    tr=f.TextRange
                    tr.Text=o['text'].replace('\n','\r')
                    tr.Font.Name=o.get('font','Arial')
                    if re.search('[一-鿿]',o['text']):
                        tr.Font.NameFarEast=o.get('cjk','Microsoft YaHei')
                    tr.Font.Size=o.get('size',18)
                    tr.Font.Bold=-1 if o.get('bold') else 0
                    tr.Font.Color.RGB=color
                    tr.ParagraphFormat.Alignment={'left':1,'center':2,'right':3}[o.get('align','left')]
                    tr.ParagraphFormat.SpaceAfter=0
                    if tr.BoundHeight>h+2 or tr.BoundWidth>w+2:
                        print('REVIEW overflow',i,o['text'][:50],round(tr.BoundWidth),round(tr.BoundHeight))
                elif kind=='image':
                    path=(src.parent/o['path']).resolve(strict=True)
                    shape=s.Shapes.AddPicture(str(path),0,-1,x,y,-1,-1)
                    shape.LockAspectRatio=-1
                    scale=min(w/shape.Width,h/shape.Height)
                    shape.Width*=scale
                    shape.Left=x+(w-shape.Width)/2
                    shape.Top=y+(h-shape.Height)/2
                    shape.AlternativeText=o.get('alt','')
                elif kind=='line':
                    shape=s.Shapes.AddLine(x,y,x+w,y+h)
                    shape.Line.ForeColor.RGB=color
                    shape.Line.Weight=o.get('weight',1)
                    if o.get('arrow'): shape.Line.EndArrowheadStyle=3
                elif kind in ('rect','ellipse'):
                    shape=s.Shapes.AddShape(1 if kind=='rect' else 9,x,y,w,h)
                    shape.Fill.Solid()
                    shape.Fill.ForeColor.RGB=color
                    shape.Line.Visible=0
                else: raise ValueError(kind)
                if 'name' in o: shape.Name=o['name']
                if 'jump' in o:
                    n=o['jump']
                    if not 1<=n<=len(slides): raise ValueError(n)
                    targets.setdefault(i,[]).append((shape.Id,n))
            def label(t,b,z,c='102940',**kw):
                put(dict(text=t,box=b,size=z,color=c,**kw))
            if p.get('section'):
                label(p['section'],[46,23,870,22],13,'007B73',bold=True,name='Section')
            if p.get('title'):
                label(p['title'],[44,53,875,54],34,font='Georgia',bold=True,name='Title')
            for obj in p['objects']: put(obj)
            if p.get('source'):
                label(p['source'],[46,503,790,24],11,'354F60',name='Source')
            if p.get('folio',True):
                label(f'{i:02d}',[857,500,57,24],14,p.get('folioColor','007B73'),align='right',bold=True,name='Folio')
            if p.get('notes'):
                s.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text=p['notes'].replace('\n','\r')
        deck.SaveAs(str(dst.resolve()),24)
    finally:
        deck.Saved=-1
        deck.Close()
    if targets:
        from links import patch
        patch(dst,targets)

if __name__=='__main__':
    ap=argparse.ArgumentParser()
    ap.add_argument('plan',type=Path)
    ap.add_argument('output',type=Path)
    a=ap.parse_args()
    build(a.plan,a.output)

