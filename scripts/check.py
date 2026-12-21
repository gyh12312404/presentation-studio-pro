"""Read-only PPTX audit. Optional PDF export and thumbnail review."""
from pathlib import Path
import argparse, posixpath, re, json
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from urllib.parse import unquote

def audit(src):
    with ZipFile(src) as z:
        keys=set(z.namelist())
        def xml(path):return ET.fromstring(z.read(path))
        def rel(path):
            d,b=posixpath.split(path)
            r=posixpath.join(d,'_rels',b+'.rels')
            if r not in keys:return {}
            return {a.get('Id'):posixpath.normpath(posixpath.join(d,unquote(a.get('Target')))).lstrip('/') for a in xml(r) if a.get('TargetMode')!='External'}
        def txt(node):return ''.join(t.text or '' for t in node.findall('.//{*}t')).strip()
        rid='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
        main='ppt/presentation.xml'
        files=[rel(main)[n.get(rid)] for n in xml(main).findall('./{*}sldIdLst/{*}sldId')]
        size=xml(main).find('{*}sldSz')
        W,H=[int(size.get(k)) for k in ('cx','cy')]
        rows=[]
        for i,path in enumerate(files,1):
            root=xml(path)
            refs=rel(path)
            words=[txt(s) for s in root.findall('.//{*}sp') if txt(s)]
            notes=[]
            for k in refs.values():
                if k.startswith('ppt/notesSlides/') and k in keys:
                    for s in xml(k).findall('.//{*}sp'):
                        ph=s.find('.//{*}ph')
                        if ph is not None and ph.get('type')=='body': notes.append(txt(s))
            flags=[]
            if not ''.join(notes):flags.append('check notes')
            if len(''.join(words))<12:flags.append('little editable text')
            if not any(re.fullmatch(fr'(?:p\.?\s*)?0*{i}(?:\s*/\s*\d+)?',w,re.I) for w in words):flags.append('verify folio visually')
            for v in refs.values():
                if v not in keys:flags.append('broken '+v)
            jumps=[]
            for a in root.findall('.//{*}hlinkClick'):
                if a.get('action')=='ppaction://hlinksldjump':
                    target=refs.get(a.get(rid))
                    if target in files:jumps.append(files.index(target)+1)
                    else:flags.append('invalid jump')
            for n in root.findall('./{*}cSld/{*}spTree/*'):
                xf=n.find('./{*}spPr/{*}xfrm')
                if xf is None: continue
                off,ext=xf.find('{*}off'),xf.find('{*}ext')
                if off is None or ext is None:continue
                x,y=int(off.get('x')),int(off.get('y'))
                w,h=int(ext.get('cx')),int(ext.get('cy'))
                if min(x,y,W-x-w,H-y-h)<-25400:flags.append('edge '+txt(n)[:30])
            rows.append(dict(page=i,text=words,pictures=len(root.findall('.//{*}pic')),notes='\n'.join(notes),jumps=jumps,review=flags))
        return rows

def preview(pdf,out,count):
    import fitz
    from PIL import Image,ImageDraw
    with fitz.open(pdf) as doc:
        if len(doc)!=count:raise ValueError('PDF slide count differs')
        for i,p in enumerate(doc):
            pix=p.get_pixmap(matrix=fitz.Matrix(1600/p.rect.width,1600/p.rect.width),alpha=False)
            img=Image.frombytes('RGB',(pix.width,pix.height),pix.samples)
            img.save(out/f'{i+1:02d}.png')
            img.thumbnail((460,270))
            j=i%12
            if not j: sheet=Image.new('RGB',(1440,300*((min(count-i,12)+2)//3)),'#dde3e3')
            x,y=j%3*480+10,j//3*300+6
            sheet.paste(img,(x,y))
            ImageDraw.Draw(sheet).text((x,y+270),str(i+1),fill='black')
            if j==11 or i==count-1: sheet.save(out/f'sheet-{i//12+1}.jpg',quality=92)

if __name__=='__main__':
    ap=argparse.ArgumentParser()
    ap.add_argument('pptx',type=Path)
    ap.add_argument('output',type=Path)
    group=ap.add_mutually_exclusive_group()
    group.add_argument('--pdf',type=Path)
    group.add_argument('--export',action='store_true')
    a=ap.parse_args()
    rows=audit(a.pptx)
    a.output.mkdir(exist_ok=False,parents=True)
    (a.output/'audit.json').write_text(json.dumps(rows,indent=2,ensure_ascii=False),encoding='utf-8')
    print(len(rows),'slides',sum(bool(r['notes']) for r in rows),'notes')
    for r in rows:
        if r['review'] or r['jumps']:print(r['page'],r['review'],'links',r['jumps'])
    if a.export:
        import win32com.client as com
        a.pdf=a.output/'preview.pdf'
        app=com.Dispatch('PowerPoint.Application')
        deck=app.Presentations.Open(str(a.pptx.resolve()),-1,0,0)
        try:deck.SaveAs(str(a.pdf.resolve()),32)
        finally:deck.Close()
    if a.pdf:preview(a.pdf,a.output,len(rows))

