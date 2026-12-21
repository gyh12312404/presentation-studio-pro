"""Set internal links after PowerPoint serialization."""
from xml.dom import minidom
from zipfile import ZipFile,ZIP_DEFLATED
from pathlib import Path
import tempfile,os
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
P='http://schemas.openxmlformats.org/presentationml/2006/main'
def patch(path,targets):
    with ZipFile(path) as z:
        parts={k:z.read(k) for k in z.namelist()}
    for i,links in targets.items():
        key=f'ppt/slides/slide{i}.xml'
        rel=f'ppt/slides/_rels/slide{i}.xml.rels'
        doc=minidom.parseString(parts[key])
        rd=minidom.parseString(parts[rel])
        for sid,n in links:
            node=next(e for e in doc.getElementsByTagNameNS(P,'cNvPr') if e.getAttribute('id')==str(sid))
            rid=f'jump{sid}'
            a=doc.createElementNS(A,'a:hlinkClick')
            a.setAttribute('action','ppaction://hlinksldjump')
            a.setAttributeNS(R,'r:id',rid)
            node.insertBefore(a,node.firstChild)
            b=rd.createElement('Relationship')
            b.setAttribute('Type',R+'/slide')
            b.setAttribute('Id',rid)
            b.setAttribute('Target',f'slide{n}.xml')
            rd.documentElement.appendChild(b)
        parts[key]=doc.toxml(encoding='UTF-8')
        parts[rel]=rd.toxml(encoding='UTF-8')
    with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
        new=Path(tmp)/'linked.pptx'
        with ZipFile(new,'w',ZIP_DEFLATED) as z:
            for k,v in parts.items():z.writestr(k,v)
        os.replace(new,path)
