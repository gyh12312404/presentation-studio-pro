"""Compare slide order, media bytes, notes and navigation in two trusted pptx files."""
from zipfile import ZipFile
from hashlib import sha256
from collections import Counter
import sys,json
from check import audit
def snapshot(path):
    with ZipFile(path) as z:
        if z.testzip():raise ValueError('CRC failure')
        media=Counter(sha256(z.read(n)).hexdigest() for n in z.namelist() if n.startswith(('ppt/media/','ppt/embeddings/')))
    return audit(path),media
def diff(a,b):
    left,m=snapshot(a)
    right,n=snapshot(b)
    changed={str(i):[k for k in ('notes','jumps','text','pictures') if x[k]!=y[k]] for i,(x,y) in enumerate(zip(left,right),1)}
    return dict(counts=[len(left),len(right)],changed={k:v for k,v in changed.items() if v},removed=list((m-n).elements()),added=list((n-m).elements()))
if __name__=='__main__':
    result=diff(*sys.argv[1:])
    print(json.dumps(result,indent=2))
    sys.exit(int(result['counts'][0]!=result['counts'][1] or any(list(result.values())[1:])))
