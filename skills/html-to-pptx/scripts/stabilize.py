"""Reapply only generated identifiers and ZIP/core times for exact-input regression.
The gate is the full SHA-256 of a prior approved binary. No old slide content is
read on replay. Changed content cannot pass and yields no 'identical' file.
"""
from pathlib import Path
import argparse, hashlib, io, json, re, zipfile, posixpath
from collections import Counter
sha=lambda b:hashlib.sha256(b).hexdigest()
RID=re.compile(rb'(?<=[ =]")R[0-9A-Fa-f]{16}(?=")')
CREATED=re.compile(rb'(<(?:\w+:)?creationId\b[^>]*?\b(?:val|id)=")([0-9]+|\{[0-9A-Fa-f-]{36}\})(")')
STAMPS=re.compile(rb'(<dcterms:(?:created|modified)\b[^>]*>)([0-9TZ.:\-+]+)(</dcterms:\w+>)')
def check(v,msg):
    if not v:raise ValueError(msg)
def pin(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        times=[p.date_time for p in z.infolist()]
        usual=Counter(times).most_common(1)[0][0]
        record={'time':usual,'otherTimes':{p.filename:p.date_time for p in z.infolist() if p.date_time!=usual},
                'identifiers':{},'children':{},'hash':sha(data)}
        check(len(z.namelist())==len(set(z.namelist())),"Duplicate ZIP members")
        for n in z.namelist():
            b=z.read(n)
            if n.endswith('.xlsx'):
                record['children'][n]=pin(b);continue
            if n=='docProps/core.xml':record['stamps']=[p[1].decode()for p in STAMPS.findall(b)]
            if n.endswith(('.xml','.rels')):
                ids=[s.decode() for s in RID.findall(b)]
                cr=[t[1].decode() for t in CREATED.findall(b)]
                if ids or cr:record['identifiers'][n]=[ids,cr]
        return record
def replace(pattern,b,vals,alltext=False):
    seq=iter(vals)
    def callback(m):
        v=next(seq,None)
        check(v is not None,"Identifier counts changed")
        return v.encode() if alltext else m[1]+v.encode()+m[3]
    b=pattern.sub(callback,b)
    check(next(seq,None) is None,"Missing identifiers")
    return b
def rebuild(data,record):
    out=io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as z,zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED,compresslevel=6) as w:
        check(len(z.namelist())==len(set(z.namelist())),"Duplicate ZIP members")
        # Resolve fresh relation IDs by owning part, then apply that map to references.
        # A swapped chart/image reference must survive this step and fail the digest.
        maps={}
        for n in z.namelist():
            if not n.endswith('.rels'):continue
            old=record['identifiers'].get(n,[[],[]])[0]
            new=[t.decode() for t in RID.findall(z.read(n))]
            check(len(set(new))==len(new)==len(old),f"Different relationships in {n}")
            src=posixpath.join(posixpath.dirname(posixpath.dirname(n)),posixpath.basename(n)[:-5])
            maps[src]=maps[n]=dict(zip(new,old))
        for part in z.infolist():
            n=part.filename;b=z.read(n)
            if n.endswith('.xlsx'):b=rebuild(b,record['children'][n])
            if n=='docProps/core.xml':b=replace(STAMPS,b,record['stamps'])
            if n.endswith(('.xml','.rels')):
                ids,cr=record['identifiers'].get(n,[[],[]])
                b=RID.sub(lambda m:maps.get(n,{}).get(m[0].decode(),m[0].decode()).encode(),b)
                b=replace(CREATED,b,cr)
            part.date_time=tuple(record['otherTimes'].get(n,record['time']))
            w.writestr(part,b,compress_type=part.compress_type,compresslevel=6)
    b=out.getvalue()
    check(sha(b)==record['hash'],"Package differs from the reviewed binary. Compare regenerated output in PowerPoint before approving any new baseline.")
    return b
def restore(candidate,dest,record,expected):
    check(record['hash']==expected,'Baseline fingerprint mismatch')
    b=rebuild(Path(candidate).read_bytes(),record)
    check(sha(b)==expected,'Incorrect output fingerprint')
    with Path(dest).open('xb') as f:f.write(b)
if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('mode',choices=['pin','check'])
    p.add_argument('deck',type=Path);p.add_argument('baseline',type=Path);p.add_argument('--out',type=Path)
    a=p.parse_args()
    if a.mode=='pin':
        with a.baseline.open('x',encoding='utf-8') as f:json.dump(pin(a.deck.read_bytes()),f,separators=(',',':'))
    else:
        if not a.out:p.error('--out required')
        rec=json.loads(a.baseline.read_text());restore(a.deck,a.out,rec,rec['hash'])
        print('SHA-256 identical:',rec['hash'])

