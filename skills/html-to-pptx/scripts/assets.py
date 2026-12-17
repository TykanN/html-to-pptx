"""Recover only missing, uniquely identified local art from the supplied deck."""
from pathlib import Path, PurePosixPath
from zipfile import ZipFile
from lxml import etree as ET
from collections import defaultdict
from urllib.parse import unquote, urlsplit
import posixpath, unicodedata, re
from runtime import child, digest, read_json, write_json

def xml(raw):
    return ET.fromstring(raw,ET.XMLParser(resolve_entities=False,no_network=True,load_dtd=False))
def relname(part):
    return posixpath.join(posixpath.dirname(part),'_rels',posixpath.basename(part)+'.rels')
def target(part,t):
    return posixpath.normpath(posixpath.join(posixpath.dirname(part),unquote(t))).lstrip('/')
def links(z,part):
    f=relname(part)
    return {r.get('Id'):target(part,r.get('Target')) for r in xml(z.read(f)) if r.get('TargetMode')!='External'} if f in z.namelist() else {}
def attr(el,local):
    return next((v for k,v in el.attrib.items() if k.endswith("}"+local)),None)
def key(n):
    return unicodedata.normalize('NFC',n).casefold()
def listing(z):
    refs=defaultdict(set)
    for part in z.namelist():
        if part.startswith('ppt/media/'):refs[key(posixpath.basename(part))].add(part)
        if not re.fullmatch(r'ppt/(slides|slideMasters|slideLayouts)/[^/]+\.xml',part):continue
        ll=links(z,part)
        for pic in xml(z.read(part)).xpath('//*[local-name()="pic"]'):
            c=pic.xpath('.//*[local-name()="cNvPr"]')
            b=pic.xpath('.//*[local-name()="blip"]')
            if not c or not b:continue
            m=ll.get(attr(b[0],'embed'),'')
            if not m.startswith('ppt/media/') or m not in z.namelist():continue
            for k in ('name','descr','title'):
                name=posixpath.basename(c[0].get(k,'').replace('\\','/'))
                if name and '.' in name:refs[key(name)].add(m)
    return refs
def recover(base, missing, dest, mapping=None):
    dest=Path(dest);dest.mkdir(exist_ok=True)
    d=read_json(mapping) if mapping else {}
    found=[];refused=[]
    with ZipFile(base) as archive:
        refs=listing(archive)
        for rel in sorted(set(missing)):
            if not re.search(r'\.(?:png|jpe?g|webp|gif|bmp|svg)$',rel,re.I):continue
            output=child(dest,rel)
            if output.exists():continue
            opts=[d[rel]] if rel in d else sorted(refs.get(key(posixpath.basename(rel)),()))
            if not all(re.fullmatch(r'ppt/media/[^/]+',o) and o in archive.namelist() for o in opts):raise ValueError('Invalid media member in map: '+rel)
            choices={digest(archive.read(opt)):opt for opt in opts}
            if len(choices)!=1:
                refused.append({'file':rel,'candidates':opts});continue
            sha,part=next(iter(choices.items()))
            output.parent.mkdir(parents=True,exist_ok=True)
            with output.open('xb') as w:w.write(archive.read(part))
            found.append({'file':rel,'part':part,'sha256':sha})
    return found,refused

