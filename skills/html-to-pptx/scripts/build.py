"""Create a fresh native draft. Source decks are read-only."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
import math,posixpath
from PIL import Image
from lxml import etree as ET
from runtime import folder, read_json, write_json, digest, child
from office import (find,get,sub,local,tag,ns,parse,xml,xfrm,apply_shape,apply_table,apply_group,apply_pic,strip_effects,cname)
from assets import relname,target,attr,links
from chart import chart_xml
from plan import SYNC
from stage import export
def check(v,msg):
    if not v:raise ValueError(msg)
def validate(plan,src,job,base):
    check(plan['source']==src['html'] and len(plan['slides'])==len(src['slides']),'Wrong capture or page count')
    check(not plan.get('unresolved'),'Resolve the measured objects in plan.json first ('+str(len(plan.get('unresolved',[])))+' outstanding)')
    check(not src['missing'] and not src['missingImages'] and not src['errors'] and not src['blocked'],'Repeat capture after resolving missing assets or blocked resources.')
    check(abs(plan['width']-src['slides'][0]['width'])<.2 and abs(plan['height']-src['slides'][0]['height'])<.2,'Canvas must match source')
    if src['base'] and not plan.get('assetsOnly'):
        check(base and digest(base)==src['base'],'Original PPTX missing or changed')
        m=plan.get('baseMap')
        check(isinstance(m,list) and len(m)==len(plan['slides']),'Missing page correspondence')
        with ZipFile(base) as z:
            pres=parse(z.read('ppt/presentation.xml'))
            count=len(find(pres,'p:sldIdLst/p:sldId'))
            size=get(pres,'p:sldSz')
            if any(m):
                check(all(abs(int(size.get(k))/9525-plan[f])<.5 for k,f in [('cx','width'),('cy','height')]),'Base size differs. Reconcile the canvas before importing.')
            old=[k for k in m if k is not None]
            check(len(set(old))==len(old) and all(isinstance(k,int) and 1<=k<=count for k in old),'Invalid or ambiguous baseMap')
            check(len(old)>0,'Mark an image donor as assetsOnly if no original slide is being edited')
    else:check(not plan.get('baseMap'),'Provide original PPTX at capture before using baseMap')
    for n,page in enumerate(plan['slides'],1):
        check(n==page['page'] and page['items'],f'Slide {n} incomplete')
        for j,q in enumerate(page['items'],1):
            q['uid']=j
            x,y,w,h=q['box'];k=q['k']
            check(k in {'image','table','shape','poly','chart','line'} and all(math.isfinite(t) for t in q['box']),f'{n}/{j} invalid item')
            check(w>=0 and h>=0 and w+h>0 and min(x,y,plan['width']-x-w,plan['height']-y-h)>=-1.1,f'{n}/{j} off slide')
            if k=='image':
                f=child(job,q['im']);check(q['sha256']==digest(f),f'{n}/{j} image hash')
                check(f.parent==job/'art' and q['sha256']==f.stem,'Use content-addressed original artwork, never reference screenshots')
                with Image.open(f)as im:
                    q['pixels']=list(im.size);q['mime']=Image.MIME[im.format]
                    check(q['mime'] in ('image/png','image/jpeg','image/gif','image/bmp'),'Convert original art losslessly to a supported format')
            if k=='table':
                R,C=len(q['rows']),len(q['cols']);occ=set()
                check(min([*q['rows'],*q['cols']])>0 and abs(sum(q['rows'])-h)<2 and abs(sum(q['cols'])-w)<2,f'{n}/{j} grid extent')
                for td in q['cells']:
                    for r in range(td['r'],td['r']+td.get('rs',1)):
                        for c in range(td['c'],td['c']+td.get('cs',1)):
                            check(0<=r<R and 0<=c<C and (r,c) not in occ,f'{n}/{j} overlapping table spans')
                            occ.add((r,c))
            if k=='chart':
                s=q['spec'];l,t,b,g=s['plot']
                check(s['type'] in SYNC and min(w,h,b,g)>0 and min(l-x,t-y,x+w-l-b,y+h-t-g)>=-.75,f'{n}/{j} invalid plot extent')
                check(0<=s.get('gap',0)<=500 and -100<=s.get('overlap',0)<=100,f'{n}/{j} invalid chart gap or overlap')
                check(s['series'] and s['cats'] and all(len(z['vals'])==len(s['cats']) for z in s['series']),f'{n}/{j} inconsistent chart')
    return plan

def finish(plan,stage,out):
    with ZipFile(stage) as z:
        parts={f:z.read(f) for f in z.namelist()}
        pres=parse(parts['ppt/presentation.xml']);ll=links(z,'ppt/presentation.xml')
        order=[ll[attr(e,'id')] for e in find(pres,'p:sldIdLst/p:sldId')]
    check(len(order)==len(plan['slides']),'PowerPoint page count changed on export')
    # Templates can carry stale slide counts, headings and titles from another file.
    if 'docProps/app.xml' in parts:
        app=parse(parts['docProps/app.xml'])
        for elem in list(app):
            prop=local(elem)
            if prop=='Slides':elem.text=str(len(order))
            elif prop=='HiddenSlides':elem.text='0'
            elif prop=='Notes':elem.text=str(sum(part.startswith('ppt/notesSlides/') and part.endswith('.xml') for part in parts))
            elif prop in ('HeadingPairs','TitlesOfParts','PresentationFormat','Words','Paragraphs'):app.remove(elem)
        parts['docProps/app.xml']=xml(app)
    typ=parse(parts['[Content_Types].xml'])
    num=0
    for part,page in zip(order,plan['slides']):
        slide=parse(parts[part]);tree=get(slide,'p:cSld/p:spTree');get(slide,'p:cSld').set('name',page['title'][:240])
        rels=parse(parts[relname(part)])
        objs=list(tree)[2:];byid={get(e,'.//p:cNvPr').get('name'):e for e in objs}
        check(len(byid)==len(objs)==len(page['items']),f"Unexpected objects in stage, slide {page['page']}")
        for el in objs:tree.remove(el)
        groups={};seq=[]
        for j,q in enumerate(page['items'],2):
            k=q['k'];key='n%d-%d'%(page['page'],q['uid'])
            check(key in byid,f'Missing object {key}')
            el=byid[key];nv=get(el,'.//p:cNvPr');nv.set('id',str(j));nv.set('name',cname(q['name']) or key)
            for e in find(nv,'a:extLst'):nv.remove(e)
            if k=='table':apply_table(el,q)
            elif k=='chart':
                num+=1
                xfrm(get(el,'p:xfrm'),q['box'])
                rid=attr(get(el,'.//c:chart'),'id')
                ref=next(r for r in rels if r.get('Id')==rid)
                old=target(part,ref.get('Target'))
                data,workbook=chart_xml(parts[old],q,num)
                chart=f'ppt/charts/measured{num}.xml';book=f'ppt/embeddings/measured{num}.xlsx'
                check(chart not in parts and book not in parts,'Duplicate chart path')
                parts[chart]=data;parts[book]=workbook
                rel=ET.Element(tag('rel:Relationships'),nsmap={None:ns['rel']})
                sub(rel,'rel:Relationship',Id='rId1',Type=ns['r']+'/package',Target='../embeddings/'+posixpath.basename(book))
                parts[relname(chart)]=xml(rel)
                ref.set('Target',posixpath.relpath(chart,posixpath.dirname(part)))
                for member,mime in [(chart,'drawingml.chart+xml'),(book,'spreadsheetml.sheet')]:
                    sub(typ,'ct:Override',PartName='/'+member,ContentType='application/vnd.openxmlformats-officedocument.'+mime)
            elif k=='image':apply_pic(el,q)
            else:apply_shape(el,q)
            if q.get('group'):
                name=q['group']
                if name not in groups:groups[name]=[];seq.append(name)
                groups[name].append((el,q))
            else:seq.append(el)
        for j,e in enumerate(seq):
            tree.append(apply_group(groups[e],e,100000+j) if isinstance(e,str) else e)
        parts[part]=xml(slide);parts[relname(part)]=xml(rels)
    used={'[Content_Types].xml'}
    def visit(f):
        if f in used:return
        if f:used.add(f)
        link=relname(f)
        if link not in parts:return
        used.add(link);doc=parse(parts[link])
        for r in doc:
            if r.get('TargetMode')=='External':continue
            dest=target(f,r.get('Target'))
            check(dest in parts,'Broken relationship to '+dest)
            r.set('Target',posixpath.relpath(dest,posixpath.dirname(f) or '.'))
            visit(dest)
        parts[link]=xml(doc)
    visit('')
    for e in list(typ):
        if e.get('PartName') and e.get('PartName').lstrip('/') not in used:typ.remove(e)
    parts['[Content_Types].xml']=xml(typ)
    with ZipFile(out,'x',ZIP_DEFLATED) as z:
        for f,b in parts.items():
            if f not in used:continue
            if f.endswith('.xml') and f.startswith('ppt/'):b=xml(strip_effects(parse(b)))
            z.writestr(f,b)

def assemble(args):
    job=args.job.resolve();src=read_json(job/'source.json')
    cfg=read_json(job/'input.json')
    plan=read_json(args.plan or job/'plan.json')
    base=(args.base.resolve() if args.base else (Path(cfg['base']) if cfg['base'] else None))
    check(Path(cfg['src']).is_file() and digest(cfg['src'])==src['html'],'Missing or changed HTML. Capture a new job.')
    for rel,sha in src.get('inputs',{}).items():
        local=child(Path(cfg['src']).parent,rel)
        f=local if local.is_file() else child(job/'recovered',rel)
        check(f.is_file() and digest(f)==sha,'Asset changed. Capture a new job: '+rel)
    if src.get('base'):check(base and base.is_file() and digest(base)==src['base'],'Missing or changed original PPTX')
    validate(plan,src,job,base)
    dst=folder(args.out);write_json(dst/'plan.json',plan)
    export(plan,base,job,dst)
    result=dst/'draft.pptx'
    finish(plan,dst/'stage.pptx',result)
    print("Draft:",result)
    from inspect_pptx import report
    from argparse import Namespace
    return report(Namespace(deck=result,job=job,plan=dst/'plan.json',json=dst/'audit.json'))
