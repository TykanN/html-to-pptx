"""Compare full-slide exports. A difference score never signs off a slide."""
import argparse,base64,io,json,math,os,re,shutil,subprocess,sys
from pathlib import Path
import numpy as np
from PIL import Image,ImageChops,ImageStat,features
from runtime import HERE,folder,resolve_tool,read_json,write_json,child,digest
from inspect_pptx import inspect,json_summary

def must(ok,reason):
    if not ok:raise ValueError(reason)
def png_list(root,n):
    files={}
    for f in root.iterdir():
        if f.suffix.lower()!='.png' or f.name.startswith('.'):continue
        num=re.search(r'(\d+)\D*$',f.stem)
        must(num is not None,'No slide number: '+f.name)
        k=int(num.group(1));must(k not in files,'Duplicate PNG number '+str(k));files[k]=f
    must(len(files)==n and set(files)==set(range(1,n+1)),f'Expected PNG slide numbers 1…{n} once each in {root}. Found {sorted(files)}')
    return [files[i]for i in range(1,n+1)]
def fingerprint(f,n):
    if f.is_dir():return [digest(p)for p in png_list(f,n)]
    return digest(f)
def margins(s):
    if s=='none':return (0,0,0,0)
    m=tuple(float(k)for k in s.split(','))
    must(len(m)==4 and all(math.isfinite(x) and x>=0 for x in m),'Margins: left,top,right,bottom. PDF points or PNG pixels, no guessed trims.')
    return m
def ratio(w,h,wh):
    must(min(w,h)>0 and abs(w/h*wh[1]/wh[0]-1)<.0025,
         f'Export is {w:g} × {h:g}. Expected aspect ratio {wh[0]} × {wh[1]}. Check PDF CropBox or explicit white margins. No stretching.')
def rgb(f):
    with Image.open(f)as im:
        if im.mode=='RGB':return im.copy()
        if im.mode=='RGBA' or 'transparency' in im.info:
            rgba=im.convert('RGBA')
            bg=Image.new('RGB',im.size,'white');bg.paste(rgba,mask=rgba.getchannel('A'))
            return bg
        return im.convert('RGB')
def pdf_meta(src,n):
    tool=resolve_tool('pdfinfo');must(tool,'pdfinfo required for PDF files')
    info=subprocess.check_output([tool,'-box','-f','1','-l',str(n),str(src)],text=True,errors='replace',env={**os.environ,'LC_ALL':'C'})
    def field(label):return next((v.split(':',1)[1].strip()for v in info.splitlines()if v.startswith(label+':')),'')
    must(int(field('Pages') or 0)==n,'PDF count mismatch: '+field('Pages')+' instead of '+str(n))
    sizes=[tuple(map(float,m))for m in re.findall(r'Page\s+\d+\s+size:\s*([\d.]+) x ([\d.]+)',info)]
    must(len(sizes)==n,'Could not read page geometry using pdfinfo')
    must(all(int(i)==0 for i in re.findall(r'Page\s+\d+\s+rot:\s*(\d+)',info)),'Export unrotated, one slide per page')
    return {'creator':field('Creator'),'producer':field('Producer'),'title':field('Title'),'sizes':sizes}
def render(src,n,out,wh,crop):
    src=Path(src).resolve(strict=True)
    meta={'input':str(src),'sha256':fingerprint(src,n),'format':'png'}
    l,t,r,b=crop
    if src.is_dir():
        imgs=png_list(src,n)
        sizes=[]
        for f in imgs:
            with Image.open(f)as im:sizes.append(im.size)
        must(not any(z!=int(z) for z in crop),'PNG crop must be in whole pixels.')
    else:
        must(src.suffix.lower()=='.pdf','Provide a PowerPoint PDF or folder of PNG files.')
        info=pdf_meta(src,n);meta.update(info,format='pdf')
        sizes=info['sizes']
    for w,h in sizes:ratio(w-l-r,h-t-b,wh)
    must(all(abs(w-sizes[0][0])<.1 and abs(h-sizes[0][1])<.1 for w,h in sizes),'Inconsistent page sizes.')
    out.mkdir()
    if meta['format']=='pdf':
        tool=resolve_tool('pdftoppm');must(tool,'pdftoppm required for PDF files')
        w,h=sizes[0]
        size=[round(w*wh[0]/(w-l-r)),round(h*wh[1]/(h-t-b))]
        subprocess.run([tool,'-cropbox','-scale-to-x',str(size[0]),'-scale-to-y',str(size[1]),'-png',str(src),str(out/'s')],check=True,timeout=1200)
        imgs=png_list(out,n)
    dest=[]
    for i,(f,(w,h))in enumerate(zip(imgs,sizes),1):
        im=rgb(f)
        if any(crop):
            x=im.width/w;y=im.height/h
            bounds=[round(l*x),round(t*y),im.width-round(r*x),im.height-round(b*y)]
            px=np.asarray(im)
            a,c,d,e=bounds
            for band in [px[:c],px[e:],px[c:e,:a],px[c:e,d:]]:
                if band.size:must(float(np.mean(band.min(axis=-1)<232))<.001,'Nonblank material at crop boundary on slide '+str(i))
            im=im.crop(bounds)
        if im.size!=wh:im=im.resize(wh,Image.Resampling.LANCZOS)
        p=out/(f.name if meta['format']=='pdf' else 's-%03d.png'%i)
        if meta['format']!='pdf' or any(crop) or size!=list(wh):im.save(p)
        dest.append(p)
    must(meta['sha256']==fingerprint(src,n),'Export changed during comparison')
    return meta,dest
def encode(im):
    buf=io.BytesIO()
    if features.check('webp') and max(im.size)<16384:
        im.save(buf,format='WEBP',method=2,lossless=True);kind='webp'
    else:im.save(buf,format='PNG');kind='png'
    return 'data:image/'+kind+';base64,'+base64.b64encode(buf.getvalue()).decode('ascii')
def compare_px(ref,other):
    diff=ImageChops.difference(ref,other)
    delta=np.maximum.reduce([np.asarray(b) for b in diff.split()])
    small=np.asarray(other.resize((240,160),Image.Resampling.BOX))
    flat=bool(small.max(axis=(0,1)).astype(float).max()-small.min(axis=(0,1)).astype(float).min()<2 or
              (small.std(axis=(0,1)).max()<.5 and np.ptp(small,axis=(0,1)).max()<10))
    x0,y0=ref.size
    z=Image.fromarray(delta).resize((40,32),Image.Resampling.BOX)
    a=np.asarray(z,dtype=float);a=np.pad(a,((0,0),(1,1)),constant_values=0)
    peak=sum(a[:,i:i+40] for i in (0,1,2))
    y,x=np.unravel_index(peak.argmax(),peak.shape)
    w,h=.42,.36;xx=min(1-w,max(0,(float(x)+.5)/40-w/2));yy=min(1-h,max(0,(float(y)+.5)/32-h/2))
    metrics=dict(exact=not bool(delta.any()),changedPixels=int(np.count_nonzero(delta)),
                 over28Pct=round(float(np.mean(delta>28)*100),4),
                 meanPeakChannel=round(float(delta.mean()),4),blank=flat)
    return metrics,[xx,yy,w,h],delta
def page_count(p):
    if p.is_dir():return sum(1 for f in p.iterdir()if f.suffix.lower()=='.png' and not f.name.startswith('.'))
    tool=resolve_tool('pdfinfo');must(tool,'pdfinfo is required for PDF files')
    raw=subprocess.check_output([tool,str(p.resolve())],text=True,errors='replace',env={**os.environ,'LC_ALL':'C'})
    return int(next(x.split(':',1)[1].strip()for x in raw.splitlines()if x.startswith('Pages:')))

def prior(args,n,root,wh,crop):
    if not args.previous:
        must(not (args.previous_map or args.previous_crop),'The previous export is missing')
        return None,None,[None]*n
    count=page_count(args.previous)
    must(count>0,'Empty previous render')
    if args.previous_map:
        mapping=read_json(args.previous_map)
        if isinstance(mapping,dict):mapping=mapping.get('baseMap')
        must(isinstance(mapping,list) and len(mapping)==n,'One previous slide number or null per new slide required.')
        must(all(k is None or (type(k)is int and 1<=k<=count)for k in mapping),'Out-of-range previous slide')
        must(any(mapping),'No pages in common. Omit --previous.')
    else:
        must(n==count,'Page count changed. Provide --previous-map with explicit matches and null for insertions.')
        mapping=list(range(1,n+1))
    margins_=margins(args.previous_crop)if args.previous_crop else crop
    meta,paths=render(args.previous,count,root/'previous',wh,margins_)
    meta.update(pageMap=mapping,originalCount=count,margins=margins_,
                excluded=[i for i in range(1,count+1)if i not in mapping],pngSha256=[digest(f)for f in paths])
    return meta,[paths[x-1]if x else None for x in mapping],mapping

def record_path(x):
    return str(Path(x).resolve()) if x else None

def compare_all(args):
    job=args.job.resolve();src=read_json(job/'source.json');pages=src['slides'];n=len(pages)
    must(n>0,'Empty reference set')
    wh=tuple(pages[0]['pixelSize'])
    must(all(tuple(s['pixelSize'])==wh for s in pages),'Not all slides share a stable reference size')
    result=folder(args.out);focus=read_json(args.focus)if args.focus else {}
    deck=args.deck.resolve(strict=True)
    plan=args.plan.resolve(strict=True)if args.plan else None
    audit=inspect(deck,job,plan)
    write_json(result/'audit.json',audit);print(json_summary(audit),flush=True)
    must(audit['totals']['slides']==n,'Presentation and HTML have different slide counts')
    crop=margins(args.crop)
    meta,current=render(args.actual,n,result/'actual',wh,crop)
    old,past,order=prior(args,n,result,wh,crop)
    blocked=[]
    if args.renderer!='powerpoint' or re.search(r'libreoffice|impress|keynote|quicklook|preview',args.version or '',re.I):blocked.append('preview-only')
    if not (args.version or '').strip():blocked.append('missing-application-version')
    if args.open_result!='clean':blocked.append('repair-or-unknown')
    if meta['format']=='pdf':
        if 'powerpoint' not in (meta['creator']+' '+meta['producer']).lower():blocked.append('pdf-creator-unverified')
        if re.search(r'(\[repaired\]|\[복구됨\]|repair(?:ed)?\s*\])',meta['title'],re.I):blocked.append('repaired-document')
    if not audit['ok']:blocked.append('native-audit')
    if not plan:blocked.append('missing-plan')
    template=(HERE.parent/'references'/'viewer.html').read_text(encoding='utf-8')
    stats=dict(version=1,job=str(job),deck=str(deck),plan=record_path(plan),sourceSha256=digest(job/'source.json'),
               deckSha256=audit['sha256'],planSha256=digest(plan)if plan else None,renderer=args.renderer,
               application=args.version,opening=args.open_result,actual=meta,previous=old,margins=crop,
               resolution=wh,blockers=blocked,pages=[])
    review=dict(deckSha256=audit['sha256'],confirmedExport=False,confirmedWarnings=False,pages=[])
    headings=dict(name='Microsoft PowerPoint'if args.renderer=='powerpoint'else '사전 점검',version=args.version or '',
                  width=wh[0],height=wh[1],previous=bool(past),opening=args.open_result,sha256=audit['sha256'])
    imgs=result/'images.tmp'
    with imgs.open('x',encoding='utf-8')as handle:
        for idx,(s,f,objects)in enumerate(zip(pages,current,audit['pages'])):
            j=idx+1;reference=child(job,s['reference'])
            ref=rgb(reference);actual=rgb(f)
            metrics,box,delta=compare_px(ref,actual)
            if metrics['blank']:blocked.append('blank-slide-'+str(j))
            if meta['format']=='png' and (digest(reference)==meta['sha256'][idx] or metrics['exact']):blocked.append('same-reference-png-'+str(j))
            previous=None
            if past and past[idx]:
                before=rgb(past[idx])
                previous,_,_=compare_px(ref,before)
            if str(j)in focus:
                x,y,w,h=focus[str(j)]
                box=[x/s['width'],y/s['height'],w/s['width'],h/s['height']]
                must(min(box)>=0 and min(box[2:])>0 and box[0]+box[2]<=1.001 and box[1]+box[3]<=1.001,'Invalid focus for page '+str(j))
            pngs={'actual':digest(f),'reference':digest(reference)}
            if past and past[idx]:pngs['previous']=digest(past[idx])
            notes=[a['code']for k in ('errors','warnings')for a in audit[k]if a['page']==j]
            row=dict(n=j,priorPage=order[idx],title=s['title']or 'Slide '+str(j),metrics=metrics,previous=previous,box=box,native=objects,notes=notes,images=pngs)
            stats['pages'].append(row)
            review['pages'].append(dict(n=j,status='pending',note=''))
            # Lossless data only. Public viewer omits paths, responder notes and authoring inputs.
            tile={**row,'images':[encode(ref),encode(before) if past and past[idx] else None,encode(actual)]}
            if idx:handle.write(',\n')
            handle.write(json.dumps(tile,ensure_ascii=False,separators=(',',':')).replace('<',r'\u003c'))
            if j%10==0:print('Compared',j,'of',n,flush=True)
    status='실제 앱 렌더 · 전 장 검토 필요' if not blocked else '사전 확인 · 승인 조건 미충족'
    headings['status']=status
    html=template.replace('@@META@@',json.dumps(headings,ensure_ascii=False).replace('<',r'\u003c'))
    prefix,suffix=html.split('@@DATA@@')
    with (result/'compare.html').open('x',encoding='utf-8')as out,imgs.open(encoding='utf-8')as srcfile:
        out.write(prefix);shutil.copyfileobj(srcfile,out);out.write(suffix)
    imgs.unlink()
    stats['viewerSha256']=digest(result/'compare.html');stats['auditSha256']=digest(result/'audit.json')
    write_json(result/'evidence.json',stats)
    review['evidenceSha256']=digest(result/'evidence.json')
    write_json(result/'decisions.json',review)
    print(result/'compare.html')
    print('Blockers:',blocked or 'none. Review every slide, then run verify.')
    return 2 if any(b.startswith(('blank-slide','same-reference','native-audit','repaired-document'))for b in blocked) or (args.renderer=='powerpoint' and blocked)else 0


def finalize(args):
    root=args.review.resolve()
    e=read_json(root/'evidence.json');d=read_json(root/'decisions.json')
    must(d['evidenceSha256']==digest(root/'evidence.json'),'Evidence changed. Repeat the comparison.')
    problems=list(e['blockers']);n=len(e['pages'])
    if e['renderer']!='powerpoint' or e['opening']!='clean' or not e['application']:problems.append('no-clean-PowerPoint-export')
    if not e['plan'] or not e['planSha256']:problems.append('missing-object-plan')
    if d['deckSha256']!=e['deckSha256'] or digest(e['deck'])!=e['deckSha256']:problems.append('PPTX-changed')
    if digest(root/'compare.html')!=e['viewerSha256']:problems.append('viewer-changed')
    if digest(root/'audit.json')!=e['auditSha256']:problems.append('audit-changed')
    job=Path(e['job'])
    if digest(job/'source.json')!=e['sourceSha256']:problems.append('source-inventory-changed')
    src=read_json(job/'source.json');cfg=read_json(job/'input.json')
    if not Path(cfg['src']).is_file() or digest(cfg['src'])!=src['html']:problems.append('input-html-missing-or-changed')
    if src.get('base') and (not cfg.get('base') or not Path(cfg['base']).is_file() or digest(cfg['base'])!=src['base']):problems.append('input-pptx-missing-or-changed')
    for name,sha in src.get('inputs',{}).items():
        local=child(Path(cfg['src']).parent,name);recovered=child(job/'recovered',name)
        asset=local if local.is_file()else recovered
        if not asset.is_file() or digest(asset)!=sha:problems.append('changed-source-asset-'+name)
    if e.get('plan') and digest(e['plan'])!=e['planSha256']:problems.append('plan-changed')
    for name in ('actual','previous'):
        if not e[name]:continue
        origin=Path(e[name]['input'])
        count=e[name].get('originalCount',n)
        if fingerprint(origin,count)!=e[name]['sha256']:problems.append('render-changed-'+name)
        pngs=[digest(f)for f in png_list(root/name,count)]
        if e[name].get('pngSha256',pngs)!=pngs:problems.append('PNG-changed-'+name)
        mapping=e[name].get('pageMap',list(range(1,n+1)))
        for page,k in zip(e['pages'],mapping):
            if k is not None and pngs[k-1]!=page['images'][name]:problems.append('PNG-changed-'+name+str(page['n']))
    if d.get('confirmedExport')is not True:problems.append('confirm-exact-render-source')
    if d.get('confirmedWarnings')is not True:problems.append('review-warnings')
    if [x.get('n')for x in d['pages']]!=list(range(1,n+1)):problems.append('incomplete-decisions')
    for i,(pg,r) in enumerate(zip(e['pages'],d['pages']),1):
        if pg['n']!=i or pg['metrics']['blank']:problems.append('empty-or-misordered-page-'+str(i))
        if r['status']=='match' and pg['metrics']['exact'] and not pg['notes']:continue
        if r['status']!='accepted' or not isinstance(r.get('note'),str) or not r['note'].strip():problems.append('review-'+str(i))
    audit=inspect(e['deck'],job,e['plan'])
    if not audit['ok'] or audit!=read_json(root/'audit.json'):problems.append('repeated-audit')
    if problems:
        print('Not verified:',', '.join(dict.fromkeys(problems)))
        return 2
    verified={'deckSha256':e['deckSha256'],'application':e['application'],'pagesReviewed':n,
              'pixelExact':sum(1 for pg in e['pages']if pg['metrics']['exact']),
              'evidenceSha256':digest(root/'evidence.json'),'decisionsSha256':digest(root/'decisions.json')}
    path=root/'verified.json'
    if path.exists():must(read_json(path)==verified,'Review changed since prior approval. Repeat comparison in a new folder.')
    else:write_json(path,verified)
    print('Review complete.',json.dumps(verified,ensure_ascii=False))
    return 0

