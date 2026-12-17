"""Propose native text offsets using the exact export and measured DOM boxes."""
import math,copy
from pathlib import Path
import numpy as np
from runtime import child,digest,read_json,write_json,folder
from review import must,png_list,rgb
from inspect_pptx import norm,runs

def region(item):
    boxes=[r.get('bb') for p in item.get('ps',[]) for r in p.get('runs',[]) if r.get('bb') and str(r.get('t','')).strip()]
    if not boxes:return
    return (min(x for x,y,w,h in boxes),min(y for x,y,w,h in boxes),
            max(x+w for x,y,w,h in boxes),max(y+h for x,y,w,h in boxes))
def mask(arr):
    # Estimate the local paper color instead of assuming black on white.
    pixels=np.concatenate((arr[0],arr[-1],arr[:,0],arr[:,-1]))
    bg=np.median(pixels,axis=0)
    if np.max(np.median(abs(pixels-bg),axis=0))>15:return
    contrast=np.max(abs(arr.astype('float32')-bg.astype('float32')),axis=-1)
    m=float(np.percentile(contrast,97))
    if m<36:return
    return np.clip((contrast-9)/(m-9),0,1)
def displacement(src,ppt,bounds,scale,limit):
    sx,sy=scale
    x0,y0,x1,y1=bounds
    l=max(0,int(x0*sx)-1);t=max(0,int(y0*sy)-1)
    r=min(src.shape[1],math.ceil(x1*sx)+1);b=min(src.shape[0],math.ceil(y1*sy)+1)
    step=max(1,round(min(sx,sy)*limit))
    if not (step<=min(l,t,src.shape[1]-r,src.shape[0]-b) and r-l>=max(7,step) and b-t>=7 and (b-t)*(r-l)<800000):return
    a=mask(src[t:b,l:r]);p=mask(ppt[t-step:b+step,l-step:r+step])
    if a is None or p is None:return
    n=np.sum(a*a)
    if n<15 or n>a.size*.56:return
    # Linear cross-correlation for every possible translation within the margin.
    shape=(p.shape[0]+a.shape[0]-1,p.shape[1]+a.shape[1]-1)
    dot=np.fft.irfft2(np.fft.rfft2(p,s=shape,axes=(0,1))*np.fft.rfft2(a[::-1,::-1],s=shape,axes=(0,1)),s=shape,axes=(0,1))
    h,w=a.shape
    corr=dot[h-1:p.shape[0],w-1:p.shape[1]]
    sat=np.pad(np.cumsum(np.cumsum(p*p,axis=0,dtype='float64'),axis=1),((1,0),(1,0)))
    energy=sat[h:,w:]-sat[:-h,w:]-sat[h:,:-w]+sat[:-h,:-w]
    score=2*corr/np.maximum(n+energy,1)
    yy,xx=np.unravel_index(np.argmax(score),score.shape)
    best=float(score[yy,xx]);current=float(score[step,step])
    dx,dy=(step-int(xx))/sx,(step-int(yy))/sy
    # A peak at the search boundary is ambiguous. Keep it for human inspection.
    reliable=best>=.70 and best-current>.045 and 0<xx<step*2 and 0<yy<step*2
    return dict(dx=round(dx,4),dy=round(dy,4),alignment=round(current,4),best=round(best,4),reliable=bool(reliable))
def apply_shape(q,move,W,H):
    x,y,w,h=q['box']
    if q.get('bg')or q.get('line')or q.get('rotation')or q.get('field'):return False
    x+=move['dx'];y+=move['dy']
    if min(x,y,W-x-w,H-y-h)<-.01:return False
    q['box']=[round(x,4),round(y,4),w,h]
    return True
def apply_cell(cell,move):
    top,right,bottom,left=cell.get('pad',[0,0,0,0])
    dx,dy=move['dx'],move['dy']
    if min(top+dy,right-dx,bottom-dy,left+dx)<0:return False
    cell['pad']=[round(v,4)for v in (top+dy,right-dx,bottom-dy,left+dx)]
    return True
def calibrate(args):
    review=args.review.resolve()
    e=read_json(review/'evidence.json')
    must(e['plan'] and digest(e['plan'])==e['planSha256'] and digest(e['deck'])==e['deckSha256'],'Use an unchanged plan and PPTX')
    must(digest(review/'audit.json')==e['auditSha256'] and read_json(review/'audit.json')['ok'],'Fix native audit findings first')
    must(e['opening']!='repaired' and not any(b.startswith(('repaired-document','same-reference','blank-slide'))for b in e['blockers']),'Do not calibrate against blank, repaired or repeated source images')
    must(1<=args.radius<=12,'Use a 1–12 CSS px search radius')
    plan=read_json(e['plan']);job=Path(e['job'])
    must(isinstance(plan,dict) and plan.get('version')==1,'Use a general native plan with DOM source IDs.')
    must(digest(job/'source.json')==e['sourceSha256'],'Source inventory changed')
    meta=read_json(job/'source.json')
    n=len(plan['slides'])
    actuals=png_list(review/'actual',n)
    candidate=copy.deepcopy(plan)
    results=[];suggested=applied=0
    for idx,(page,source,row,f)in enumerate(zip(candidate['slides'],meta['slides'],e['pages'],actuals),1):
        ref=child(job,source['reference'])
        must(digest(ref)==row['images']['reference'] and digest(f)==row['images']['actual'],'Page render changed')
        a,b=np.asarray(rgb(ref)),np.asarray(rgb(f))
        scale=(a.shape[1]/source['width'],a.shape[0]/source['height'])
        byid={o['id']:o for o in source['items']}
        for q in page['items']:
            orig=byid.get(q.get('source'))
            if not orig:continue
            subitems=[]
            if q['k']=='shape' and q.get('ps') and orig['kind']=='text':subitems=[(q,orig,None)]
            elif q['k']=='table' and orig['kind']=='table':
                cells={(x['r'],x['c']):x for x in orig['cells']}
                for c in q['cells']:
                    key=(c['r'],c['c'])
                    if key in cells:subitems.append((c,cells[key],key))
            for part,src,cell in subitems:
                bb=region(src)
                if not bb or norm(runs(part))!=norm(runs(src)):continue
                move=displacement(a,b,bb,scale,args.radius)
                if not move or not (move['dx'] or move['dy']):continue
                did=False
                if move['reliable']:
                    suggested+=1
                    if args.apply:
                        did=apply_cell(part,move) if cell is not None else apply_shape(part,move,plan['width'],plan['height'])
                        applied+=int(did)
                results.append(dict(page=idx,id=orig['id'],cell=cell,box=bb,applied=did,**move))
    out=folder(args.out)
    write_json(out/'offsets.json',dict(renderer=e['renderer'],application=e['application'],deck=e['deckSha256'],moves=results))
    if args.apply:
        candidate.setdefault('calibration',[]).append(dict(renderer=e['renderer'],application=e['application'],sourceDeck=e['deckSha256'],moves=applied))
        write_json(out/'candidate.json',candidate)
    print('Renderer:',e['application'] or e['renderer'],'Proposals:',suggested,'Applied to a copy:',applied)
    print('Rebuild and re-export the copy in the same renderer. Check each change and revert regressions.')

