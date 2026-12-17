/* Offline conversion of a local HTML document to a source inventory.
   The virtual origin is handled in memory. No server, external requests or shared profile. */
'use strict'
const fs=require('node:fs'),path=require('node:path'),crypto=require('node:crypto')
const {chromium}=require('playwright'),{chromiumPath}=require('./browser.cjs')
const cfg=JSON.parse(fs.readFileSync(process.argv[2],'utf8'))
const base=fs.realpathSync(path.dirname(cfg.src)),root=cfg.root
const recover=path.join(root,'recovered'),art=path.join(root,'art')
const origin='https://deck.invalid',entry=origin+'/__document__.html'
const types={'.png':'image/png','.jpg':'image/jpeg','.jpeg':'image/jpeg','.webp':'image/webp','.gif':'image/gif','.bmp':'image/bmp','.svg':'image/svg+xml','.css':'text/css','.woff':'font/woff','.woff2':'font/woff2','.ttf':'font/ttf','.otf':'font/otf','.js':'text/javascript','.json':'application/json'}
const sha=b=>crypto.createHash('sha256').update(b).digest('hex')
const blocked=new Set(),miss=new Set(),faults=new Set(),artMap=new Map(),inputs={}
function inside(r,relative){
 const p=path.resolve(r,relative)
 if(!p.startsWith(r+path.sep)||!fs.existsSync(p))return
 const real=fs.realpathSync(p)
 if(!real.startsWith(r+path.sep)||!fs.statSync(real).isFile())return
 return real
}
function keep(url,body,mime){
 const ext={'image/png':'png','image/jpeg':'jpg','image/gif':'gif','image/bmp':'bmp','image/webp':'webp'}[mime]
 if(!ext)return
 const hash=sha(body),name='art/'+hash+'.'+ext
 if(!fs.existsSync(path.join(root,name)))fs.writeFileSync(path.join(root,name),body,{flag:'wx'})
 artMap.set(url,{im:name,sha256:hash})
}
function resolveAsset(o){
 const u=o.url
 if(u?.startsWith('data:')&&!artMap.has(u)){
  const m=u.match(/^data:(image\/[\w.+-]+);base64,(.*)$/s)
  if(m)keep(u,Buffer.from(m[2],'base64'),m[1])
 }
 if(artMap.has(u))Object.assign(o,artMap.get(u))
 if(u)o.url=u.startsWith('data:')?'inline':u.startsWith(origin)?decodeURIComponent(new URL(u).pathname).slice(1):'unresolved'
}
function relURL(url){return decodeURIComponent(new URL(url).pathname).slice(1)}
async function run(){
 fs.mkdirSync(art,{recursive:true})
 const exe=chromiumPath()
 if(!exe)throw Error('Set PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH to an installed Chromium executable.')
 const browser=await chromium.launch({executablePath:exe,headless:true})
 try{
  const page=await browser.newPage({offline:true,viewport:{width:cfg.width,height:cfg.height},deviceScaleFactor:cfg.scale,locale:'ko-KR',
    javaScriptEnabled:true,serviceWorkers:'block',reducedMotion:'reduce',colorScheme:'light',timezoneId:'UTC',acceptDownloads:false})
  page.setDefaultTimeout(20000)
  await page.context().route('**/*',async route=>{
   const req=route.request(),u=new URL(req.url())
   if(req.url()===entry&&req.resourceType()==='document'){
    const csp="default-src 'none'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; font-src 'self' data:; base-uri 'none'; connect-src "+(cfg.scripts?"'self'":"'none'")+"; script-src "+(cfg.scripts?"'self' 'unsafe-inline'":"'none'")
    return route.fulfill({status:200,body:fs.readFileSync(cfg.src),contentType:'text/html; charset=utf-8',headers:{'Content-Security-Policy':csp}})
   }
   if(u.origin!==origin||req.method()!=='GET'){blocked.add(u.origin);return route.abort()}
   let rel
   try{rel=relURL(req.url())}catch{return route.abort()}
   const ext=path.extname(rel).toLowerCase(),mime=types[ext]
   if(!mime||rel.includes('\0')||(!cfg.scripts&&['.js','.json'].includes(ext))){blocked.add(rel.slice(0,128));return route.abort()}
   const disk=inside(base,rel)||inside(recover,rel)
   if(!disk){miss.add(rel);return route.fulfill({status:404,body:''})}
   const body=fs.readFileSync(disk);inputs[rel]=sha(body)
   if(mime.startsWith('image/'))keep(req.url(),body,mime)
   return route.fulfill({status:200,body,contentType:mime})
  })
  page.on('pageerror',e=>faults.add(String(e).slice(0,140)))
  page.on('console',m=>{const s=m.text();if(m.type()==='error'&&s.includes('Content Security Policy'))blocked.add('CSP · '+s.split('?')[0].slice(0,110))})
  await page.goto(entry,{waitUntil:'load'})
  if(process.env.HTML_PPTX_DEBUG)console.log('loaded local document')
  await page.addStyleTag({content:'*,*::before,*::after{animation:none!important;transition:none!important;caret-color:transparent!important}html{scroll-behavior:auto!important}'})
  if(cfg.settle>0)await page.waitForTimeout(Math.min(30000,cfg.settle))
  const selector=cfg.selector||await page.evaluate(()=>{
   const options=['section.s','[data-pptx-slide]','.reveal .slides > section','.slide','[data-slide]','section.page','.page','body > section','main > section','body > article']
   return options.find(s=>document.querySelector(s))||null
  })
  if(!selector)throw Error('No clear slide boundaries. Pass --selector and the intended CSS viewport.')
  if(cfg.trim)await page.addStyleTag({content:'html,body{padding:0!important;margin:0!important}'+selector+'{margin:0!important}'})
  const sections=page.locator(selector),n=await sections.count()
  if(!n)throw Error('No matches for '+selector)
  const missingImages=await page.evaluate(async()=>{
   const imgs=[...document.images]
   await Promise.all(imgs.map(async im=>{im.loading='eager';try{await im.decode()}catch{}}))
   await document.fonts.ready;return imgs.filter(im=>im.currentSrc&&!im.naturalWidth).map(im=>im.currentSrc.split('?')[0].slice(0,100))
  })
  if(process.env.HTML_PPTX_DEBUG)console.log('loaded fonts and images',selector,n)
  const m=await sections.evaluateAll(measure)
  if(process.env.HTML_PPTX_DEBUG)console.log('measured layout')
  const meta={version:1,html:cfg.sha256,base:cfg.baseSha256,browser:browser.version(),selector,viewport:[cfg.width,cfg.height],scale:cfg.scale,
   slides:m,missing:[...miss],blocked:[...blocked],errors:[...faults],missingImages,inputs}
  for(const p of m){
   for(const o of p.items)if(o.kind==='image'||o.url)resolveAsset(o)
  }
  const canRecover=miss.size&&cfg.base&&!fs.existsSync(recover)
  if(!canRecover){
   for(let i=0;i<n;i++){
    const slide=sections.nth(i),record=m[i]
    if(record.width<1||record.height<1)continue
    await slide.evaluate(e=>e.scrollIntoView({block:'start',inline:'start',behavior:'instant'}))
    const b=await slide.boundingBox()
    if(!b||Math.abs(b.width-record.width)>.1||Math.abs(b.height-record.height)>.1)throw Error('Unstable layout on slide '+(i+1))
    const target='reference/s-'+String(i+1).padStart(3,'0')+'.png'
    const buf=await (b.x>=-.01&&b.y>=-.01&&b.x+b.width<=cfg.width+.01&&b.y+b.height<=cfg.height+.01 ?
     page.screenshot({clip:{x:Math.max(0,b.x),y:Math.max(0,b.y),width:b.width,height:b.height},scale:'device',animations:'disabled'}) :
     slide.screenshot({scale:'device',animations:'disabled'}))
    const size=[buf.readUInt32BE(16),buf.readUInt32BE(20)]
    if(Math.abs(size[0]-b.width*cfg.scale)>3||Math.abs(size[1]-b.height*cfg.scale)>3)throw Error('Screenshot clipping on page '+(i+1)+'. Increase --viewport.')
    fs.writeFileSync(path.join(root,target),buf,{flag:'wx'})
    Object.assign(record,{reference:target,referenceSha256:sha(buf),pixelSize:size})
   }
  }
  fs.writeFileSync(path.join(root,'source.json'),JSON.stringify(meta,null,1))
  console.log(n+' sections · '+miss.size+' missing resources · Chromium '+meta.browser)
 }finally{await Promise.all(browser.contexts().map(c=>c.close().catch(()=>{})));await browser.close()}
}

function measure(sections){
 const R=n=>Math.round(n*1000)/1000,N=s=>parseFloat(s)||0
 const color=v=>{
  const b=v&&v.match(/[\d.]+/g)
  if(!b||b.length<3||+b[3]===0)return null
  return '#'+b.slice(0,3).map(i=>Math.round(+i).toString(16).padStart(2,'0')).join('').toUpperCase()
 }
 function borders(c){
  const out={}
  for(let which of ['Top','Right','Bottom','Left']){
   const w=N(c['border'+which+'Width']),v=color(c['border'+which+'Color']),ds=c['border'+which+'Style']
   if(w&&v&&ds!=='none')out[which[0].toLowerCase()]={w,c:v,style:ds}
  }
  return out
 }
 const pad=c=>['Top','Right','Bottom','Left'].map(side=>N(c['padding'+side]))
 const font=c=>({lat:c.fontFamily.split(',')[0].replace(/['"]/g,'').trim(),families:c.fontFamily,
  sz:N(c.fontSize),b:+c.fontWeight>=550,it:c.fontStyle!=='normal',c:color(c.color),u:c.textDecorationLine.includes('underline'),
  ls:N(c.letterSpacing),lh:N(c.lineHeight)||N(c.fontSize)*1.2,sup:c.verticalAlign==='super'})
 const al=c=>({center:'ctr',right:'r',end:'r',justify:'just'}[c.textAlign]||'l')
 const isInline=e=>['inline','contents'].includes(getComputedStyle(e).display)&&!['svg','img','canvas','math'].includes(e.localName)&&!e.dataset.kind
 const allSections=new Set(sections)
 return sections.map((s,i)=>{
  const base=s.getBoundingClientRect(),items=[],issues=[],fonts=new Set(),cs=getComputedStyle(s)
  const box=r=>[R(r.x-base.x),R(r.y-base.y),R(r.width),R(r.height)]
  const issue=(id,why)=>issues.push({id,why})
  const add=(id,k,r,rest)=>items.push({id,kind:k,box:box(r),...rest})
  if(!base.width||!base.height||cs.visibility!=='visible'||+cs.opacity===0)issue('page','hidden slide')
  if(s.parentElement?.closest('section')&&[...allSections].some(e=>e!==s&&e.contains(s)))issue('page','nested slide selection')
  function lines(el,nodes){
   const frags=[]
   function scan(n){
    if(n.nodeType===1){
     if(n.localName==='br'){frags.push({br:true});return}
     const style=getComputedStyle(n)
     if(style.display==='none'||style.visibility!=='visible')return
     for(const z of n.childNodes)scan(z)
     return
    }
    if(n.nodeType!==3||!n.data.length)return
    let c=getComputedStyle(n.parentElement),t=n.data,r=document.createRange()
    r.selectNodeContents(n)
    if(!r.getClientRects().length)return
    const fmt=font(c);fonts.add(fmt.families)
    const preserve=/^pre|break-spaces/.test(c.whiteSpace)
    function push(text,b){
     let str=preserve?text:text.replace(/[ \t\n\r]+/g,' ')
     if(b.width>0&&b.height>0&&str)frags.push({...fmt,t:str,bb:box(b)})
    }
    if(r.getClientRects().length===1){push(t,r.getBoundingClientRect());return}
    let start=0,top=null,run=''
    function flush(end){
      if(!run)return
      const q=document.createRange();q.setStart(n,start);q.setEnd(n,end);push(run,q.getBoundingClientRect())
    }
    for(let z=0;z<t.length;){
     const ch=String.fromCodePoint(t.codePointAt(z))
     r.setStart(n,z);r.setEnd(n,z+ch.length)
     const b=r.getBoundingClientRect()
     if(b.height&&top!==null&&Math.abs(top-b.top)>Math.max(1.5,fmt.sz*.42)){flush(z);start=z;run=''}
     if(b.height)top=b.top
     run+=ch;z+=ch.length
    }
    flush(t.length)
   }
   for(const n of nodes)scan(n)
   const rows=[]
   let force=false
   for(let f of frags){
    if(f.br){force=true;continue}
    const y=f.bb[1]+f.bb[3]/2
    let row=rows.at(-1)
    if(!row||force||Math.abs(y-row.mid)>Math.max(f.sz*.64,5)){
     row={runs:[],lh:f.lh,mid:y};rows.push(row)
    }
    row.runs.push(f);row.lh=Math.max(f.lh,row.lh);force=false
   }
   return rows.filter(row=>row.runs.some(z=>z.t.trim()))
  }
  function table(el,id){
   const rows=Array.from(el.rows),cells=[],taken=[],lefts=[],rights=[],heights=[],edges=[]
   rows.forEach((row,r)=>{
    let c=0;const rr=row.getBoundingClientRect()
    heights.push(R(rr.height));edges.push(rr.top)
    for(let td of row.cells){
     while(taken[r]?.[c])c++
     const rs=td.rowSpan||rows.length-r,cc=td.colSpan,b=td.getBoundingClientRect(),ct=getComputedStyle(td)
     if(td.querySelector('img,svg,canvas,table,ol,ul,[data-kind]'))issue(id,'nested cell art, chart or list requires mapping')
     if(!b.width||!b.height)issue(id,'hidden cell')
     for(let ir=r;ir<r+rs;ir++)for(let ic=c;ic<c+cc;ic++){taken[ir]??=[];taken[ir][ic]=true}
     lefts[c]=b.left;rights[c+cc]=b.right
     const bg=color(ct.backgroundColor)||color(getComputedStyle(row).backgroundColor)||color(getComputedStyle(el).backgroundColor)
     cells.push({r,c,rs,cs:cc,box:box(b),fill:bg,al:al(ct),va:({'top':'t','bottom':'b'}[ct.verticalAlign]||'ctr'),
                 pad:pad(ct),sides:borders(ct),ps:lines(td,td.childNodes)})
     c+=cc
    }
   })
   if(!cells.length){issue(id,'empty table');return}
   const count=Math.max(...cells.map(v=>v.c+v.cs)),cuts=Array.from({length:count+1},(_,k)=>lefts[k]??rights[k])
   for(let j=1;j<count;j++)if(cuts[j]===undefined){
    let z=j+1;while(z<count&&cuts[z]===undefined)z++
    cuts[j]=cuts[j-1]+(cuts[z]-cuts[j-1])/(z-j+1)
   }
   const cols=cuts.slice(1).map((v,j)=>R(v-cuts[j])),rt=el.getBoundingClientRect()
   if(el.caption)issue(id,'map table caption as separate native text')
   if(getComputedStyle(el).borderCollapse!=='collapse'&&N(getComputedStyle(el).borderSpacing))issue(id,'non-collapsed table spacing')
   add(id,'table',rt,{cols,rows:heights,cells,name:el.getAttribute('aria-label')||el.id||'Table '+id})
  }
  function visit(el,id){
   if(['script','style','link','meta','template','noscript','title','br','source'].includes(el.localName))return
   const r=el.getBoundingClientRect(),c=getComputedStyle(el),tag=el.localName
   if(el.dataset.kind&&el.dataset.spec){
    try{
     const spec=JSON.parse(el.dataset.spec)
     const marks=[]
     if(el.dataset.kind==='chart'&&el.children.length&&['bar','column','col'].includes(spec.type)){
      for(const child of [...el.children]){
       const style=getComputedStyle(child),fill=color(style.backgroundColor),rect=child.getBoundingClientRect()
       if(style.display==='none'||style.visibility!=='visible'||+style.opacity===0)continue
       if(!fill||child.childElementCount||style.backgroundImage!=='none'){issue(id,'map complex chart marks and compare plot to DOM');marks.length=0;break}
       marks.push({box:box(rect),fill})
      }
     }
     if(el.dataset.kind==='chart'&&el.innerText?.trim()&&c.visibility==='visible'&&+c.opacity!==0)issue(id,'match embedded chart text to labels, categories and legend')
     add(id,'spec',r,{role:el.dataset.kind,spec,...(marks.length?{marks}:{}),visible:c.visibility==='visible'&&+c.opacity>0,cls:el.getAttribute('class')||''})
     if(!r.width||!r.height)issue(id,'zero-sized data spec')
     if(c.visibility!=='visible'||+c.opacity===0||c.pointerEvents==='none'&&el.childElementCount===0&&!el.textContent.trim())issue(id,'data overlay, reconcile decorative siblings and labels')
    }catch{issue(id,'invalid data-spec JSON')}
    return
   }
   if(c.display==='none'||c.visibility!=='visible'||+c.opacity===0)return
   const bg=color(c.backgroundColor),bd=borders(c),bgim=c.backgroundImage
   if(c.transform!=='none'&&!/^matrix\(1, 0, 0, 1, /.test(c.transform))issue(id,'transform needs measured native rotation or path')
   if(c.filter!=='none'||c.clipPath!=='none'||Number(c.opacity)!==1||c.maskImage&&c.maskImage!=='none')issue(id,'mask, opacity or filter')
   if(c.display==='grid'||c.display==='inline-grid'){
    if(el.children.length>=4)issue(id,'check if CSS grid is a semantic table')
   }
   for(let pseudo of ['::before','::after']){
    const pc=getComputedStyle(el,pseudo)
    if(!['none','normal'].includes(pc.content)&&pc.display!=='none')issue(id,'map generated content '+pseudo+' '+pc.content.slice(0,36))
   }
   if(tag==='table'){table(el,id);return}
   if(['svg','canvas','math','iframe','video','audio','object','embed','input','button','select','textarea'].includes(tag)){
    add(id,'special',r,{tag,desc:(el.getAttribute('aria-label')||el.textContent||'').slice(0,120)})
    issue(id,tag+' requires native reconstruction');return
   }
   if(tag==='img'){
    add(id,'image',r,{url:el.currentSrc||el.src,alt:el.alt,fit:c.objectFit,iw:el.naturalWidth,ih:el.naturalHeight})
    return
   }
   if(bgim!=='none'){
    const u=bgim.match(/^url\(["']?([^"']+)["']?\)$/)?.[1]
    add(id+'.bg','background',r,{url:u||'',css:u?'image':bgim.slice(0,180)});issue(id,'background artwork or gradient')
   }
   if((bg&&el!==s||Object.keys(bd).length)&&r.width>0&&r.height>0){
    add(id+'.box','box',r,{bg,bd,rad:c.borderTopLeftRadius})
   }
   if(c.textTransform!=='none'&&el.childNodes.length)issue(id,'check text-transform')
   if((c.overflow==='hidden'||c.overflow==='clip')&&(el.scrollHeight>el.clientHeight+2||el.scrollWidth>el.clientWidth+2))
    issue(id,'source overflow or intentional crop')
   let group=[],idx=0
   function flush(){
    const q=lines(el,group);group=[]
    if(!q.length)return
    const ls=tag==='li'&&c.listStyleType!=='none'
    const marker=ls?c.listStyleType:null
    const ol=ls&&el.parentElement?.localName==='ol'
    const ordinal=ol?el.parentElement.start+Array.from(el.parentElement.children).filter(e=>e.localName==='li').indexOf(el):0
    if(ls&&el.parentElement?.hasAttribute('reversed')||el.hasAttribute('value')&&ol)issue(id,'explicit list numbering')
    const rec=box(r),nested=el.children.length&&Array.from(el.children).some(x=>!isInline(x))
    const pad0=pad(c);const left=rec[0]+pad0[3]+N(c.borderLeftWidth),right=rec[0]+rec[2]-pad0[1]-N(c.borderRightWidth)
    const minX=Math.min(...q.flatMap(l=>l.runs.map(x=>x.bb[0]))),maxX=Math.max(...q.flatMap(l=>l.runs.map(x=>x.bb[0]+x.bb[2])))
    const y0=q[0].mid-q[0].lh/2,y1=q.at(-1).mid+q.at(-1).lh/2
    const box0=[R(Math.min(left,minX)),R(y0),R(Math.max(right,maxX)-Math.min(left,minX)),R(y1-y0)]
    const inlineBox=nested||c.display.includes('flex')||c.display.includes('grid')||c.textIndent!=='0px'
    if(inlineBox){box0[0]=R(minX);box0[2]=R(maxX-minX)}
    const markerStyle=getComputedStyle(el,'::marker')
    items.push({id:id+'.text'+idx++,kind:'text',tag,box:box0,ps:q,al:inlineBox?'l':al(c),marker,ordinal,
                   markerColor:color(markerStyle.color),markerSize:N(markerStyle.fontSize),listInside:c.listStylePosition==='inside'})
   }
   let k=0
   for(const n of el.childNodes){
    if(n.nodeType===3||n.nodeType===1&&isInline(n)&&!n.querySelector('img,svg,canvas,table,[data-kind]')){
     if(n.nodeType===1&&n.localName!=='br'){
      const ci=getComputedStyle(n)
      if(color(ci.backgroundColor)||Object.keys(borders(ci)).length||ci.backgroundImage!=='none')issue(id,'inline highlight needs editable geometry')
     }
     group.push(n)
    }else if(n.nodeType===1){flush();visit(n,id+'.'+k);k++}
   }
   flush()
  }
  visit(s,'s'+(i+1))
  const title=(s.querySelector('[data-title],h1,h2,.ttl,.title')?.innerText||s.getAttribute('aria-label')||s.dataset.title||'Slide '+(i+1)).trim()
  return {n:i+1,title,width:R(base.width),height:R(base.height),bg:color(cs.backgroundColor)||'#FFFFFF',fonts:[...fonts],items,issues}
 })
}
run().catch(e=>{console.error(e.message);process.exitCode=1})

