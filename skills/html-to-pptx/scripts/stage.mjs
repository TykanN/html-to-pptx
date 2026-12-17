import fs from 'node:fs/promises'
import path from 'node:path'
import {createRequire} from 'node:module'
import {pathToFileURL} from 'node:url'
const require=createRequire(import.meta.url)
const {Presentation,PresentationFile,FileBlob}=await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href)
const plan=JSON.parse(await fs.readFile('plan.json','utf-8'))
const input=plan.slides
const map=plan.baseMap||input.map(()=>null)
const useBase=Boolean(plan.baseMap&&plan.baseMap.some(Boolean))
const deck=useBase?await PresentationFile.importPptx(await FileBlob.load(process.argv[2])):Presentation.create({slideSize:{width:plan.width,height:plan.height}})
const old=deck.slides.items.slice()
const before=useBase?await deck.inspect({select:'$.slides[*]',include:['id','index','elements.id','elements.name','elements.kind']}):null
const slides=map.map(k=>k?old[k-1]:deck.slides.add(useBase?{layoutId:old[0].layout.id}:{}))
if(useBase){
 if(before.records.length!==old.length)throw Error('Base import was incomplete. Adapt import before remapping.')
 const discarded=before.records.filter((_,i)=>!map.includes(i+1)).map(s=>s.id)
 if(discarded.length)deck.delete(discarded)
 deck.slides.reorder(slides.map(s=>s.id))
}
const no={style:'solid',fill:'none',width:0}
function pos(a){return {left:a[0],top:a[1],width:Math.max(.001,a[2]),height:Math.max(.001,a[3])}}
const col=v=>!v?'none':v.length===4?'#'+v.slice(1).split('').map(a=>a+a).join(''):v
function points(sz){return Math.max(1,Math.round(sz*1.5)*.5)}
const line=l=>l?{style:l.style||'solid',fill:col(l.c),width:l.w}:no
function ps(arr){return arr.map(p=>({
   ...(p.bullet?{bulletCharacter:p.bullet,indent:-Math.round(p.hang*9525),marginLeft:Math.round(p.hang*9525),paragraphStyle:{bulletCharacter:p.bullet,bulletSizePercent:Math.round((p.buSz||100)*1000)}}:{}),
   spaceBefore:0,spaceAfter:Math.round((p.after||0)*75),
   runs:p.runs.map(r=>({run:r.t,style:{bold:!!r.b,italic:!!r.it,color:col(r.c||'#1A1A1A'),fontSize:points(r.sz||12)+'pt',typeface:r.lat||'Arial',characterSpacing:Math.round((r.ls??-.66)*75),...(r.u?{underline:'sng'}:{})}}))}))}
function buildChart(sl,q){
 const s=q.spec,t=s.type,isXY=t==='scatter'||t==='bubble',isBar=t.startsWith('bar')||t.startsWith('col')
 const cats=s.cats??s.series[0].vals.map((_,i)=>String(i+1))
 let series=s.series.map(z=>{
   const label=z.lab,pnts=(z.pcolors??[]).flatMap((color,idx)=>color?[{idx,fill:col(color),line:no}]:[])
   const c=col(z.color)
   const lab=label?{position:({t:'top',ctr:'center',outEnd:'outEnd',inEnd:'inEnd'})[label.pos]||'right',showValue:true,showSeriesName:!!label.ser,numberFormatCode:label.fmt||'General',numberFormatSourceLinked:false,textStyle:{fontSize:points(label.sz||12)+'pt',typeface:'Arial',bold:!!label.b,fill:col(label.c)}}:{showValue:false}
   return {name:z.name,values:z.vals,categories:cats,fill:z.nofill?'none':c,line:t==='line'||t==='scatter'?{style:'solid',width:z.lw,fill:c}:no,points:pnts,valuesFormatCode:z.fmt||'General',dataLabels:lab,
    ...(t==='bubble'?{xValues:z.xvals,bubbleSizes:z.sizes}:{}),...(t==='scatter'?{xValues:z.xvals}:{}),
    ...(t==='scatter'||t==='line'?{marker:{symbol:'circle',size:z.ms,fill:'#ffffff',line:{style:'solid',width:1.5,fill:c}}}:{})}
 })
 const axis={visible:false,line:no,majorGridlines:null,minorGridlines:null,tickLabelPosition:'none'}
 const cfg={position:pos(q.box),hasLegend:false,series,categories:cats,chartFill:'none',chartLine:no,plotAreaFill:'none',plotAreaLine:no,xAxis:axis,yAxis:{...axis,min:s.min??0,max:s.max??1},roundedCorners:false}
 if(isBar)cfg.barOptions={direction:t.startsWith('bar')?'bar':'column',grouping:t.endsWith('100')?'percentStacked':t.includes('stack')?'stacked':'clustered',gapWidth:Math.round(s.gap||0),overlap:s.overlap??0,varyColors:false}
 if(t==='line')cfg.lineOptions={smooth:false}
 if(t==='scatter')cfg.scatterOptions={style:'lineWithMarkers'}
 if(t==='bubble')cfg.bubbleOptions={scale:100,sizeRepresents:'area'}
 const res=sl.charts.add(isBar?'bar':t,cfg)
 return res
}
async function build(n,q,sl,j){
 let item,al={l:'left',r:'right',ctr:'center'}
 const key='n'+n+'-'+q.uid
 if(q.k==='table'){
  const table=sl.tables.add({rows:q.rows.length,columns:q.cols.length,...pos(q.box),columnWidths:q.cols})
  table.styleOptions={headerRow:false,bandedColumns:false,bandedRows:false,firstColumn:false,lastColumn:false,totalRow:false}
  table.borders.assign(no)
  for(let i=0;i<q.rows.length;i++)table.rows[i].height=q.rows[i]
  for (let c of q.cells){
   const cell=table.getCell(c.r,c.c)
   if(c.ps.length)cell.value=ps(c.ps)
   cell.fill=col(c.fill)
   if(c.rs>1||c.cs>1)table.merge({startRow:c.r,endRow:c.r+(c.rs??1)-1,startColumn:c.c,endColumn:c.c+(c.cs??1)-1})
  }
  item=table
 } else if(q.k==='chart')item=buildChart(sl,q)
 else if(q.k==='image'){
  const bytes=await fs.readFile(path.join(process.argv[3],q.im))
  item=sl.images.add({blob:bytes,contentType:q.mime,alt:q.name,fit:'contain',position:pos(q.box)})
 } else {
  let geometry=q.geom||(q.k==='line'?'line':q.rad?'roundRect':q.ps&&!q.bg&&!q.line?'textbox':'rect')
  const config={geometry,position:pos(q.box),name:key,fill:col(q.bg),line:line(q.line)}
  item=sl.shapes.add(config)
  if(q.ps){
   item.text.style={autoFit:'none',wrap:'none',insets:0,alignment:al[q.al]||'center',verticalAlignment:'middle'}
   item.text=ps(q.ps)
  }
 }
 item.name=key
 return [key,item.id,q.k]
}
const index=[]
for (let i=0;i<input.length;i++){
 const rec=input[i],sl=slides[i],n=i+1
 if(map[i]){
  const section=before.records[map[i]-1]
  const unwanted=section.elements
  if(unwanted.length)deck.delete(unwanted.map(el=>el.id))
 }
 sl.background.fill=rec.bg||'#FFFFFF'
 let ids=[]
 for(let j=0;j<rec.items.length;j++){
  try{ids.push(await build(n,rec.items[j],sl,j))}
  catch(e){console.error('slide',n,'element',j,rec.items[j].k,e.message);throw e}
 }
 console.log(n,sl.id,ids.length)
 index.push(ids)
}
await fs.writeFile('stage_index.json',JSON.stringify(index))
await (await PresentationFile.exportPptx(deck)).save('stage.pptx')
console.log('Exported')

