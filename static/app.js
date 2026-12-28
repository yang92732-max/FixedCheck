const cloud=document.documentElement.dataset?.mode==='public'

const $=s=>document.getElementById(s),esc=x=>String(x??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
let files,t,states,items,notes={},filter=1,page=0
const sides=['A','B'],options=(arr,v)=>arr.map((x,j)=>'<option value="'+j+'" '+(j===v?'selected':'')+'>'+esc(x)+'</option>').join('')
let en=false,step=-1
const L=(zh,english)=>en?english:zh
const txt=(zh,english)=>`<span lang="zh-CN">${zh}</span><span lang="en">${english}</span>`
function switchLang(){
 en=!en
 document.documentElement.lang=L('zh-CN','en')
 document.title='FixedCheck · '+L('Excel 明细核对','Excel reconciliation')
 $('lang').textContent=L('English','简体中文')
 $('local').textContent=cloud?L('公开演示 · 云端处理','Public demo · Cloud processing'):L('本地运行 · 文件仅在本机处理','Local processing only')
 if(step===0){$('err').textContent='';return translateUpload()}
 const skipped=$('skipOK')?.checked
 const pos=window.scrollY,opened=[...document.querySelectorAll('details:not(.proof details)')].map(d=>[d.open,...Array.from(d.querySelectorAll(".proof details"),x=>x.open)])
 ;[home,null,mapping,showPreview,()=>showProfile(),()=>summaryConfig(),results][step+1]()
 if(skipped&&$('skipOK'))$('skipOK').checked=true
 document.querySelectorAll('details:not(.proof details)').forEach((d,i)=>{
   d.open=!!opened[i]?.[0]
   if(d.open&&d.matches('.proofCard')){
     loadProof(d,[...document.querySelectorAll('.proofCard')].indexOf(d))
     d.querySelectorAll('details').forEach((child,k)=>child.open=!!opened[i][k+1])
   }
 })
 window.scrollTo(0,pos)
}
function demoGuide(n){
 if(demoMode!=='basic'||n<0)return ''
 const tips=L([
  '示例已选好工作表和范围，点击「确认结构并映射」继续。',
  '已按卡片编号对应两期资产。保留默认设置，点击「预览数据」。',
  '在「系统建议排除」中核实两表总计行后，点一次「确认排除所选记录」，再点「确认范围并预检」。',
  '示例故意保留了重复编号，稍后可查看冲突。点击「配置金额汇总」继续。',
  '勾选原值和净值，再点「开始核对」，即可对比两期金额。',
  '点击有差异的统计卡片，再点「查看字段」。可在原行填写核查意见，然后导出报告。'
 ],[
  'The demo sheets and ranges are ready. Select Confirm and map.',
  'Card number links the two years. Keep the defaults and choose Preview rows.',
  'Review both totals. Confirm exclusions once for both tables, then check the scope.',
  'The example includes duplicate identifiers for review. Continue to Configure totals.',
  'Select 原值 (cost) and 净值 (net value), then Compare now.',
  'Select the differences card and Inspect fields. Add a review note on the row, then export your report.'
 ])
 return `<div class=guide><strong>${L('基础示例','Quick Demo')}</strong><span>${tips[n]}</span></div>`
}
function render(n,title,desc,html){
 step=n
 const steps=L(['上传明细','字段映射','数据预览','匹配预检','金额汇总','核对结果'],['Upload','Map fields','Preview','Check keys','Totals','Results'])
 document.querySelector('nav').innerHTML=n<0?'':steps.map((x,i)=>`<span class="${i>n?'off':i===n?'now':''}"><b>${i<n?'✓':i+1}</b>${x}</span>`).join('<hr>')
 $('view').innerHTML=(title?`<h1>${title}</h1><p>${desc}</p>`:'')+(title?demoGuide(n):'')+html
 $('err').textContent=''
 window.scrollTo(0,0)
}
function goHome(){
 if(step<0||confirm(L('返回首页将清空本次配置和未导出的备注，继续吗？','Discard this session and any unexported notes?')))home()
}
async function api(path){
 $('err').textContent=L('处理中…','Processing…')
 $('view').inert=true
 try{
 const payload=path==='inspect'?{files}:{files,pairs,excluded,confirmed,summaryFields}
 if(path==='export')Object.assign(payload,{notes,lang:en?'en':'zh'})
 let r=await fetch('/'+path,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)})
 if(!r.ok)throw Error(message(await r.text()))
 $('err').textContent=''
 return path==='export'?await r.blob():await r.json()
 }finally{$('view').inert=false}
}
window.onunhandledrejection=e=>$('err').textContent=e.reason.message
function home(){
 $('local').textContent=cloud?L('公开演示 · 云端处理','Public demo · Cloud processing'):L('本地运行 · 文件仅在本机处理','Local processing only')
 const rows=[['FC-001','8,600','8,600','✓'],['FC-002','6,200','6,800','≠'],['FC-003','3,100','—','?']]
 render(-1,'','',`<div class="hero"><div><div class="eyebrow">EXCEL  /  ${L('双表核对','RECONCILIATION')}</div>
 <h1>${L('两份 Excel，<br>差异一目了然。','Two spreadsheets.<br>See what changed.')}</h1>
 <p>${L('对比两期固定资产台账，找出金额变化、编号冲突和单边记录。逐项核实后，导出带原始行号的 Excel 报告。','Compare fixed asset registers across years. Review changes, conflicting IDs and unmatched rows, then export an Excel report with source row numbers.')}</p>
 <button class="primary" onclick="upload()">${L('上传文件开始核对','Upload workbooks')}　→</button>
 </div><div class="sample"><div class="bar"><b>✓</b> ${L('差异对照','Field comparison')}<small>${L('示意','Illustration')}</small></div>
 <table><tr><th>ID</th><th>${L('A表金额','Amount A')}</th><th>${L('B表金额','Amount B')}</th><th></th></tr>
 ${rows.map(([id,a,b,s],i)=>`<tr><td>${id}</td><td>${a}</td><td>${b}</td><td><b class="tone${i}">${s}</b></td></tr>`).join('')}</table></div></div>
 <div class="bar"><h2>${L('体验示例','Try Demo')}</h2><small>${L('合成数据，无需上传文件','Synthetic data · No upload required')}</small></div>
 <div class="demos">${['basic','advanced'].map((key,i)=>`<button class="demo" onclick="start('${key}')"><span class="tile">0${i+1}</span><span>${i?L('复杂核对','Complex review'):L('基础核对','Basic comparison')}<small>${i?L('联合匹配、多候选、缺失编号与分段小计','Composite keys, candidates, missing IDs and subtotals'):L('首次使用推荐 · 跟随提示完成一次核对','Quick Demo · Guided first reconciliation')}</small></span><em>Try Demo →</em></button>`).join('')}</div>`)
}
function upload(){
 render(0,'','',`<h1>${txt('上传 Excel 明细','Upload workbooks')}</h1>
 ${cloud?`<div class="warning" role="note">${txt('本项目为公开作品集演示环境，上传的 Excel 文件将在云端服务器处理。请使用自行制作的测试数据，避免上传包含企业机密、个人信息或其他敏感内容的真实业务文件。','This is a public portfolio demo. Uploaded Excel files are processed on a cloud server. Please use sample or anonymised data. Do not upload confidential business information or personal data.')}</div>`:''}<p>${txt('每份 .xlsx 不超过 10 MB。请使用单行表头，每行一条记录。','One .xlsx per side, up to 10 MB each. Use one header row and one record per row.')}</p>
 <div class="row">${sides.map((s,i)=>`<section><h3>${s}${txt('表','')}　${i?txt('对照明细','Comparison'):txt('基准明细','Baseline')}</h3><input type=file accept=".xlsx" aria-label="${s}" id="f${i}" onchange="fileStatus(${i})"><div id="status${i}"></div></section>`).join('')}</div>
 <div class=actions><button onclick="home()">${txt('返回首页','Home')}</button><button class=primary onclick="start(false)">${txt('读取并检查表头','Read and check headers')} →</button></div>`)
 translateUpload()
}
function fileStatus(i){
 const file=$('f'+i).files[0]
 const ok=file&&/\.xlsx$/i.test(file.name)&&file.size>0&&file.size<=10000000
 $('status'+i).textContent=file?file.name+' · '+(ok?L('待解析','Ready'):L('请选择有效 .xlsx，限 10 MB','Choose a valid .xlsx up to 10 MB')):L('等待选择','No file selected')
 return ok
}
function translateUpload(){
 if($('f0')?.files) sides.forEach((_,i)=>fileStatus(i))
 else if(t)structure()
}
function structure(){
 render(0,L('确认数据结构','Confirm data layout'),L('检查工作表、表头和明细范围。请先整理交叉表、多级表头及复杂合并区。','Verify each range. Flatten cross-tabs, multi-level headers and complex merges first.'),
 `<div class=row>${t.map((o,i)=>`<section><h3>${sideName(i)}　${esc(o.name)}</h3>
 <p>${L('已读取','Read')} · ${Object.keys(o.rows).length} ${L('行','rows')} · ${o.formulas} ${L('个公式','formulas')}</p>
 <label>${L('工作表','Sheet')} <select onchange="sheet(${i},+this.value)">${options(o.sheets,o.sheet)}</select></label>
 <div>${['header','start','end'].map((k,j)=>`<label>${L(['表头','首行','末行'],['Header','Start','End'])[j]} <input id=${k}${i} type=number min=1 value=${files[i][k]||o[k]} oninput="range(${i},'${k}',+this.value)"></label>`).join(' ')}</div>
 <div class=columnList>${fieldList(i,o.titles.map((_,j)=>j))}</div>
 ${o.merged.length||!o.titles.some(Boolean)||new Set(o.titles.filter(Boolean)).size!==o.titles.filter(Boolean).length?`<mark>${L('发现合并区、空表头或重名列，请核实单行表头及范围。','Merged cells, missing headers or duplicate labels. Verify the range.')}</mark>`:''}
 </section>`).join('')}</div>
 <div class=actions><button onclick="upload()">${L('重选文件','Choose files')}</button><button onclick="inspect()">${L('重新读取范围','Reload range')}</button><button class=primary onclick="acceptLayout()">${L('确认结构并映射','Confirm and map')} →</button></div>`)
}
function range(i,k,v){
 const f=files[i]
 if(k==='header'&&f.start===f.header+1)f.start=v+1
 f[k]=v
 if(k==='header')$('start'+i).value=f.start
}
function sheet(i,j){
 Object.assign(files[i],{sheet:j,header:0,start:0,end:0})
 inspect()
}
async function acceptLayout(){
 if(files.some((f,i)=>['sheet','header','start','end'].some(k=>f[k]!==t[i][k]))){
   await inspect();$('err').textContent=L('范围已更新，请再次确认。','Range updated. Please confirm again.');return
 }
 mapping()
}
async function start(demo){
 files=await Promise.all(sides.map(async(s,i)=>{
 let f={sheet:0,header:0,end:0,demo,name:(demo==='advanced'?'advanced_':'')+s+'.xlsx'}
 if(!demo){
 let file=$('f'+i).files[0]
 if(!fileStatus(i))throw Error(s+' · '+L('请选择有效的 .xlsx 文件，每份限 10 MB','Choose a valid .xlsx up to 10 MB'))
 f.name=file.name
 f.data=await new Promise((ok,no)=>{let r=new FileReader();r.onerror=()=>no(Error(s+L(' 文件读取失败',' read failed')));r.onload=()=>ok(r.result.split(',')[1]);r.onerror=no;r.readAsDataURL(file)})
 }
 return f
 }))
 notes={};demoMode=demo;await inspect()
}
let pairs=[],demoMode=false,config=[],result
const storageKey='fixedcheck.columns.v3'
const amounts=/^(金额|原值|资产原值|原值人民币|累计折旧|净值|资产净值|净额|减值准备|历年累计折旧（人民币）|本年折旧（人民币）)$/
const aliases={'资产编号':'资产编码','卡片号':'卡片编号','资产原值':'原值','原值人民币':'原值','资产净值':'净值','历年累计折旧（人民币）':'累计折旧','本年折旧（人民币）':'本年折旧'}
const canonical=v=>Object.hasOwn(aliases,v)?aliases[v]:v
function resetConfig(){
 const b=t[1].titles.map(canonical)
 config=t[0].titles.map((title,a)=>{
  const n=canonical(title),j=b.indexOf(n)
  const mapped=n && j>=0 && b.lastIndexOf(n)===j && t[0].titles.map(canonical).filter(x=>x===n).length===1
  return {a,b:mapped?j:-1,key:false,kind:amounts.test(title)||(!/编号|编码|单号|ID|卡片号/i.test(title)&&mapped&&[t[0].kinds[a],t[1].kinds[j]].every(x=>x.n&&!x.s&&!x.d&&!x.b))?'number':'text'}
 })
}
async function inspect(){
 let obj=await api('inspect');({t,states}=obj);excluded=[[],[]];confirmed=false;resetViews()
 resetConfig()
 if(demoMode)config.forEach(c=>c.key=c.b>=0&&(t[0].titles[c.a]==='卡片编号'||demoMode==='advanced'&&t[0].titles[c.a]==='资产编码'))
 t.forEach((o,i)=>Object.assign(files[i],{header:o.header,start:o.start,end:o.end}))
 structure()
}
function saved(save){
 try{
  if(save){
   localStorage.setItem(storageKey,JSON.stringify({headers:t.map(v=>v.titles),config}))
   $('err').textContent=L('已保存字段偏好，不含行数据。','Saved column preferences only.')
  }else{
   const prefs=JSON.parse(localStorage.getItem(storageKey))
   if(!prefs||JSON.stringify(prefs.headers)!==JSON.stringify(t.map(v=>v.titles)))throw Error()
   config=prefs.config.map(({sum,...rest})=>rest);mapping()
  }
 }catch(e){$('err').textContent=save?L('无法保存设置','Could not save settings'):L('无对应表头设置，请手动映射。','No settings match these headers.')}
}
const sideName=i=>L(sides[i]+'表','Table '+sides[i])
function letter(j){
 let x=''
 for(j++;j>0;j=Math.floor((j-1)/26))x=String.fromCharCode(65+(j-1)%26)+x
 return x
}
function column(i,j,loc=true){
 const raw=t[i].titles[j],title=raw||L('未命名','Unnamed')
 return !loc&&raw&&t[i].titles.indexOf(raw)===t[i].titles.lastIndexOf(raw)?title:title+L('（Excel第'+letter(j)+'列）',' (Excel column '+letter(j)+')')
}
const standard=c=>c.label?.trim()||t[0].titles[c.a]||column(0,c.a)
function displayName(c,list=pairs){
 const name=standard(c)
 return list.some(x=>x.a!==c.a&&standard(x)===name)?name+L('〔A表：',' [A: ')+column(0,c.a)+L('〕',']'):name
}
function issueField(q){
 const i=sides.indexOf(q.side),j=t[i].cols.indexOf(q.field)
 return j<0?q.field:column(i,j)
}
// Summarize the selected source range without filtering or renumbering columns.
const inventories=new WeakMap()
function inventory(o){
 if(inventories.has(o))return inventories.get(o)
 const rows=Object.keys(o.rows||{})
 const list=o.titles.map((title,j)=>{
   const info={j,empty:false,n:0,samples:[],issues:0}
   if(title)return info
   for(const r of rows){
     const value=o.rows[r][j]?.trim()
     if(o.errors?.[r]?.[j]||o.formulaBlanks?.[r]?.includes(j))info.issues++
     else if(value){
       info.n++
       if(info.samples.length<2)info.samples.push(value.length>24?value.slice(0,24)+'…':value)
     }
   }
   info.empty=!info.n&&!info.issues
   return info
 })
 inventories.set(o,list)
 return list
}
function fieldInfo(i,j){
 const info=inventory(t[i])[j]
 if(t[i].titles[j]||info.empty)return ''
 return ' · '+info.n+L(' 个非空值',' populated')+(info.samples.length?' · '+info.samples.join(' / '):'')+
   (info.issues?' · '+info.issues+L(' 个结果需核实',' results to check'):'')
}
function fieldList(i,indices){
 const blank=[],shown=[]
 for(const j of indices){
   const info=inventory(t[i])[j]
   ;(info.empty?blank:shown).push(esc(column(i,j)+fieldInfo(i,j)))
 }
 return (shown.join(' / ')||'—')+(blank.length?`<details><summary>${L('空白字段','Blank columns')} (${blank.length})</summary>${blank.join(' / ')}</details>`:'')
}
function mappingTable(columns){
 return `<article><table><tr>${L(['标准字段（可编辑）','A表原始字段','B表原始字段','比较方式'],['Display label','A column','B column','Comparison']).map(x=>'<th>'+x+'</th>').join('')}</tr>
 ${columns.map(c=>{const k=c.a;return `<tr><td><input maxlength=80 aria-label="${L('标准名称','Label')} ${k+1}" value="${esc(c.label??t[0].titles[k])}" oninput="config[${k}].label=this.value;keyArea()"></td>
 <td>${esc(column(0,k,false))}<small>${esc(fieldInfo(0,k))}</small></td><td><select aria-label="${L('B表对应列：','Map B to: ')}${esc(column(0,k,false))}" onchange="changePair(${k},+this.value)"><option value="-1">${L('不映射','Skip')}</option>${options(t[1].titles.map((_,j)=>column(1,j,false)+fieldInfo(1,j)),c.b)}</select></td>
 <td><select aria-label="${L('类型','Type')} ${k+1}" onchange="config[${k}].kind=this.value"><option value=text>${L('文本','Text')}</option><option value=number ${c.kind==='number'?'selected':''}>${L('数值','Number')}</option></select></td></tr>`}).join('')}</table></article>`
}
function mapping(){
 const blank=config.filter(c=>inventory(t[0])[c.a].empty&&c.b<0)
 const active=config.filter(c=>!blank.includes(c))
 render(1,L('字段映射与匹配依据','Field mapping and keys'),L('将同一业务字段配对。标准名称仅用于展示，原始列及数据不会改变。','Pair equivalent columns. Custom labels only affect display.'),
 `<div class=bar><h2>01　${L('确认字段对应关系','Confirm column pairs')}</h2><small><button onclick="resetConfig();mapping()">${L('重置映射','Reset')}</button> <button onclick="saved(false)">${L('恢复设置','Restore')}</button> <button onclick="saved(true)">${L('保存设置','Save settings')}</button></small></div>
 ${mappingTable(active)}
 ${blank.length?`<details class=panel><summary>${L('A表空白字段','Blank columns in A')} (${blank.length})</summary>${mappingTable(blank)}</details>`:''}
 ${inventory(t[1]).some(x=>!t[1].titles[x.j])?`<div class=columnList>${L('B表无表头列','Unnamed columns in B')} · ${fieldList(1,inventory(t[1]).filter(x=>!t[1].titles[x.j]).map(x=>x.j))}</div>`:''}
 <p>${L('编号建议选文本以保留前导零。公式仅使用已保存的结果。','Use text for identifiers with leading zeros. Formulas use saved values only.')}</p>
 <h2>02　${L('选择匹配依据','Select matching keys')}</h2><div id=keys></div>
 <div class=actions><button onclick="structure()">${L('返回数据结构','Back to layout')}</button><button class=primary onclick="preview()">${L('预览数据','Preview rows')} →</button></div>`)
 keyArea()
}
function changePair(k,j){
 config[k].b=j
 if(j<0)config[k].key=false
 keyArea()
}
function keyArea(){
 const mapped=config.filter(c=>c.b>=0),keys=mapped.filter(c=>c.key)
 const skip=t.map((o,i)=>o.titles.map((_,j)=>j).filter((v,j)=>!mapped.some(c=>c['ab'[i]]===j)))
 $('keys').innerHTML=`<div class="chips">${mapped.map(c=>`<label><input type=checkbox ${c.key?'checked':''} onchange="config[${c.a}].key=this.checked;keyArea()"> ${esc(displayName(c,mapped))}</label>`).join('')}</div>
 ${new Set(mapped.map(standard)).size<mapped.length?'<div class=warning>'+L('标准名称重复，结果将附上A表原字段及列位置，配置保持不变。','Duplicate labels. Results will include the A source column without changing your settings.')+'</div>':''}
 <div class=info>${L('匹配依据','Match on')}　<strong>${keys.map(c=>esc(displayName(c,mapped))).join(' + ')||L('至少选择一项','Select at least one')}</strong>
 <br>${L('关联后比较全部 '+mapped.length+' 个已映射字段。缺失或重复组合进入待核查，未关联记录另查辅助线索。','Compare all '+mapped.length+' mapped fields. Incomplete or repeated keys go to review. Remaining rows are checked for possible links.')}</div>
 ${skip.some(x=>x.length)?`<div class=warning>${L('以下列不参与匹配及比较','Excluded from matching and comparison')}<br>${skip.map((x,i)=>sideName(i)+': '+fieldList(i,x)).join('<br>')}<br><label><input id=skipOK type=checkbox> ${L('确认跳过上述列','Confirm skipped columns')}</label></div>`:''}`
}
let configID=''
function preview(){
 const mapped=config.filter(c=>c.b>=0).map(c=>({...c,identifier:[t[0].titles[c.a],t[1].titles[c.b]].some(v=>['资产编码','卡片编号'].includes(canonical(v)))}))
 if(!mapped.some(c=>c.key))return fail(L('请至少选择一个匹配字段','Select at least one key'))
 if(new Set(mapped.map(c=>c.b)).size!==mapped.length)return fail(L('同一 B 列不能重复映射','Each B column can only be mapped once'))
 if($('skipOK')&&!$('skipOK').checked)return fail(L('请确认跳过未映射字段','Confirm the skipped columns'))
 if(configID!==JSON.stringify(mapped)){
   configID=JSON.stringify(mapped)
   summaryFields=[]
 }
 pairs=mapped
 prepareSuggestions()
 confirmed=false;showPreview()
}
function fail(msg){$('err').textContent=msg}
let summaryFields=[]
let excluded=[[],[]],confirmed=false,side=0,views=[]
function resetViews(){
 joint=false;suggestions=null
 side=0;configID='';summaryFields=[]
 views=sides.map(()=>({mode:0,page:0,size:20,q:'',row:'',pending:new Set(),recover:new Set()}))
}
function hint(o,r){
 const cells=o.rows[r],match=cells.map(x=>x.match(/合计|小计|总计|汇总/)).find(Boolean)
 if(match)return L('包含','Contains ')+'「'+match[0]+'」'
 if(o.hints[r])return L('只有一个数值','Only one numeric value')
 const actual=cells.filter(x=>x.trim())
 if(actual.length&&actual.every(x=>/^[+-]?[\d,]+(\.\d+)?$/.test(x.trim()))&&actual.length<o.titles.filter(Boolean).length)
   return L('仅有数值，缺少描述','Numbers only, no description')
 const ids=o.titles.map((v,i)=>['资产编码','卡片编号'].includes(canonical(v))?i:-1).filter(i=>i>=0)
 return ids.length&&ids.every(i=>!cells[i].trim())&&+r>=o.end-1?L('尾部缺少编号','Missing identifiers near end'):''
}
// Recommended rows are a draft. Manual selections and confirmed exclusions are separate.
let joint=false, suggestions=null
function prepareSuggestions(){
 if(suggestions)return
 suggestions=t.map((o,i)=>{
   const rows=Object.keys(o.rows).filter(r=>hint(o,r))
   return {rows,chosen:new Set(rows.filter(r=>!excluded[i].includes(r))),page:0,query:''}
 })
 joint=suggestions.some(s=>s.chosen.size)
}
function openScope(mode){
 joint=mode===1
 if(!joint){
   if(mode===2&&!excluded[side].length&&excluded[1-side].length)side=1-side
   for(const v of views)if(v.mode!==mode){v.mode=mode;v.page=0}
 }
 showPreview()
}
function scopeTabs(){
 const sizes=t.map((o,i)=>Object.keys(o.rows).length-excluded[i].length)
 const counts=[suggestions.reduce((n,s)=>n+s.rows.length,0),sizes[0]+sizes[1]+excluded[0].length+excluded[1].length,excluded[0].length+excluded[1].length]
 return `<div class="scopeFilters scopeNav">${[1,0,2].map((m,k)=>`<button aria-pressed="${joint?m===1:views[side].mode===m}" onclick="openScope(${m})">${L(['系统建议排除','全部记录','已排除'],['Suggested exclusions','All rows','Excluded'])[k]} <b>${counts[k]}</b></button>`).join('')}
 <strong>${L('有效记录','In scope')} · A ${sizes[0]} / B ${sizes[1]}</strong></div>`
}
function suggestedRows(i){
 const s=suggestions[i],o=t[i],skip=new Set(excluded[i])
 const q=s.query.trim().toLowerCase()
 const rows=s.rows.filter(r=>!q||r===q||o.rows[r].some(x=>x.toLowerCase().includes(q)))
 const pages=Math.ceil(rows.length/20)||1
 s.page=Math.min(s.page,pages-1)
 return `<h3>${sideName(i)}${L('建议排除',' · suggested exclusions')} · ${s.rows.length}</h3>
 <small>${esc(o.name)} / ${esc(o.sheets[o.sheet])}</small>
 ${s.rows.length?`<article><table><tr><th>${L('选择','Select')}</th><th>${L('原始行号','Excel row')}</th><th>${L('建议原因','Reason')}</th><th>${L('相关字段及内容','Source values')}</th></tr>
 ${rows.slice(20*s.page,20*s.page+20).map(r=>{
   const values=o.rows[r].map((x,j)=>x.trim()||o.errors[r]?.[j]?`<span>${esc(column(i,j,false))} · ${previewValue(o,r,j,x)}</span>`:'').join('')
   return `<tr><td>${skip.has(r)?L('已排除','Excluded'):`<input type=checkbox aria-label="${rowRef(i,r)}" ${s.chosen.has(r)?'checked':''} onchange="pickSuggestion(${i},'${r}',this.checked)">`}</td><td>${r}</td><td>${esc(hint(o,r))}</td><td>${values||'—'}</td></tr>`
 }).join('')}</table></article>${!rows.length?L('没有搜索结果','No results'):''}
 ${pages>1?`<div class=bar><button ${!s.page?'disabled':''} onclick="pageSuggestions(${i},-1)">${L('上一页','Previous')}</button>${s.page+1} / ${pages}<button ${s.page+1===pages?'disabled':''} onclick="pageSuggestions(${i},1)">${L('下一页','Next')}</button></div>`:''}`:`<p>${L('未发现明显的疑似汇总或非明细记录，可在全部记录中手动检查。','No suggestions. Review manually in All rows.')}</p>`}`
}
function pageSuggestions(i,delta){
 suggestions[i].page+=delta
 $('suggest'+i).innerHTML=suggestedRows(i)
}
function pickSuggestion(i,r,on){
 suggestions[i].chosen[on?'add':'delete'](r)
 suggestionImpact()
}
function pickAll(on){
 suggestions.forEach((s,i)=>{
   const skip=new Set(excluded[i])
   s.chosen=new Set(on?s.rows.filter(r=>!skip.has(r)):[])
   pageSuggestions(i,0)
 })
 suggestionImpact()
}
function suggestionImpact(){
 $('jointFeedback').textContent=''
 const [a,b]=suggestions.map(s=>s.chosen.size)
 const blocked=suggestions.some((s,i)=>s.chosen.size+excluded[i].length>=Object.keys(t[i].rows).length)
 $('jointImpact').innerHTML=`<strong role=status>${L('已选 '+(a+b)+' 条 · A表 '+a+' 条 / B表 '+b+' 条',(a+b)+' selected · A '+a+' / B '+b)}</strong>
 ${blocked?L('每张表至少保留一行。','Keep at least one row per table.'):''}
 <button class=primary onclick="commitSuggestions()" ${blocked||!(a+b)?'disabled':''}>${L('确认排除所选记录','Confirm exclusions')}</button>`
}
function commitSuggestions(){
 const add=suggestions.map((s,i)=>{
   const skip=new Set(excluded[i])
   return s.rows.filter(r=>s.chosen.has(r)&&!skip.has(r))
 })
 if(!add.some(rows=>rows.length)||add.some((rows,i)=>rows.length+excluded[i].length>=Object.keys(t[i].rows).length))return
 excluded=excluded.map((rows,i)=>rows.concat(add[i]))
 suggestions.forEach((s,i)=>{
   s.chosen.clear()
   add[i].forEach(r=>views[i].pending.delete(r))
 })
 confirmed=false
 showPreview()
 $('jointFeedback').textContent=L('已排除 '+(add[0].length+add[1].length)+' 条记录','Excluded '+(add[0].length+add[1].length)+' rows')+' · A '+add[0].length+' / B '+add[1].length
}
function scopeActions(){
 return `<div class=actions><button onclick="mapping()">${L('返回映射','Back to mapping')}</button><button class=primary onclick="preflight()">${L('确认范围并预检','Confirm scope and check keys')} →</button></div>`
}
function jointPreview(){
 render(2,L('确认核对范围','Confirm review scope'),L('请检查两表的合计、小计及其他疑似非明细行。默认勾选仅供建议，未经确认仍参与核对。','Review possible totals and non-detail rows in both tables. Checked rows stay in scope until confirmed.'),
 `<div id=scopeNav>${scopeTabs()}</div>
 <div class="bar jointBar"><button onclick="pickAll(true)">${L('全选两表建议','Select all suggestions')}</button><button onclick="pickAll(false)">${L('取消全选','Clear selection')}</button><div class=bar id=jointImpact></div></div>
 <div role=status id=jointFeedback></div>
 ${suggestions.map((s,i)=>`<div class=suggestions>${s.rows.length>20?`<input type=search placeholder="${sideName(i)} · ${L('行号或内容','Row or value')}" value="${esc(s.query)}" oninput="suggestions[${i}].query=this.value;suggestions[${i}].page=0;pageSuggestions(${i},0)">`:''}<div id=suggest${i}>${suggestedRows(i)}</div></div>`).join('')}
 ${scopeActions()}`)
 suggestionImpact()
}
function showPreview(){
 if(joint)return jointPreview()
 render(2,L('确认核对范围','Confirm review scope'),L('系统会自动识别可能属于合计行、小计行或其他非明细的记录。请检查系统建议，并勾选确认需要排除的记录。未经确认的记录仍会参与后续核对。','Review suggested totals, subtotals and other non-detail rows. Select rows and confirm exclusions. Unconfirmed rows stay in scope.'),
 `<div id=scopeNav></div><div class="bar tabs">${sides.map((s,i)=>`<button class="${side===i?'primary':''}" onclick="side=${i};showPreview()">${sideName(i)} ${L('预览','Preview')}　<span id="scope${i}">${Object.keys(t[i].rows).length-excluded[i].length}</span></button>`).join('')}<small>${esc(t[side].name)} / ${esc(t[side].sheets[t[side].sheet])}</small></div>
 <div id=stats></div><div class=bar>
 <input type=search placeholder="${L('原始行号','Row number')}" value="${esc(views[side].row)}" oninput="setFilter('row',this.value)">
 <input type=search placeholder="${L('搜索字段内容','Search values')}" value="${esc(views[side].q)}" oninput="setFilter('q',this.value)">
 <select aria-label="${L('每页','Rows per page')}" onchange="setFilter('size',+this.value)">${[20,50,100].map(n=>`<option value=${n} ${n===views[side].size?'selected':''}>${n} ${L('行 / 页','per page')}</option>`).join('')}</select></div>
 <div id=impact class=bar></div><div class=bar><div id=feedback role=status></div><small id=remaining></small></div><div id=grid></div>${scopeActions()}`)
 grid()
}
function setFilter(k,x){
 const v=views[side];v[k]=x;if(k!=='page')v.page=0;grid()
}
function grid(){
 const o=t[side],v=views[side],skip=new Set(excluded[side]),rows=Object.keys(o.rows),ids={},tips={}
 let seq=0
 for(const r of rows){
   if(!skip.has(r))ids[r]=sides[side]+'-'+String(++seq).padStart(4,'0')
   const msg=hint(o,r);if(msg)tips[r]=msg
 }
 const found=rows.filter(r=>(!v.mode||(v.mode===1?tips[r]:skip.has(r)))&&(!v.row.trim()||r===v.row.trim())&&(!v.q||o.rows[r].some(x=>x.toLowerCase().includes(v.q.toLowerCase()))))
 v.available=v.mode===2?found:found.filter(r=>!skip.has(r))
 const pages=Math.ceil(found.length/v.size)||1
 v.page=Math.min(v.page,pages-1)
 $('scope'+side).textContent=seq
 const count=Object.keys(tips).length
 if(suggestions)$('scopeNav').innerHTML=scopeTabs()
 $('stats').innerHTML=`<p class=scopeNotice>${sideName(side)} · ${L('全部记录','Rows')} ${rows.length} · ${L('系统建议排除','Suggested exclusions')} <b>${count}</b> · ${L('已排除','Excluded')} ${skip.size} · ${L('有效记录','In scope')} ${seq}</p>`
 $('feedback').textContent=''
 $('remaining').textContent=''
 const columnTypes=o.titles.map((_,j)=>pairs.find(p=>p['ab'[side]]===j)?.kind==='number'?'number':'sourceValue')
 const box=$('grid').querySelector?.('article')
 $('grid').innerHTML=`<article><table><tr><th>${v.mode===2?L('待恢复','Restore'):L('待排除','Select')}</th><th>Excel ${L('行','row')}</th><th>${L('范围','Scope')}</th><th>${L('提示原因','Reason')}</th>${o.titles.map((x,j)=>'<th class='+columnTypes[j]+'>'+esc(column(side,j))+'</th>').join('')}</tr>
 ${found.slice(v.page*v.size,(v.page+1)*v.size).map(r=>`<tr class="${ids[r]?'':'skip'}"><td>${skip.has(r)?`${v.mode===2?`<input type=checkbox aria-label="${L('选择恢复行','Select to restore row')} ${r}" ${v.recover.has(r)?'checked':''} onchange="toggleRow('${r}',this.checked)">`:''}<button onclick="restore('${r}')">${L('恢复','Restore')}</button>`:`<input type=checkbox aria-label="${L('选择行','Select row')} ${r}" ${v.pending.has(r)?'checked':''} onchange="toggleRow('${r}',this.checked)">`}</td><td>${r}</td><td><small>${ids[r]?L('已纳入','In scope'):L('已排除','Excluded')}</small></td><td><mark>${tips[r]||(skip.has(r)?L('手动排除','Manual exclusion'):'')}</mark></td>${o.rows[r].map((x,j)=>'<td class='+ columnTypes[j]+'>'+previewValue(o,r,j,x)+'</td>').join('')}</tr>`).join('')}</table></article>
 <div class="actions tabs"><small>${found.length} ${L('行','rows')}</small><button ${v.page?'':'disabled'} onclick="setFilter('page',${v.page-1})">${L('上一页','Previous')}</button>${v.page+1} / ${pages}<button ${v.page+1<pages?'':'disabled'} onclick="setFilter('page',${v.page+1})">${L('下一页','Next')}</button>
</div>`
 if(box){const newBox=$('grid').querySelector('article');newBox.scrollLeft=box.scrollLeft;newBox.scrollTop=box.scrollTop}
 impact()
}
function selection(v){return v.mode===2?v.recover:v.pending}
function impact(){
 const v=views[side],n=selection(v).size,remaining=Object.keys(t[side].rows).length-excluded[side].length-n
 const action=v.mode===2?
   `<strong>${L('已选 '+n+' 条待恢复',n+' selected to restore')}</strong><button class=primary ${!n?'disabled':''} onclick="restore(null,true)">${L('恢复所选','Restore selected')}</button>`:
   `<strong>${L('已选 '+n+' 条，排除后保留 '+remaining+' 条',n+' selected · '+remaining+' would remain')}</strong><button class=primary ${!n||remaining<1?'disabled':''} onclick="commit()">${L('确认排除所选记录','Confirm exclusions')}</button>`
 $('impact').innerHTML=` <button onclick="batch(true)">${L('全选筛选结果','Select all filtered')} (${v.available.length})</button><button onclick="batch(false)">${L('取消全选','Clear selection')}</button>
 ${excluded[side].length&&v.mode===2?`<button onclick="restore()">${L('恢复本表全部','Restore all on this side')}</button>`:''}${action}`
}
function toggleRow(r,on){
 selection(views[side])[on?'add':'delete'](r)
 $('feedback').textContent='';$('remaining').textContent=''
 impact()
}
function batch(on){
 const v=views[side],chosen=selection(v)
 if(on)v.available.forEach(r=>chosen.add(r));else chosen.clear()
 grid()
}
function commit(){
 const v=views[side],n=v.pending.size
 if(!n||n+excluded[side].length>=Object.keys(t[side].rows).length)return
 if(suggestions)for(const r of v.pending)suggestions[side].chosen.delete(r)
 excluded[side].push(...v.pending);v.pending.clear();confirmed=false;grid()
 $('remaining').textContent=sideName(side)+' · '+L('当前有效 ','In scope ')+$('scope'+side).textContent
 $('feedback').textContent=L('已排除'+n+'条记录',n+' rows excluded')
}
function restore(r,selected=false){
 const v=views[side],before=excluded[side].length
 excluded[side]=excluded[side].filter(x=>r?x!==r:selected&&!v.recover.has(x))
 if(r)v.recover.delete(r);else v.recover.clear()
 confirmed=false;grid()
 const n=before-excluded[side].length
 $('remaining').textContent=sideName(side)+' · '+L('当前有效 ','In scope ')+$('scope'+side).textContent
 $('feedback').textContent=L('已恢复'+n+'条记录',n+' rows restored')
}
const pct=(a,b)=>(a*100/b).toFixed(1)+'%'
const names=()=>pairs.filter(c=>c.key).map(c=>esc(displayName(c))).join(' + ')
let profile
async function preflight(){
 if(views.some(v=>v.recover.size))return fail(L('请先在已排除中恢复所选记录或取消全选。','Restore or clear your selection in Excluded first.'))
 if(views.some(v=>v.pending.size))return fail(L('仍有未确认的选择，请先确认排除或取消全选。','Confirm or clear pending selections on both sides.'))
 confirmed=true
 profile=await api('profile')
 showProfile()
}
function showProfile(){
 const r=profile
 const warnings=[]
 if(r.invalid)warnings.push(r.invalid+L(' 行匹配值缺失或无效',' missing or invalid key rows'))
 if(r.ambiguous)warnings.push(r.ambiguous+L(' 行涉及重复组合',' rows affected by duplicate keys'))
 if(!r.matched)warnings.push(L('没有双侧唯一且相同的组合','No common key is unique on both sides'))
 if(r.issues)warnings.push(L('质量提示 ','Quality alerts: ')+r.issues)
 render(3,L('匹配依据检查','Check matching keys'),names(),`
 <article><table class=profile><tr>${L(['表','匹配字段','有效范围行数','空值率','无效值','重复率','唯一有效行'],['Side','Key field','In scope','Blank rate','Invalid','Duplicate rate','Unique valid rows']).map(n=>'<th>'+n+'</th>').join('')}</tr>
 ${r.stats.map((group,i)=>group.map((x,j)=>`<tr><td>${sideName(i)}</td><td>${j===group.length-1?L('所选字段组合','Composite key'):esc(column(i,pairs.filter(p=>p.key)[j][sides[i].toLowerCase()]))}</td><td>${x.total}</td><td>${pct(x.blank,x.total)} (${x.blank})</td><td>${x.missing-x.blank}</td><td>${pct(x.repeated,x.total)} (${x.repeated})</td><td>${x.unique} / ${x.total}</td></tr>`).join('')).join('')}</table></article>
 <p>${L('重复率按重复组涉及的行数除以全部有效明细计算。仅完整且双侧唯一的组合可以关联。','Duplicate rate counts all members of repeated groups over in-scope rows. Only complete keys unique on both sides can link.')}</p>
 <h2>${L('可唯一关联 '+r.matched+' 对',r.matched+' pairs can be linked')}</h2>
 ${warnings.length?'<div class=warning>'+warnings.join(' · ')+'<br>'+L('核实缺失值或增加区分字段。重复或无效的组合不会强行配对。','Check missing values or add a distinguishing field. Invalid or repeated keys stay unlinked.')+'</div>':''}
 <div class=actions><button onclick="showPreview()">${L('返回预览','Back to preview')}</button><button onclick="mapping()">${L('调整字段','Edit mapping')}</button><button class=primary onclick="summaryConfig()">${L('配置金额汇总','Configure totals')} →</button></div>`)
}
const totalScope=()=>L(
 '汇总字段独立选择。统计全部有效核对记录，包括一致、有差异、不可比、冲突及A表和B表单边记录。已确认排除的记录（含合计行）不计。零值有效，空值不按零计，无效金额单独提示。',
 'Totals use separately selected fields and all confirmed rows, including identical, changed, unavailable, conflicting and unmatched rows on either side. Exclusions including removed subtotals are omitted. Zero counts, blanks are skipped and invalid amounts are flagged.')
function scopeTable(){
 const labels=L(['原始读取记录','确认排除记录','有效核对记录'],['Source rows','Confirmed exclusions','In-scope rows'])
 const sizes=t.map((o,i)=>[Object.keys(o.rows).length,excluded[i].length,result.stats[i][0].total])
 return `<article><table class=scope><tr><th>${L('核对范围','Scope')}</th><th>${sideName(0)}</th><th>${sideName(1)}</th></tr>${labels.map((label,k)=>`<tr><td>${label}</td>${sizes.map(values=>'<td>'+values[k]+'</td>').join('')}</tr>`).join('')}</table></article>
 <p>${L('原始读取包含所选区域的非空行，可能含小计或总计。原始读取 = 确认排除 + 有效核对。','Source rows are nonempty rows in the selected range, including possible totals. Source = excluded + in scope.')}</p>`
}
function summaryConfig(){
 const fields=pairs.map((c,i)=>c.kind==='number'?`<label><input type=checkbox onchange="toggleTotal(${i},this.checked)" ${summaryFields.includes(i)?'checked':''}> ${esc(displayName(c))}</label>`:'').join('')
 render(4,L('金额汇总','Optional totals'),L('按比较类型推荐数值字段。可多选或跳过，不影响匹配及差异比较。','Choose numeric fields or skip this step. Totals do not affect matching or differences.'),
 `<div class=chips>${fields||L('没有可汇总的数值列。','No numeric columns mapped.')}</div>
 <div class=info>${totalScope()}</div>
 <div class=actions><button onclick="showProfile()">${L('返回预检','Back to checks')}</button><button onclick="summaryFields=[];run()">${L('跳过汇总并核对','Skip totals and compare')}</button><button class=primary onclick="run()">${L('开始核对','Compare now')} →</button></div>`)
}
function toggleTotal(i,on){
 summaryFields=summaryFields.filter(n=>n!==i)
 if(on)summaryFields.push(i)
}
async function run(){
 result=await api('compare')
 items=result.items;expanded.clear();notes={};page=0;filter=0;results()
}
const key=d=>d.ids.join('/')
function message(s){
 if(!en)return s
 const words={'编号重复':'Duplicate identifier','编号格式冲突':'Identifier format collision','匹配字段为空':'Missing key field','匹配字段缺失或无效':'Missing or invalid key','无法解析为数值':'Invalid number','编号为空':'Missing identifier','不可汇总':'Unavailable','公式无可读结果，请在 Excel 中重新计算并保存':'Recalculate and save the workbook in Excel.','数据区域过大，请清理空行空列':'Sheet too large. Remove unused rows and columns.','请检查表头行、明细首行和末行':'Check the header and first and last data rows.','无法读取 .xlsx':'Cannot read this .xlsx workbook.','解压后超过 20 MB':'Uncompressed workbook exceeds 20 MB.'}
 if(words[s])return words[s]
 if(/^[AB] · /.test(s))return s.slice(0,4)+message(s.slice(4))
 if(s.includes('至少保留'))return s[0]+': Keep at least one row.'
 if(s.includes('组合重复'))return 'Duplicate key '+s.match(/\d+/g).join(' A / ')+' B'
 if(s.includes('Excel 错误值'))return s.replace('Excel 错误值','Excel error')
 if(s.includes('无效')&&s.includes(' 空 '))return s.replaceAll(' 空 ',' missing ').replaceAll('，无效 ', ', invalid ').replaceAll('；','; ')
 return /[一-龥]/.test(s)?'Check the workbook, selected range and mapping.':' '+s
}
const rowRef=(i,r)=>sideName(i)+L('第'+r+'行',' row '+r)
const source=(d,i)=>d['ab'[i]]?rowRef(i,d['ab'[i]]):'—'
function candidateGroups(candidates){
 const links=[]
 for(const i of [0,1]){
   const groups=new Map()
   for(const h of candidates){
     const row=h['ab'[i]]
     if(!groups.has(row))groups.set(row,new Set())
     groups.get(row).add(h['ab'[1-i]])
   }
   for(const [r,others] of groups)if(others.size>1){
     links.push(rowRef(i,r)+' → '+[...others].sort((a,b)=>a-b).map(x=>rowRef(1-i,x)).join(L('、',', ')))
   }
 }
 return links.length?`<div class=related><strong>${L('同一行有多个候选，请逐对核实','Multiple candidates for one row · review each pair')}</strong>${links.map(x=>'<div>'+esc(x)+'</div>').join('')}</div>`:''
}
function unit(i){
 return i===1||i===2||i===7?L('对','pairs'):i===3?L('行','rows'):i===4||i===5?L('条','records'):L('项','items')
}
const byRow=(x,y)=>(Number(x.a)||Infinity)-(Number(y.a)||Infinity)||(Number(x.b)||Infinity)-(Number(y.b)||Infinity)
const byIssue=(x,y)=>x.side.localeCompare(y.side)||Number(x.row)-Number(y.row)
function blankLabel(o,r,j){
 return o.formulaBlanks?.[r]?.includes(j)?L('公式结果为空','Blank formula result'):L('空值','Blank')
}
function previewValue(o,r,j,x){
 const error=o.errors[r]?.[j]
 if(error)return '<span class=invalid>'+L('不可比：','Unavailable: ')+esc(message(error))+'</span>'
 return x.trim()?esc(x):'<span class=blank>'+blankLabel(o,r,j)+'</span>'
}
function cell(d,i,c){
 const r=d['ab'[i]],j=c['ab'[i]]
 if(!r)return '—'
 const val=t[i].rows[r][j]
 const error=t[i].errors[r]?.[j]||d.issues?.find(q=>q.side===sides[i]&&q.field===t[i].cols[j]&&q.reason==='无法解析为数值')?.reason
 const raw=val.trim()?esc(val):''
 if(error)return '<span class=invalid>'+L('不可比：','Unavailable: ')+esc(message(error))+(raw?' ('+raw+')':'')+'</span>'
 return raw||'<span class=blank>'+blankLabel(t[i],r,j)+'</span>'
}
function state(d,k,c){
 if(!d.a||!d.b)return 'single'
 if(d.unknown.includes(k))return 'invalid'
 const blanks=[0,1].filter(i=>!t[i].rows[d['ab'[i]]][c['ab'[i]]].trim()).length
 if(blanks)return blanks===2?'bothBlank':'blank'
 return d.diff.includes(k)?'different':'same'
}
const stateName=code=>L({bothBlank:'双方为空',blank:'缺失',invalid:'不可比',different:'存在差异',same:'一致'},{bothBlank:'Both blank',blank:'Missing',invalid:'Unavailable',different:'Different',same:'Same'})[code]
function comparison(d,roles){
 const heads=L(['标准字段','A表原始字段','A表实际值','B表原始字段','B表实际值','状态'],['Field','Original A','Value A','Original B','Value B','Status'])
 if(roles)heads.push(L('判断用途','Evidence role'))
 return `<article><table class=compare><tr>${heads.map(x=>'<th>'+x+'</th>').join('')}</tr>${pairs.map((c,k)=>{
  const code=state(d,k,c)
  return `<tr class="${code}"><td>${esc(displayName(c))}</td>${[0,1].map(i=>`<td>${esc(column(i,c['ab'[i]]))}</td><td class="${c.kind}">${cell(d,i,c)}</td>`).join('')}<td class=status>${stateName(code)}</td>${roles?'<td>'+roles[k]+'</td>':''}</tr>`
 }).join('')}</table></article>`
}
function reviewReason(d){
 if(!d.group)return esc(message(d.reason))
 const fields=pairs.filter(c=>c.key).map(c=>esc(displayName(c)))
 const [a,b]=d.reason.match(/\d+/g)||[]
 if(!a||!b)return esc(message(d.reason))
 return fields.join(L('与',' + '))+L((fields.length>1?'组合':'')+'重复（A表 '+a+' 行，B表 '+b+' 行）',' repeated (A: '+a+', B: '+b+')')
}
const expanded=new Set()
let displayedRows=[]
function editReview(index,part,value){
 const id=key(displayedRows[index])
 ;(notes[id]??=[states[0],''])[part]=value
}
function inspectLabel(open){
 return open?L('收起字段','Collapse fields'):L('查看字段','Inspect fields')
}
function toggleFields(button){
 const panel=$(button.getAttribute('aria-controls')),open=panel.hidden
 const id=button.dataset.index===undefined?button.dataset.record:key(displayedRows[button.dataset.index])
 if(open)expanded.add(id);else expanded.delete(id)
 panel.hidden=!open
 button.setAttribute('aria-expanded',String(open))
 button.textContent=inspectLabel(open)
}
function detail(d,index){
 const open=expanded.has(key(d))
 return `<button class=inspectFields data-index="${index}" aria-controls="fields-${index}" aria-expanded="${open}" onclick="toggleFields(this)">${inspectLabel(open)}</button>`
}
function fieldPanel(d,index){
 const refs=[0,1].map(i=>{
   const r=d['ab'[i]]
   return r?sideName(i)+L('第'+r+'行',' row '+r):''
 }).filter(Boolean).join(' ↔ ')
 const single=!d.a||!d.b
 const title=!single?refs:(d.kind==='only'?
   (d.a?L('A表未匹配','Unmatched A'):L('B表未匹配','Unmatched B')):
   L('匹配冲突及待核查','Key conflicts and review'))+' · '+refs
 const basis=d.a&&d.b?L('关联依据','Linked by'):L('匹配字段（未建立唯一关联）','Key fields (no unique link)')
 return `<tr id="fields-${index}" class=fieldRow ${expanded.has(key(d))?'':'hidden'}><td colspan="8">
 <section class="fieldPanel${single?' oneSide':''}"><div class=fieldTitle><h3>${title}</h3><strong>${single?(d.kind==='review'?L('未建立唯一关联','No unique link'):L('无对应记录','No corresponding record')):L('关联记录详情','Linked record details')}</strong></div>
 <p>${single?(d.kind==='review'?reviewReason(d)+' · ':''):d.diff.length?L('已关联但存在差异 · ','Matched with differences · '):d.unknown.length?L('已关联，仅不可比 · ','Linked, not comparable · '):L('已关联且全部一致 · ','Matched, identical · ')}${basis} · ${names()}</p>
 <div class="fieldLine fieldHead">${L(['标准字段','A表实际值','B表实际值','比较结果'],['Field','Value A','Value B','Result']).slice(0,single?3:4).map(n=>'<strong>'+n+'</strong>').join('')}</div>
 ${pairs.map((c,k)=>{
   const code=state(d,k,c)
   return `<div class="fieldLine ${code}"><strong>${esc(displayName(c))}</strong>
   ${[0,1].map(i=>`<div class="valueBox ${c.kind}"><div class="${c.kind}">${cell(d,i,c)}</div><small>${sideName(i)} · ${esc(column(i,c['ab'[i]]))}</small></div>`).join('')}
   ${single?'':`<b class=status>${stateName(code)}</b>`}</div>`
 }).join('')}</section></td></tr>`
}
function classify(d){
 if(d.kind==='review')return 3
 if(d.kind==='only')return d.a?4:5
 return d.diff.length?2:d.unknown.length?7:1
}
function applyFilter(i,p=0){
 filter=i;page=p;results();$('records').scrollIntoView()
}
function leaveResults(){
 if(Object.values(notes).some(([s,n])=>s!==states[0]||n)&&!confirm(L('重新核对将清空标记和备注，建议先导出。继续吗？','Running again clears your notes. Export first. Continue?')))return
 confirmed=false;showPreview()
}
function amountNotes(quality){
 const counts=/^A 空 (\d+)，无效 (\d+)；B 空 (\d+)，无效 (\d+)$/.exec(quality)
 if(!counts)return esc(message(quality))
 return sides.map((side,i)=>{
  const blank=counts[1+2*i],invalid=counts[2+2*i]
  return L(side+'表空值记录：'+blank+'，无效值记录：'+invalid,
           'Table '+side+' · Blank: '+blank+', invalid: '+invalid)
 }).join('<br>')
}
function amountRow([i,a,b,delta,quality]){
 return '<tr><td>'+esc(displayName(pairs[i]))+'</td>'+[a,b,delta].map(x=>
   '<td class=number>'+esc(message(x))+'</td>').join('')+'<td>'+amountNotes(quality)+'</td></tr>'
}
function overview(){
 const totals=result.display_totals.map(([i])=>esc(displayName(pairs[i]))).join(' / ')
 const sizes=t.map((o,i)=>[sideName(i)+L('有效记录',' in scope'),result.stats[i][0].total+L(' 条',' rows')+' · '+L('已排除 ','Excluded ')+excluded[i].length])
 const facts=[...sizes,[L('匹配依据','Matched on'),names()],[L('比较字段','Fields compared'),pairs.length],[L('金额汇总字段','Summed fields'),totals||L('未选择','None')]]
 return `<dl class=overview>${facts.map(([label,value])=>`<div><dt>${label}</dt><dd>${value}</dd></div>`).join('')}</dl>
 <details class=panel><summary>${L('字段映射详情','Column mapping')} · ${pairs.length}</summary><article><table>
 <tr>${L(['标准字段','A表原始字段','B表原始字段'],['Field','Source A','Source B']).map(x=>'<th>'+x+'</th>').join('')}</tr>
 ${pairs.map(c=>`<tr><td>${esc(displayName(c))}</td><td>${esc(column(0,c.a))}</td><td>${esc(column(1,c.b))}</td></tr>`).join('')}</table></article></details>`
}
function loadProof(el,i){
 const box=el.querySelector('div')
 if(el.open&&!box.childElementCount)box.innerHTML=proofView(result.candidates.slice().sort(byRow)[i])
}
// Fold only proven blanks at the same physical Excel column on both sides.
function foldedColumns(h){
 const mapped=new Set(pairs.flatMap(p=>[p.a,p.b]))
 const hidden=new Set()
 t[0].titles.forEach((_,j)=>{
  if(!mapped.has(j)&&t.every((o,i)=>{
   const r=h['ab'[i]]
   return o.titles[j]==='' && o.rows[r]?.[j]==='' && o.errors && o.formulaBlanks &&
    !o.errors[r]?.[j] && !o.formulaBlanks[r]?.includes(j)
  }))hidden.add(j)
 })
 return hidden
}
function proofView(h){
 const hidden=foldedColumns(h)
 const records=folded=>t.map((o,i)=>{
  const r=h['ab'[i]]
  return `<h3>${rowRef(i,r)}</h3><article><table><tr><th>${L('原始字段','Original field')}</th><th>${L('实际值','Value')}</th><th>${L('核对范围','Scope')}</th></tr>${o.titles.map((_,j)=>{
   if(hidden.has(j)!==folded)return ""
   const p=pairs.find(c=>c['ab'[i]]===j)
   return `<tr><td>${esc(column(i,j))}</td><td class="${p?.kind||'text'}">${cell(d,i,{['ab'[i]]:j})}</td><td>${p?esc(displayName(p)):L('未映射，不参与判断','Unmapped, not evaluated')}</td></tr>`
  }).join('')}</table></article>`
 }).join('')

 const e=h.proof
 const invalid=e.invalid.map(([,k])=>k)
 const issues=e.invalid.map(([i,k])=>({side:sides[i],field:t[i].cols[pairs[k]['ab'[i]]],reason:'无法解析为数值'}))
 const d={...h,issues,unknown:invalid,diff:e.changed}
 const roles=pairs.map((c,i)=>{
   if(e.zero.includes(i))return L('双方为零，不作依据','Zero, not evidence')
   if(!e.shared.includes(i))return L('不作依据','Not evidence')
   const tags=[]
   if(e.distinct.includes(i))tags.push(L('用于查找候选','Candidate lookup'))
   if(h.priority===1&&e.identifiers.includes(i))tags.push(L('编号判断','ID check'))
   if(e.support.includes(i)){
     tags.push(L('共同值佐证','Supporting value'))
     if(h.priority!==1&&e.descriptive.includes(i))tags.push(L('描述字段判断','Description check'))
   }
   return tags.join(' / ')||L('仅共同值','Shared only')
 })
 const fields=idx=>idx.map(j=>esc(displayName(pairs[j]))).join(', ')||'—'
 const absent=idx=>idx.map(([i,j])=>sideName(i)+': '+esc(displayName(pairs[j]))).join(', ')||'—'
 const ref=sides.map((s,i)=>source(h,i)).join(' ↔ ')
 return `<section class=proof><h3>${ref}</h3>
 <p>${h.priority===1?L('编号相同，另有字段佐证','ID corroborated'):L('多个业务字段相同','Multiple fields agree')}</p>
 <p>${L('共同字段','Shared')}：${fields([...e.shared,...e.zero])}<br>${L('缺失','Missing')}：${absent(e.missing)}<br>${L('不同','Different')}：${fields(e.changed)}<br>${L('不可比','Unavailable')}：${absent(e.invalid)}</p>
 <p>${L('用于查找候选的共同字段','Shared fields used to find candidates')} · ${fields(e.distinct)}</p>
 <details><summary>${L('展开字段对照','Compare fields')}</summary>${comparison(d,roles)}</details>
 <details><summary>${L('查看双方完整记录','View full source records')}</summary>${records(false)}
 ${hidden.size?`<details class="folded"><summary>${L('已隐藏 '+hidden.size+' 个双方均为空的未命名字段 · 展开或收起',hidden.size+' unnamed fields blank on both sides · Show or hide')}</summary>${records(true)}</details>`:''}</details></section>`
}
function results(){
 const labels=L(['全部','已关联且全部一致','已关联但存在差异','匹配冲突及待核查','A表未匹配','B表未匹配','涉及质量提示','已关联，仅不可比'],['All','Matched, identical','Matched with differences','Key conflicts and review','Unmatched A','Unmatched B','Items with alerts','Linked, not comparable'])
 const sets=labels.map((_,i)=>i===0?items:i===6?items.filter(d=>d.issues.length):items.filter(d=>classify(d)===i))
 const rows=sets[filter].slice().sort(byRow),c=result.counts
 displayedRows=rows.slice(page*20,page*20+20)
 const stateNames=L(states,['Pending','Verified','Duplicate entry','Asset split','Asset merger','Same record','Different records','Confirmed duplicate','Other difference','Awaiting information','Other'])
 const cards=labels.slice(1,6).map((n,k)=>{
 const i=k+1,count=sets[i].length
 return `<button class="metric m${i} ${filter===i?'active':''}" onclick="applyFilter(${i})">${n}<span>${count} <small>${unit(i)}</small></span><small>${i<3?L('A、B 各 '+count+' 条',count+' rows each in A and B'):i===3?L('A '+(c[0].review||0)+' 行 · B '+(c[1].review||0)+' 行','A '+(c[0].review||0)+' rows · B '+(c[1].review||0)+' rows'):L('单边记录','One side only')}</small></button>`
 }).join('')
 const total=result.display_totals.length?`<h2>${L('金额汇总','Totals')}</h2><p>${L('汇总全部有效记录，空值不按零计。金额显示两位小数，差异明细保留实际值。','All in-scope rows. Blanks are skipped. Totals show two decimals. Details retain original values.')}</p><article><table class=totals><tr><th>${L('汇总字段','Summed field')}</th><th>${sideName(0)}</th><th>${sideName(1)}</th><th>${L('差额（B表 − A表）','Difference (B − A)')}</th><th>${L('说明','Notes')}</th></tr>${result.display_totals.map(amountRow).join('')}</table></article><p class=deltaNote>${L('按未舍入差额判断：正数表示 B 表更高，负数表示 B 表更低，零表示双方金额一致。','Before rounding, a positive difference means B is higher, a negative difference means B is lower, and zero means equal totals.')}</p>`:''
 render(5,L('核对结果','Reconciliation results'),L('勾稽通过仅表示所有有效行均已归类。刷新前请导出备注。','Row checks confirm coverage only. Export notes before refreshing.'),`
 <div class=bar><button class=primary onclick="download()">↓ ${L('导出 Excel','Export Excel')}</button><small>${L('已关联','Linked')} ${result.matched} ${L('对','pairs')} · ${items.reduce((n,d)=>n+d.diff.length,0)} ${L('处字段差异','field differences')}</small></div>
 <div id=exportStatus role=status></div>
 ${overview()}
 <div class=metrics>${cards}</div>
 ${sets[7].length?`<button class=warning onclick="applyFilter(7)">${labels[7]} · ${sets[7].length} ${unit(7)}</button>`:''}
 ${total}
 <details class=panel><summary>${L('核对范围 · 两表有效行均已归类','Scope · Both sides accounted for')}　A ${result.stats[0][0].total} / B ${result.stats[1][0].total}</summary>
 ${scopeTable()}
 ${t.map((o,i)=>`<p>${sideName(i)}　${esc(o.name)} / ${esc(o.sheets[o.sheet])} · ${L('表头','Header')} ${o.header}<br>${L('未参与的原始行','Excluded source rows')}：${excluded[i].join(', ')||'—'}</p>`).join('')}
</details>
 <details class=panel><summary>${L('辅助关联线索','Possible links')} ${result.candidates.length} ${L('对 · 去重记录数','pairs · distinct rows')} A ${result.involved[0]} / B ${result.involved[1]} · ${L('不改变主分类','No automatic decisions')}</summary><p>${L('候选对数不代表资产数量。同一行可涉及多个候选，需人工核实。','Pairs do not count distinct assets. Review each possible link manually.')}</p>${candidateGroups(result.candidates)}${result.candidates.slice().sort(byRow).map((h,i)=>`<details class=proofCard ontoggle="loadProof(this,${i})"><summary>${source(h,0)} ↔ ${source(h,1)}　${h.priority===1?L('编号及其他字段','ID corroborated'):L('多个业务字段','Multiple fields')}</summary><div></div></details>`).join('')||'—'}</details>
 <details class=panel><summary>${L('匹配冲突及待核查','Key conflicts and review')} ${sets[3].length} ${unit(3)} · ${L('独立质量提示','Quality alerts')} ${sets[6].reduce((n,d)=>n+d.issues.length,0)} ${L('条','alerts')}</summary><article>
 ${sets[3].slice().sort(byRow).map(d=>`<p>${[0,1].map(i=>source(d,i)).filter(x=>x!=='—').join(' / ')} · ${reviewReason(d)}</p>`).join('')}
 ${sets[6].flatMap(d=>d.issues).sort(byIssue).map(q=>`<p>${rowRef(sides.indexOf(q.side),q.row)} · ${esc(issueField(q))} · ${esc(message(q.reason))}</p>`).join('')}</article></details>
 <div id=records><h2>${L('核对明细','Record details')}</h2>
 <div class="bar tabs">${labels.map((s,i)=>i===7&&!sets[i].length?'':`<button class="${i===filter?'primary':''}" onclick="applyFilter(${i})">${s} ${sets[i].length} ${unit(i)}</button>`).join('')}</div>
 <article><table class=data><tr>${L(['A表位置','B表位置','匹配值','结果及提示','差异字段','A 原值','B 原值','核查及备注'],['A row','B row','Key','Outcome','Changed fields','A value','B value','Review and notes']).map(n=>'<th>'+n+'</th>').join('')}</tr>
 ${displayedRows.map((d,index)=>{
 const id=key(d),v=notes[id]||[states[0],'']
 const changes=[...d.diff,...d.unknown]
 const evidence=[labels[classify(d)]]
 if(d.kind==='review')evidence.push(reviewReason(d))
 if(d.empty.length)evidence.push(d.empty.length+L(' 项双方为空',' blank on both sides'))
 for(const q of d.issues)evidence.push(esc(sideName(sides.indexOf(q.side))+' '+issueField(q)+' '+message(q.reason)))
 return `<tr><td>${source(d,0)}</td><td>${source(d,1)}</td><td>${pairs.filter(c=>c.key).map(c=>`<div class=${c.kind}>${cell(d,d.a?0:1,c)}</div>`).join('')}${detail(d,index)}</td><td>${evidence.join('<br>')}</td><td>${changes.map(i=>`<div class=${d.diff.includes(i)?'different':'invalid'}>${esc(displayName(pairs[i]))}${d.unknown.includes(i)?L('（不可比）',' (unavailable)'):state(d,i,pairs[i])==='blank'?L('（缺失）',' (missing)'):''}</div>`).join('')||'—'}</td>
 ${[0,1].map(s=>'<td>'+ (changes.map(i=>`<div class="${pairs[i].kind} ${state(d,i,pairs[i])}">${cell(d,s,pairs[i])}</div>`).join('')||'—')+'</td>').join('')}
 <td><div class=reviewControls><label>${L('核查状态','Review status')}<select onchange="editReview(${index},0,states[this.value])">${options(stateNames,states.indexOf(v[0]))}</select></label>
 <label>${L('核查备注','Review note')}<input placeholder="${L('填写说明','Add note')}" maxlength=1000 value="${esc(v[1])}" oninput="editReview(${index},1,this.value)"></label></div></td></tr>${fieldPanel(d,index)}`
 }).join('')}</table>${rows.length?'':L('暂无记录','No records')}</article></div>
 <div class=actions><button onclick="leaveResults()">${L('返回预览','Back to preview')}</button><button ${page?'':'disabled'} onclick="applyFilter(filter,page-1)">${L('上一页','Previous')}</button> ${page+1} / ${Math.ceil(rows.length/20)||1} <button ${rows.length>(page+1)*20?'':'disabled'} onclick="applyFilter(filter,page+1)">${L('下一页','Next')}</button></div>`)
}
async function download(){
 $('exportStatus').textContent=''
 let a=document.createElement('a');a.href=URL.createObjectURL(await api('export'));a.download='FixedCheck.xlsx';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
 $('exportStatus').textContent=L('已生成 Excel 报告，共 5 张工作表。','Excel report generated with 5 worksheets.')
}
home()
