assert($('view').innerHTML.includes('复杂核对'))
switchLang();assert($('view').innerHTML.includes('Basic comparison'));switchLang()
files=[{header:3,start:4}];range(0,'header',6);assert.equal(files[0].start,7)
$('f0').files=[{name:'test.xlsx',size:20}];assert(fileStatus(0))
$('f0').files=[{name:'bad.xls',size:1}];assert(!fileStatus(0))
t=['A','B'].map(side=>({titles:['资产编码','金额'],cols:['A · 资产编码','B · 金额'],kinds:[{s:1},{n:1}]}))
resetConfig();mapping();assert.equal(config[1].kind,'number')
preview();assert($('err').textContent.includes('至少'))
config[0].key=true;changePair(1,0);preview();assert($('err').textContent.includes('重复'))
changePair(1,-1);preview();assert($('err').textContent.includes('确认'))
config[0].label='ID';assert.equal(standard(config[0]),'ID')
resetViews()
t.forEach(o=>Object.assign(o,{rows:Object.fromEntries(Array.from({length:46},(_,i)=>[String(i+2),[[3,27,47].includes(i+2)?'总计':'商品','10']])),errors:{},hints:{},sheets:['Sheet'],sheet:0}))
showPreview();setFilter('page',1);side=1;showPreview();setFilter('row','27')
assert.equal(views[0].page,1);assert.equal(views[1].available.length,1)
side=0;setFilter('mode',1);batch(true);assert.equal(views[0].pending.size,3)
toggleRow('27',false);assert.equal(excluded[0].length,0)
commit();assert.equal(excluded[0].join(','),'3,47')
restore('47');assert.equal(excluded[0].join(','),'3')
setFilter('mode',2);assert($('grid').innerHTML.includes('恢复'))
restore();setFilter('mode',0);setFilter('q','商品');batch(true);assert.equal(views[0].pending.size,43)
batch(false);assert.equal(views[0].pending.size,0)
profile={matched:1,ambiguous:2,stats:[[{field:'k',total:2,unique:1,repeated:0,blank:1,missing:1}]]}
showProfile();assert($('view').innerHTML.includes('50.0%'));switchLang();assert($('view').innerHTML.includes('Composite key'));switchLang()
pairs=[{a:1,b:1,kind:'number',key:false}]
summaryConfig();assert.equal(summaryFields.length,0)
toggleTotal(0,true);switchLang();assert(summaryFields.includes(0));assert(!('sum' in pairs[0]));switchLang()
assert.equal(classify({kind:'linked',diff:[2],unknown:[3]}),2)
assert.equal(classify({kind:'linked',diff:[],unknown:[3]}),7)
assert.equal(classify({kind:'only',a:'6'}),4)
states=['待核查','已核实'];items=[{kind:'linked',a:'2',b:'2',ids:['A-0001','B-0001'],issues:[],diff:[0],unknown:[],empty:[]}]
notes={'A-0001/B-0001':['已核实','审阅']};result={stats:[[{total:1}],[{total:1}]],counts:[{},{}],display_totals:[],involved:[0,0],candidates:[]}
applyFilter(2);switchLang();assert($('view').innerHTML.includes('Matched with differences'));assert($('view').innerHTML.includes('审阅'));switchLang();assert.equal(filter,2)
side=0;views[0].pending.add('3');commit()
assert.equal($('scope0').textContent,45)
restore('3');assert.equal($('scope0').textContent,46)
assert.equal(letter(26),'AA')
config=[{a:0,b:0,label:'金额',key:true},{a:1,b:1,label:'金额',key:false}]
keyArea();assert($('keys').innerHTML.includes('标准名称重复'))
assert(displayName(config[0],config).includes('Excel第A列'))
assert.equal(config[0].label,'金额')
assert.equal([{a:'100'},{a:'2'},{a:'10'}].sort(byRow).map(x=>x.a).join(','),'2,10,100')
t[0].rows['2'][1]='   ';t[1].rows['2'][1]='0'
assert.equal(state(items[0],0,pairs[0]),'blank')
assert.equal(cell(items[0],1,pairs[0]),'0')
resetViews();showPreview();setFilter('mode',1)
assert($('stats').innerHTML.includes('系统建议排除 <b>3'))
batch(true);toggleRow('27',false);commit()
assert.equal($('feedback').textContent,'已排除2条记录')
setFilter('mode',2);batch(true);toggleRow('3',false)
side=1;showPreview();assert.equal(views[1].mode,0);assert.equal(excluded[1].length,0)
side=0;showPreview();assert.equal(views[0].mode,2)
restore(null,true);assert.deepEqual(excluded[0],['3'])
assert.equal($('feedback').textContent,'已恢复1条记录')
restore('3');assert.equal(excluded[0].length,0)
setFilter('mode',1);batch(true);commit();setFilter('mode',2);batch(true);restore(null,true)
assert.equal($('scope0').textContent,46)
applyFilter(2)
assert($('view').innerHTML.includes('colspan="8"'))
assert($('view').innerHTML.includes('A表第2行 ↔ B表第2行'))
const fieldButton={dataset:{record:key(items[0])},getAttribute:()=>'fields-0',setAttribute(){}}
$('fields-0').hidden=true
toggleFields(fieldButton);assert.equal($('fields-0').hidden,false)
switchLang();assert($('view').innerHTML.includes('Collapse fields'))
switchLang();toggleFields(fieldButton);assert.equal($('fields-0').hidden,true)
assert.equal(filter,2);assert.equal(notes[key(items[0])][1],'审阅')
assert.equal(previewValue({errors:{}},'2',0,'0'),'0')
assert(previewValue({errors:{},formulaBlanks:{2:[0]}},'2',0,' ').includes('公式结果为空'))
assert(previewValue({errors:{2:{0:'公式无可读结果，请在 Excel 中重新计算并保存'}}},'2',0,'').includes('不可比'))
assert.equal(stateName('different'),'存在差异')
const sampleColumns={kinds:Array(6).fill({}),titles:['ID','','','','','备注'],rows:{3:['a','','0','','','']},errors:{3:{3:'error'}},formulaBlanks:{3:[4]}}
assert.deepEqual(inventory(sampleColumns).map(x=>x.empty),[false,true,false,false,false,false])
assert.equal(inventory(sampleColumns)[2].samples[0],'0')
const previousTables=t
t=[sampleColumns,sampleColumns];resetConfig();mapping()
assert($('view').innerHTML.includes('A表空白字段 (1)'))
assert($('view').innerHTML.includes('Excel第C列'))
assert($('keys').innerHTML.includes('确认跳过'))
changePair(2,2);assert.equal(config[2].b,2)
t=previousTables
result.totals=[[0,'1200.002','1200.001','-0.001','']]
result.display_totals=[[0,'1,200.00','1,200.00','-0.00','']]
assert(overview().includes('字段映射详情'))
assert(amountRow(result.display_totals[0]).includes('1,200.00'))
assert(!amountRow(result.display_totals[0]).includes('1200.002'))
assert.equal(result.totals[0][1],'1200.002')
assert.equal(source(items[0],0),'A表第2行')
const links=candidateGroups([{a:'44',b:'45'},{a:'44',b:'43'},{a:'10',b:'45'}])
assert(links.includes('A表第44行 → B表第43行、B表第45行'))
assert(links.includes('B表第45行 → A表第10行、A表第44行'))
assert.deepEqual([1,2,3,4,5].map(unit),['对','对','行','条','条'])
demoMode='basic'
assert(demoGuide(2).includes('系统建议排除'))
en=true;assert(demoGuide(5).includes('Inspect fields'));en=false
demoMode=false;assert.equal(demoGuide(1),'')
const solo={ids:['A-0001',''],kind:'only',a:'2',b:'',diff:[],unknown:[],issues:[]}
assert(fieldPanel(solo,0).includes('A表未匹配 · A表第2行'))
assert(!fieldPanel(solo,0).includes('class=status'))
assert(fieldPanel({...solo,a:'',b:'2'},1).includes('B表未匹配 · B表第2行'))
assert(!fieldPanel({...solo,kind:'review'},0).includes('未匹配'))
assert.equal(cell(solo,1,pairs[0]),'—')
assert.equal(state(items[0],0,pairs[0]),'blank')
assert.equal(state({...items[0],unknown:[0]},0,pairs[0]),'invalid')
t[1].rows['2'][1]=''
assert.equal(state(items[0],0,pairs[0]),'bothBlank')
t[1].rows['2'][1]='0'
// Joint review uses side + physical row, including identical row numbers.
resetViews();excluded=[[],[]];prepareSuggestions();showPreview()
assert(joint);assert.deepEqual(suggestions.map(s=>s.chosen.size),[3,3])
assert.deepEqual(excluded,[[],[]]);assert($('view').innerHTML.includes('B表建议排除'))
pickAll(false);assert.deepEqual(suggestions.map(s=>s.chosen.size),[0,0])
pickAll(true);pickSuggestion(1,'27',false)
switchLang();assert($('jointImpact').innerHTML.includes('5 selected'));switchLang()
openScope(0);openScope(1);assert.deepEqual(excluded,[[],[]])
commitSuggestions()
assert.deepEqual(excluded,[['3','27','47'],['3','47']])
assert(scopeTabs().includes('A 43 / B 44'))
openScope(2);restore('3');batch(true);toggleRow('27',false);restore(null,true)
assert.deepEqual(excluded,[['27'],['3','47']]);restore()
side=1;showPreview();restore();openScope(1)
assert.deepEqual(suggestions.map(s=>s.chosen.size),[0,0])
assert.deepEqual(excluded,[[],[]])
const originalTables=t
t=[{...t[0],rows:{3:['小计','10']}},t[1]]
resetViews();prepareSuggestions();commitSuggestions()
assert.deepEqual(excluded,[[],[]])
t=originalTables;resetViews()
pairs=[{a:0,b:0,key:true,kind:'text'},{a:1,b:1,key:true,kind:'number'}]
const conflict={...solo,kind:'review',reason:'组合重复（A 1 行，B 2 行）',group:'K0001',empty:[],issues:[{side:'A',row:'2',field:t[0].cols[0],reason:'编号重复',group:'A-G001'}]}
items=[conflict];t[0].rows['2'][0]='CARD0008';filter=3;notes={};results()
assert(!$('view').innerHTML.match(/K0001|A-G001|A-0001/))
assert($('view').innerHTML.includes('CARD0008'))
assert($('view').innerHTML.includes('资产编码与金额组合重复'))
editReview(0,0,'已核实');editReview(0,1,'保留说明');switchLang()
assert.equal(notes[key(conflict)][1],'保留说明')
assert($('view').innerHTML.includes('Review status'))
switchLang()

// Same position, not title matching. Unknown cells, zeros and formulas stay visible.
{
 const make=()=>({titles:Array(11).fill(''),rows:{7:Array(11).fill('')},errors:{},formulaBlanks:{}})
 t=[make(),make()];pairs=[{a:1,b:2}]
 t[0].titles[3]='业务';t[1].rows[7][4]='0';t[0].rows[7][5]='abc'
 t[1].errors[7]={6:'no cache'};t[0].formulaBlanks[7]=[7]
 t[1].rows[7][8]=' ';t[1].rows[7].length=9;t[1].titles.length=10
 assert.deepEqual([...foldedColumns({a:7,b:7})],[0])
 t[1].rows[7][0]='保留';assert.equal(foldedColumns({a:7,b:7}).size,0)
}
{
 const note='A 空 0，无效 2；B 空 1，无效 0'
 en=false;assert.equal(amountNotes(note),'A表空值记录：0，无效值记录：2<br>B表空值记录：1，无效值记录：0')
 en=true;assert.equal(amountNotes(note),'Table A · Blank: 0, invalid: 2<br>Table B · Blank: 1, invalid: 0')
 en=false;assert.equal(amountNotes('<new>'),'&lt;new&gt;')
}
{
 pairs=[{a:0,b:0,label:'金额',kind:'number'}]
 for(const amount of ['1,234.56','-1,234.56','0.00']){
  const html=amountRow([0,'1,234.56','1,234.56',amount,'A 空 0，无效 0；B 空 0，无效 0'])
  assert(html.includes('<td class=number>'+amount+'</td>'))
 }
}
