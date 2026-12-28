"""FixedCheck V1: one physical row per record, one header row per sheet."""
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_UP, localcontext
from io import BytesIO
from zipfile import ZipFile
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

STATES = ['待核查','已核实','重复录入','资产拆分','资产合并','确认同一条记录','确认不同记录','确认重复记录','确认存在其他差异','等待补充资料','其他']
IDENTIFIERS = {'资产编码','资产编号','卡片编号','卡片号'}
NO_CACHE = '公式无可读结果，请在 Excel 中重新计算并保存'


def number(v):
    if re.fullmatch(r'[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?', v.strip()):
        return Decimal(v.strip().replace(',', ''))
    return None


def display(cell):
    v = cell.value
    if v is None:
        return ''
    if cell.data_type == 'n' and isinstance(v, (float,int)):
        if re.fullmatch('0{2,}', cell.number_format) and int(v) == v:
            return str(int(v)).zfill(len(cell.number_format))
        return format(Decimal(str(v)), 'f')
    return str(v)


def inspect(data, sheet=0, header=0, end=0, start=0):
    with ZipFile(BytesIO(data)) as z:
        if sum(x.file_size for x in z.infolist()) > 20_000_000:
            raise ValueError('解压后超过 20 MB')
    wb = load_workbook(BytesIO(data), keep_links=False)
    if not 0 <= sheet < len(wb.worksheets):
        raise ValueError('请选择有效的工作表')
    ws = wb.worksheets[sheet]
    if ws.max_row > 10001 or ws.max_column > 150 or ws.max_row*ws.max_column > 200000:
        raise ValueError('数据区域过大，请清理空行空列')
    if not header:
        header = max(range(1,min(ws.max_row,15)+1),
                     key=lambda i: sum(c.data_type=='s' and c.value is not None for c in ws[i]))
    start = start or header+1
    end = end or ws.max_row
    if not 1 <= header <= end <= ws.max_row or not header < start <= end+1:
        raise ValueError('请检查表头行、明细首行和末行')
    # Read cached values separately so a formula without a result cannot look like a blank.
    cache = None
    titles = [display(c).strip() for c in ws[header]]
    cols = [f'{get_column_letter(i)} · {v or "未命名"}' for i,v in enumerate(titles,1)]
    rows, errors, hints = {}, {}, {}
    kinds = [Counter() for _ in cols]
    formula_blanks = {}  # Presentation only, never used in comparison.
    formulas = 0
    for i,line in enumerate(ws.iter_rows(min_row=start,max_row=end),start):
        if all(c.value is None for c in line):
            continue
        r = str(i)
        cells = rows[r] = []
        for j,c in enumerate(line):
            if c.data_type == 'f':
                formulas += 1
                if cache is None:
                    cache = load_workbook(BytesIO(data),data_only=True,keep_links=False).worksheets[sheet]
                c = cache.cell(i,j+1)
                if c.value is None:
                    errors.setdefault(r,{})[j] = NO_CACHE
                elif isinstance(c.value,str) and not c.value.strip():
                    formula_blanks.setdefault(r,[]).append(j)
            if c.data_type == 'e':
                errors.setdefault(r,{})[j] = 'Excel 错误值 '+str(c.value)
            cells.append(display(c))
            kinds[j]['空' if c.value is None else c.data_type] += 1
        if any(re.search('合计|小计|总计|汇总',v) for v in cells):
            hints[r] = '疑似汇总行'
        elif sum(bool(v.strip()) for v in cells)==1 and any(number(v) is not None for v in cells):
            hints[r] = '仅一个数字，请核实'
    return dict(sheet=sheet,sheets=[s.title for s in wb.worksheets],header=header,start=start,end=end,
                titles=titles,cols=cols,rows=rows,kinds=kinds,errors=errors,formulas=formulas,formulaBlanks=formula_blanks,
                hints=hints,merged=list(map(str,ws.merged_cells.ranges)))


def select_rows(table, side, excluded):
    skip = set(map(str, excluded))
    if not skip.issubset(table['rows']):
        raise ValueError('排除行不属于当前预览，请重新确认')
    rows = {r:v for r,v in table['rows'].items() if r not in skip}
    if not rows:
        raise ValueError(f'{side} 表至少保留一条明细')
    ids = {r:f'{side}-{i:04}' for i,r in enumerate(rows,1)}
    return dict(table,side=side,rows=rows,ids=ids,excluded=len(skip))


def validate(tables, pairs):
    if len(tables)!=2 or not pairs or not any(p.get('key') is True for p in pairs):
        raise ValueError('请至少选择一组匹配字段')
    for p in pairs:
        if type(p.get('key')) is not bool or p.get('kind') not in ('text','number'):
            raise ValueError('请确认字段类型及匹配选择')
    for t,k in zip(tables,'ab'):
        cols=[p.get(k) for p in pairs]
        if any(type(j) is not int or not 0 <= j < len(t['cols']) for j in cols):
            raise ValueError('映射列超出所选工作表范围')
        if len(set(cols))!=len(cols):
            raise ValueError('同一列不能重复映射')


def profile(values):
    missing = values.count(None)
    counts = Counter(v for v in values if v is not None)
    repeated = sum(n for n in counts.values() if n>1)
    return dict(total=len(values),missing=missing,repeated=repeated,
                unique=len(values)-missing-repeated,groups=sum(n>1 for n in counts.values()))


def prepare(t, pairs, side):
    k = 'ab'[side]
    name = t['side']
    issues = defaultdict(list)
    values, keys = {}, {}
    def warn(r,j,reason,group=''):
        issues[r].append(dict(field=t['cols'][j] if j is not None else '组合键',
                              reason=reason,group=group,value=t['rows'][r][j] if j is not None else ''))

    for r,row in t['rows'].items():
        for j,msg in t['errors'].get(r,{}).items():
            warn(r,j,msg)
        vals=[]
        for p in pairs:
            j=p[k]
            v=row[j]
            if j in t['errors'].get(r,{}):
                val=None
            elif not v.strip():
                val=None
                if p['key']:
                    warn(r,j,'匹配字段为空')
            elif p['kind']=='number':
                val=number(v)
                if val is None:
                    warn(r,j,'无法解析为数值')
            else:
                val=v
            vals.append(val)
        values[r]=vals
        key=tuple(v for v,p in zip(vals,pairs) if p['key'])
        keys[r]=None if None in key else key

    # Quality checks never amend the selected matching key.
    check={j for j,title in enumerate(t['titles']) if title in IDENTIFIERS}
    for p in pairs:
        if p.get('identifier'):
            check.add(p[k])
    serial=0
    for j in sorted(check):
        raw,folded=defaultdict(list),defaultdict(list)
        for r,row in t['rows'].items():
            v=row[j]
            if not v.strip() and j not in t['errors'].get(r,{}) and not any(p[k]==j and p['key'] for p in pairs):
                warn(r,j,'编号为空')
            if not v.strip() or j in t['errors'].get(r,{}):
                continue
            raw[v].append(r)
            norm=re.sub(r'[\s-]','',v)
            if norm:
                folded[norm].append(r)
        for groups,reason in [(raw,'编号重复'),(folded,'编号格式冲突')]:
            for members in groups.values():
                if len(members)<2 or (groups is folded and len({t['rows'][r][j] for r in members})<2):
                    continue
                serial+=1
                for r in members:
                    warn(r,j,reason,f'{name}-G{serial:03}')
    def blank(r,j):
        return not t['rows'][r][j].strip() and j not in t['errors'].get(r,{})
    stats=[dict(blank=sum(blank(r,p[k]) for r in values),field=t['cols'][p[k]],**profile([v[i] for v in values.values()]))
           for i,p in enumerate(pairs) if p['key']]
    nblank=sum(any(blank(r,p[k]) for p in pairs if p['key']) for r in values)
    stats.append(dict(blank=nblank,field='组合键',**profile(list(keys.values()))))
    return values,keys,issues,stats


def compare(tables,pairs,preview=False,*,summary_fields=()):
    """Only the complete, two-sided unique key establishes an association."""
    validate(tables,pairs)
    vals,keys,issues,stats=zip(*(prepare(t,pairs,s) for s,t in enumerate(tables)))
    buckets=defaultdict(lambda:[[],[]])
    for s,index in enumerate(keys):
        for r,key in index.items():
            if key is not None:
                buckets[key][s].append(r)
    result=dict(stats=stats,ambiguous=0,invalid=0,matched=0,issues=sum(len(v) for d in issues for v in d.values()))
    ambiguous={}
    for key,(aa,bb) in buckets.items():
        if len(aa)>1 or len(bb)>1:
            ambiguous[key]=f'K{len(ambiguous)+1:04}'
            result['ambiguous']+=len(aa)+len(bb)
        elif aa and bb:
            result['matched']+=1
    result['invalid']=sum(st[-1]['missing'] for st in stats)
    if preview:
        return result

    items=[]
    def emit(a,b,kind,reason='',group=''):
        problems=[]
        for s,r in enumerate([a,b]):
            if r:
                problems.extend(dict(q,side='AB'[s],row=r,id=tables[s]['ids'][r])
                                for q in issues[s].get(r,[]))
        diff,unknown,empty=[],[],[]
        if a and b:
            for i,p in enumerate(pairs):
                x,y=vals[0][a][i],vals[1][b][i]
                if x is None or y is None:
                    if any(p[k] in tables[s]['errors'].get(r,{}) or
                           (v is None and tables[s]['rows'][r][p[k]].strip())
                           for s,(r,k,v) in enumerate([(a,'a',x),(b,'b',y)])):
                        unknown.append(i)
                    elif x is None and y is None:
                        empty.append(i)
                    else:
                        diff.append(i)
                elif x!=y:
                    diff.append(i)
        items.append(dict(a=a,b=b,ids=[t['ids'].get(r,'') for t,r in zip(tables,(a,b))],
                          kind=kind,reason=reason,group=group,issues=problems,
                          diff=diff,unknown=unknown,empty=empty,status=STATES[0],note=''))
    for s,index in enumerate(keys):
        for r,key in index.items():
            a,b=(r,'') if s==0 else ('',r)
            if key is None:
                emit(a,b,'review','匹配字段缺失或无效')
            elif key in ambiguous:
                aa,bb=buckets[key]
                emit(a,b,'review',f'组合重复（A {len(aa)} 行，B {len(bb)} 行）',ambiguous[key])
            elif not buckets[key][1-s]:
                emit(a,b,'only','仅 '+ 'AB'[s])
            elif s==0:
                emit(r,buckets[key][1][0],'linked')
    result['items']=items
    result['candidates']=candidates(tables,pairs,vals,items)
    result['totals']=totals(tables,pairs,vals,summary_fields)
    hints=result['candidates']
    if len({(c['a'],c['b']) for c in hints})!=len(hints):
        raise ValueError('候选关联对重复')
    result['involved']=[len({c[k] for c in hints}) for k in 'ab']
    with localcontext() as ctx:
        ctx.rounding=ROUND_HALF_UP
        result['display_totals']=[[i,*[format(Decimal(x),',.2f') if x!='不可汇总' else x for x in amounts],note]
                                  for i,*amounts,note in result['totals']]
    result['counts']=[]
    for side,k in enumerate('ab'):
        records=[d for d in items if d[k]]
        if Counter(d[k] for d in records)!=Counter(tables[side]['rows'].keys()):
            raise ValueError('原始行勾稽失败，请检查数据范围')
        result['counts'].append(dict(Counter(category(d) for d in records)))
    return result


def category(d):
    if d['kind']!='linked':
        return d['kind']
    return 'different' if d['diff'] else 'unknown' if d['unknown'] else 'same'


def totals(tables,pairs,values,summary_fields):
    if not isinstance(summary_fields,(list,tuple)) or any(
        type(i) is not int or not 0<=i<len(pairs) or pairs[i]['kind']!='number'
        for i in summary_fields):
        raise ValueError('仅数值列可以汇总')
    rows=[]
    for i,p in enumerate(pairs):
        if i not in summary_fields:
            continue
        amounts=[]
        notes=[]
        for side,k in enumerate('ab'):
            t=tables[side]
            nums=[v[i] for v in values[side].values() if v[i] is not None]
            blank=sum(not row[p[k]].strip() and p[k] not in t['errors'].get(r,{})
                      for r,row in t['rows'].items())
            invalid=len(t['rows'])-len(nums)-blank
            notes.append(f"{k.upper()} 空 {blank}，无效 {invalid}")
            amounts.append(nums if nums and not invalid else None)
        with localcontext() as ctx:
            numbers=[x for group in amounts if group for x in group]
            ctx.prec=max([0]+[n.adjusted() for n in numbers])+max([0]+[-n.as_tuple().exponent for n in numbers])+8
            a,b=[sum(nums,Decimal(0)) if nums else None for nums in amounts]
            delta=b-a if a is not None and b is not None else None
            rows.append([i,*[format(v,'f') if v is not None else '不可汇总' for v in (a,b,delta)],'；'.join(notes)])
    return rows


def candidates(tables,pairs,values,items):
    """Index only discriminating evidence. Never consume rows or change classifications."""
    remaining=[[d[k] for d in items if d[k] and d['kind']!='linked'] for k in 'ab']
    labels=[tables[0]['titles'][p['a']] or tables[0]['cols'][p['a']] for p in pairs]
    identifiers={i for i,p in enumerate(pairs) if p.get('identifier') or
                 any(re.search(r'(编号|编码|单号|卡片号|订单号|ID)$',t['titles'][p[k]],re.I)
                     for t,k in zip(tables,'ab'))}
    def evidence(v):
        return [(i,x) for i,x in enumerate(v) if x is not None and x!=0]
    freq=[Counter(token for v in side.values() for token in evidence(v)) for side in values]
    def rare(token):
        return freq[0][token]*freq[1][token]<=100 or min(f[token] for f in freq)==1
    index=defaultdict(list)
    for b in remaining[1]:
        for token in evidence(values[1][b]):
            if rare(token):
                index[token].append(b)
    hints=[]
    for a in remaining[0]:
        left=values[0][a]
        possible={b for token in evidence(left) for b in index.get(token,())}
        for b in sorted(possible,key=int):
            right=values[1][b]
            same={i for i,x in evidence(left) if x==right[i]}
            ids=same & identifiers
            support=same-identifiers
            distinct={i for i in same if rare((i,left[i]))}
            # An identifier must be corroborated. Without one, require independent
            # descriptive evidence beyond a name and price or correlated balances.
            text={i for i in support if pairs[i]['kind']=='text'}
            strong=bool(ids & distinct) and (len(support)>=2 or len(ids)>=2 or bool(support & distinct))
            descriptive={i for i in text if not re.search('类别|分类|部门|地点',labels[i])}
            alternative=(len(support)>=3 and len(descriptive)>=2 and bool(support & distinct)
                         and (bool(support-text) or len(descriptive)>=3))
            if not (strong or alternative):
                continue
            # Capture presentation metadata only after the original decision.
            invalid_cells=[]
            changed_indices=[]
            missing_cells=[]
            zero_indices=[]
            missing_en=[]
            missing=[]
            zeros=[]
            different=[]
            for i,(x,y) in enumerate(zip(left,right)):
                if x is None or y is None:
                    for side,(r,v) in enumerate(((a,x),(b,y))):
                        if v is None:
                            t=tables[side]
                            j=pairs[i]['ab'[side]]
                            invalid=j in t['errors'].get(r,{}) or t['rows'][r][j].strip()
                            (invalid_cells if invalid else missing_cells).append([side,i])
                            missing_en.append("AB"[side]+" "+labels[i]+(" invalid" if invalid else " missing"))
                            missing.append('AB'[side]+' 表'+labels[i]+('无效' if invalid else '缺失'))
                elif x!=y:
                    changed_indices.append(i)
                    different.append(labels[i])
                elif x==0:
                    zero_indices.append(i)
                    zeros.append(labels[i])
            reason='编号相同，另有字段佐证' if strong else '多个业务字段相同'
            basis=reason+'。有区分度的字段：'+'、'.join(labels[i] for i in sorted(distinct))
            context=[f'A 表第 {a} 行与 B 表第 {b} 行',
                     '共同字段：'+'、'.join(labels[i] for i in sorted(same)),
                     '缺失或无效：'+('、'.join(missing) or '无'),
                     '不同字段：'+('、'.join(different) or '无')]
            if zeros:
                context.append('双方为零（不作依据）：'+'、'.join(zeros))
            basis_en=('ID corroborated' if strong else 'Multiple fields agree')+'. Distinguishing fields: '+', '.join(labels[i] for i in sorted(distinct))
            description_en=(f'A row {a} / B row {b}. Shared: '+', '.join(labels[i] for i in sorted(same))+
                            '. Missing or invalid: '+(', '.join(missing_en) or 'none')+
                            '. Different: '+(', '.join(different) or 'none')+
                            ('. Zero on both sides (not evidence): '+', '.join(zeros) if zeros else ''))
            proof=dict(shared=sorted(same),identifiers=sorted(ids),distinct=sorted(distinct),
                       descriptive=sorted(descriptive),support=sorted(support),changed=changed_indices,
                       missing=missing_cells,invalid=invalid_cells,zero=zero_indices)
            hints.append(dict(proof=proof,basis_en=basis_en,description_en=description_en,a=a,b=b,ids=[tables[0]['ids'][a],tables[1]['ids'][b]],
                              basis=basis,description='，'.join(context),priority=1 if strong else 2))
    return sorted(hints,key=lambda h:(h['priority'],int(h['a']),int(h['b'])))
