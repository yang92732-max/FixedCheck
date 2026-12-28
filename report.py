from fields import column, names, issue_field, proof_roles
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


from decimal import Decimal
from locale_en import translate


def excel_amount(raw):
    if raw=='不可汇总':
        return raw
    value=Decimal(raw)
    # Excel numeric cells have a 15-significant-digit limit.
    if len(''.join(map(str,value.as_tuple().digits)).rstrip('0'))>15 or not -307<=value.adjusted()<=307:
        return raw
    return value


def export(tables,pairs,result,lang='zh'):
    en=lang=='en'
    T=translate if en else lambda x:x
    wb=Workbook()
    wb.remove(wb.active)
    def add(name,headers,widths,rows):
        ws=wb.create_sheet(T(name))
        headers=list(map(T,headers))
        for index,row in enumerate([headers,*rows],1):
            ws.append(row)
            for j,v in enumerate(row,1):
                c=ws.cell(index,j)
                if isinstance(v,Decimal):
                    digits=max(2,-v.as_tuple().exponent)
                    c.number_format='#,##0.'+'00'+'#'*min(18,digits-2)
                    if digits>20:
                        c.value=format(v,'f')
                if isinstance(v,str):
                    if len(v)>32767:
                        raise ValueError('报告单元格超过 Excel 长度限制，请缩小映射范围')
                    c.data_type='s'
                if index==1:
                    c.font=Font(color='FFFFFF',bold=True)
                    c.fill=PatternFill('solid',fgColor='174689')
                elif index%2==0:
                    c.fill=PatternFill('solid',fgColor='F0F5FB')
                c.alignment=Alignment(vertical='center',wrap_text=True)
        for i,w in enumerate(widths,1):
            ws.column_dimensions[get_column_letter(i)].width=w
        ws.freeze_panes='B2'
        ws.auto_filter.ref=ws.dimensions
        ws.row_dimensions[1].height=26

    items=sorted(result['items'],key=lambda d:(int(d['a'] or 100000),int(d['b'] or 100000)))
    def raw(d,s,p):
        r=d['ab'[s]]
        if not r:
            return ''
        j=p['ab'[s]]
        t=tables[s]
        value=t['rows'][r][j]
        error=t['errors'].get(r,{}).get(j) or next((q['reason'] for q in d.get('issues',[]) if q['side']=='AB'[s] and q['field']==t['cols'][j] and q['reason']=='无法解析为数值'),None)
        if error:
            return ('Unavailable: ' if en else '不可比：')+T(error)+(' ('+value+')' if value.strip() else '')
        if j in t.get('formulaBlanks',{}).get(r,[]):
            return 'Blank formula result' if en else '公式结果为空'
        return value if value.strip() else T('空值')

    def key(d,s):
        if not d['ab'[s]]:
            return ''
        return ' / '.join(raw(d,s,p) for p in pairs if p['key'])
    from core import category
    labels=dict(zip((p['a'] for p in pairs),names(tables,pairs,en)))
    def label(p):
        return labels[p['a']]
    def join(values):
        return '\n'.join(values)
    missing_keys=sum(q['reason']=='匹配字段为空' for d in items for q in d['issues'])
    summary=[]
    for s,t in enumerate(tables):
        summary.append(['AB'[s]+(' source' if en else '表来源'),t['name'],t['sheets'][t['sheet']],
                        f"Header {t['header']}, rows {t['start']}–{t['end']}, excluded {t['excluded']}" if en else f"表头 {t['header']}，明细 {t['start']}–{t['end']}，排除 {t['excluded']} 行",''])
    summary.append(['主分类','A 行数','B 行数','关联对数','统计口径'])
    for code,title in [('same','已关联且全部一致'),('different','已关联但存在差异'),('unknown','仅有不可比项'),
                       ('review','匹配冲突及待核查'),('only','单边未匹配')]:
        a,b=[c.get(code,0) for c in result['counts']]
        summary.append([title,a,b,a if code not in ('review','only') else '','互斥分类'])
    summary.extend([
        ['核对范围','A表','B表','','原始读取 = 确认排除 + 有效核对'],
        ['原始读取记录',*[len(t['rows'])+t['excluded'] for t in tables],'','区域非空行，可能含小计及合计行'],
        ['确认排除记录',*[t['excluded'] for t in tables],'','不参与核对及汇总'],
        ['有效核对记录',result['stats'][0][0]['total'],result['stats'][1][0]['total'],'','数量勾稽通过'],
        ['成功关联',*[result['matched']]*3,'含差异及不可比'],
        ['差异字段数',sum(len(d['diff']) for d in items),'处','', '同一对可有多处'],
        ['质量提示合计',result['issues'],'条',f'{missing_keys} missing key values' if en else f'含匹配字段为空 {missing_keys} 条','空键提示归入第五表第 1 区，不重复列示'],
        ['辅助线索（去重）',*result['involved'],len(result['candidates']),'A 行 / B 行 / 候选对，不计入主分类'],
        ['字段用途','A表原始字段','B表原始字段','比较方式','汇总']])
    summary[-1].append('标准名称')
    for n in range(2,len(summary)):
        summary[n]=list(map(T,summary[n]))
    for index,p in enumerate(pairs):
        summary.append([T('匹配和比较' if p['key'] else '仅比较'),column(tables[0],p['a'],en),column(tables[1],p['b'],en),
                        T('数值' if p['kind']=='number' else '文本'),T('是' if any(row[0]==index for row in result['totals']) else '否'),label(p)])
    if result['display_totals']:
        summary.extend([['确认后的全部有效明细','包含一致、有差异、不可比及冲突','含两侧单边，已排除行不计','零值有效，空值不按零计','无效金额另示，按原精度计算'],
                        ['汇总字段','A 表合计','B 表合计','差额（B表 − A表）','数据质量']])
        for n in (-1,-2):
            summary[n]=list(map(T,summary[n]))
        for i,a,b,delta,quality_note in result['totals']:
            if en:
                quality_note=quality_note.replace(' 空 ',' missing ').replace('，无效 ', ', invalid ').replace('；','; ')
            amounts=[excel_amount(x) for x in (a,b,delta)]
            if any(isinstance(x,str) and x!='不可汇总' for x in amounts):
                quality_note+=(' · Exact text beyond Excel precision' if en else ' · 超出 Excel 精度，按原值文本保留')
            summary.append([label(pairs[i]),*map(T,amounts),quality_note])
    add('核对总览',['项目','A 表 / 数量','B 表 / 单位','范围 / 对数','说明'],[34,42,42,44,48,28],summary)

    right=Alignment(horizontal='right',vertical='center',wrap_text=True)
    center=Alignment(horizontal='center',vertical='center',wrap_text=True)
    if result['display_totals']:
        overview=wb.worksheets[0]
        for row in overview.iter_rows(min_row=overview.max_row-len(result['totals']),min_col=2,max_col=4):
            for cell in row:
                cell.alignment=right
    for row in wb.worksheets[0].iter_rows(min_row=2):
        if row[0].value in map(T,['核对范围','主分类','字段用途','汇总字段']):
            for cell in row:
                cell.font=Font(bold=True,color='16365D')
                cell.fill=PatternFill('solid',fgColor='DAE6F5')
    def notes(d):
        return [T(d['status']),d['note']]
    def loc(d):
        return [int(d[k]) if d[k] else '' for k in 'ab']+['','']
    extra=next((p for p in pairs if any('名称' in t['titles'][p[k]] or t['titles'][p[k]].lower()=='name' for t,k in zip(tables,'ab'))),None)
    details=[]
    for d in sorted((d for d in items if d['diff']),key=lambda d:int(d['a'])):
        changed=[pairs[i] for i in d['diff']]
        details.append(loc(d)+[key(d,0),raw(d,0,extra) if extra else '',
            join(label(p) for p in changed),*[join(label(p)+'：'+raw(d,s,p) for p in changed) for s in range(2)],
            *notes(d)])
    add('字段差异及待核查',['A 原始行','B 原始行','A ID','B ID','匹配依据（A）','A 名称','差异字段',
        'A 表原值','B 表原值','核查状态','备注'],[14,14,14,14,32,24,28,46,46,20,38],details)
    for row in wb.worksheets[1].iter_rows(min_row=2,min_col=7,max_col=9):
        for cell in row:
            cell.font=Font(color='994000')
            cell.fill=PatternFill('solid',fgColor='FFF0DB')
    for s,k in enumerate('ab'):
        t=tables[s]
        ordered=sorted(pairs,key=lambda p:not p['key'])
        rows=[[int(d[k]),'', T('另一表无相同有效组合'),*notes(d),*[raw(d,s,p) for p in ordered]]
              for d in items if d['kind']=='only' and d[k]]
        add('AB'[s]+' 表未匹配',['原始行','内部 ID','系统发现','核查状态','备注']+
            [(('[Key] ' if en else '【匹配】') if p['key'] else '')+column(t,p[k],en) for p in ordered],[14,16,30,20,32]+[24]*len(pairs),rows)

    # Keep column offsets for existing report users, without exporting internal IDs.
    key_names=(' + ' if en else '与').join(label(p) for p in pairs if p['key'])
    conflicts,quality,hints=[],[],[]
    issue_order={}
    for d in items:
        if d['group']:
            conflicts.append(['',*loc(d),T('联合键重复'),key(d,int(not d['a'])),key_names+(' · ' if en else '')+T(d['reason'])+(' — not unique' if en else '，不能唯一配对'),
                            T('按组核实所有原始行'),*notes(d)])
        elif d['kind']=='review':
            conflicts.append(['',*loc(d),T('匹配字段缺失或无效'),
                              key(d,int(not d['a'])),T(d['reason']),T('核实匹配字段及其类型'),*notes(d)])
        for q in d['issues']:
            if q['reason']=='匹配字段为空':
                conflicts[-1][7]+='；'+issue_field(tables,q,en)+(' blank' if en else '为空')
                continue
            where=f"{q['side']} row {q['row']}" if en else f" {q['side']} 表第 {q['row']} 行"
            issue_order[len(quality)]=(q['side'],int(q['row']))
            quality.append(['',*loc(d),T(q['reason']),issue_field(tables,q,en),
                            where+' · '+issue_field(tables,q,en)+' · '+T(q['reason'])+' ('+(q['value'] if q['value'].strip() else T('空值'))+')',
                            T('核实原值、编号或公式缓存'),*notes(d)])
        for i in d['unknown']:
            quality.append(['',*loc(d),T('关联后不可比'),label(pairs[i]),
                            raw(d,0,pairs[i])+' ↔ '+raw(d,1,pairs[i]),T('检查类型或重算后保存'),*notes(d)])
        if category(d)=='same' and (d['note'] or d['status']!='待核查') and not d['issues']:
            quality.append(['',*loc(d),T('人工标记'),key(d,0),T('已关联，无字段差异'),T('查看备注'),*notes(d)])
    def quality_key(entry):
        i,row=entry
        return issue_order.get(i,('A' if row[1] else 'B',row[1] or row[2]))
    quality=[row for _,row in sorted(enumerate(quality),key=quality_key)]
    for c in result['candidates']:
        proof=c['proof']
        roles=proof_roles(c,len(pairs),en)
        route=('ID corroborated' if en else '编号相同，另有字段佐证') if c['priority']==1 else ('Multiple fields agree' if en else '多个业务字段相同')
        def fields(indices):
            return ', '.join(label(pairs[i]) for i in indices) or '—'
        def missing(indices):
            return ', '.join('AB'[s]+': '+label(pairs[i]) for s,i in indices) or '—'
        explanation=join([('Shared: ' if en else '共同字段：')+fields(proof['shared']+proof['zero']),
                          ('Different: ' if en else '不同字段：')+fields(proof['changed']),
                          ('Missing: ' if en else '缺失：')+missing(proof['missing']),
                          ('Unavailable: ' if en else '不可比：')+missing(proof['invalid'])])
        def values(s):
            lines=[]
            for i,p in enumerate(pairs):
                value=raw(c,s,p)
                if [s,i] in proof['invalid'] and p['ab'[s]] not in tables[s]['errors'].get(c['ab'[s]],{}):
                    value=('Unavailable: invalid number ' if en else '不可比：无法解析为数值 ')+value
                lines.append(label(p)+'：'+value)
            return join(lines)
        hints.append(['',*loc(c),T('辅助线索'),route+' / '+('Index hits: ' if en else '区分度索引命中：')+fields(proof['distinct']),
                      explanation,T('核实是否为同一记录，勿直接认定'),'','',values(0),values(1),
                      join(label(p)+'：'+roles[i] for i,p in enumerate(pairs))])
    sections=[('01  匹配依据冲突',conflicts),('02  独立数据质量问题及人工标记',quality),
              ('03  辅助关联线索',hints)]
    rows=[]
    bands=[]
    for title,group in sections:
        bands.append(len(rows)+2)
        rows.append(['',f'{T(title)}   ·   {len(group)}'+((' pairs' if group is hints else ' rows') if en else (' 对' if group is hints else ' 行'))])
        rows.extend(group if group is quality else sorted(group,key=lambda z:(z[1] or 100000,z[2] or 100000)))
    add('数据质量及匹配冲突',['问题组编号','A 原始行','B 原始行','A ID','B ID','问题类型','关联依据',
        '问题说明','建议核查方向','核查状态','备注','A表实际值','B表实际值','判断用途'],[20,14,14,14,14,32,44,64,36,22,36,48,48,58],rows)
    ws=wb.worksheets[-1]
    ws.auto_filter.ref=None
    from openpyxl.worksheet.table import Table
    for n,(band,(_,group)) in enumerate(zip(bands,sections)):
        if not group:
            continue
        # Each region gets its own header and filter.
        at=band+1
        ws.insert_rows(at)
        for j,head in enumerate(ws[1],1):
            cell=ws.cell(at,j,head.value)
            cell.font=Font(bold=True,color='16365D')
            cell.fill=PatternFill('solid',fgColor='DAE6F5')
        ws.add_table(Table(displayName='Review'+str(n+1),ref=f'A{at}:N{at+len(group)}'))
        for k in range(n+1,len(bands)): bands[k]+=1

    for row,color in zip(bands,['915323','355774','174689']):
        ws.merge_cells(start_row=row,end_row=row,start_column=2,end_column=14)
        cell=ws.cell(row,2)
        cell.fill=PatternFill('solid',fgColor=color)
        cell.font=Font(color='FFFFFF',bold=True)
        ws.row_dimensions[row].height=26
    for row in ws.iter_rows(min_row=2):
        if row[5].value==T('辅助线索'):
            ws.row_dimensions[row[0].row].height=min(405,max(110,22*len(pairs)))
    # Column roles are fixed by the report layout, not by individual values.
    for sheet,status_col in zip(wb.worksheets[1:],(10,4,4,10)):
        for cell in sheet[get_column_letter(status_col)]:
            if cell.value is not None:
                cell.alignment=center
    for sheet in wb.worksheets[2:4]:
        for col,pair in enumerate(ordered,6):
            for cell in sheet[get_column_letter(col)]:
                if pair['kind']=='number':
                    cell.alignment=right
                if cell.row>1 and cell.value in (T('空值'),'公式结果为空','Blank formula result'):
                    cell.font=Font(color='697788')
    for sheet,letters in zip(wb.worksheets[1:],('CD','B','B','ADE')):
        for letter in letters:
            sheet.column_dimensions[letter].hidden=True
    ws.freeze_panes='C2'
    out=BytesIO()
    wb.save(out)
    return out.getvalue()
