"""Presentation metadata. Never used to choose keys or candidate evidence."""
from collections import Counter
from openpyxl.utils import get_column_letter


def column(t, j, en=False):
    title = t['titles'][j] or ('Unnamed' if en else '未命名')
    letter = get_column_letter(j+1)
    return f'{title} (Excel column {letter})' if en else f'{title}（Excel第{letter}列）'


def names(tables, pairs, en=False):
    base = [(p.get('label') or '').strip() or tables[0]['titles'][p['a']]
            or column(tables[0],p['a'],en) for p in pairs]
    counts = Counter(base)
    return [v if counts[v]==1 else
            v+(' [A: ' if en else '〔A表：')+column(tables[0],p['a'],en)+(']' if en else '〕')
            for v,p in zip(base,pairs)]


def issue_field(tables,q,en=False):
    t=tables['AB'.index(q['side'])]
    return column(t,t['cols'].index(q['field']),en) if q['field'] in t['cols'] else q['field']


def proof_roles(candidate, count, en):
    """Show the evaluated sets, without claiming any single value establishes identity."""
    e=candidate['proof']
    strong=candidate['priority']==1
    def role(i):
        if i in e['zero']:
            return 'Zero, not evidence' if en else '双方为零，不作依据'
        if i not in e['shared']:
            return 'Not evidence' if en else '不作依据'
        parts=[]
        if i in e['distinct']:
            parts.append('Index hit' if en else '区分度索引命中')
        if strong and i in e['identifiers']:
            parts.append('ID check' if en else '编号判断')
        if i in e['support']:
            parts.append('Support count' if en else '佐证字段计数')
            if not strong and i in e['descriptive']:
                parts.append('Description check' if en else '描述字段判断')
        return ' / '.join(parts) or ('Shared only' if en else '仅共同值')
    return [role(i) for i in range(count)]
