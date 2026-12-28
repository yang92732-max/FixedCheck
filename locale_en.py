"""English labels for system-generated text only."""
import re

TEXT=dict(line.split('|',1) for line in """核对总览|Overview
字段差异及待核查|Field differences
A 表未匹配|Unmatched A
B 表未匹配|Unmatched B
数据质量及匹配冲突|Quality and conflicts
项目|Metric
A 表 / 数量|A / Count
B 表 / 单位|B / Unit
范围 / 对数|Scope / Pairs
说明|Notes
主分类|Primary classes
A 行数|A rows
B 行数|B rows
关联对数|Pairs
统计口径|Definition
已关联且全部一致|Matched, identical
已关联但存在差异|Matched with differences
仅有不可比项|Linked, not comparable
匹配冲突及待核查|Key conflicts and review
单边未匹配|Unmatched
互斥分类|Exclusive
有效明细|In-scope rows
两侧各自勾稽|Both sides verified
成功关联|Linked
含差异及不可比|Includes differences and unavailable values
差异字段数|Changed fields
处|fields
同一对可有多处|A pair may have several differences
质量提示合计|Quality alerts
条|alerts
空键提示归入第五表第 1 区，不重复列示|Missing keys appear in section 1 only
辅助线索（去重）|Distinct candidates
A 行 / B 行 / 候选对，不计入主分类|A rows / B rows / pairs, excluded from counts
字段用途|Usage
A表原始字段|Original field A
B表原始字段|Original field B
比较方式|Type
汇总|Sum
匹配和比较|Key and compare
仅比较|Compare
数值|Number
文本|Text
是|Yes
否|No
确认后的全部有效明细|All confirmed rows
含未匹配和待核查|Includes review and unmatched
已排除行不计|Exclusions omitted
缺失不按零值处理|Blanks are not zero
按原精度计算后显示两位小数|Full precision before display
汇总字段|Field
A 表合计|A total
B 表合计|B total
差额（B表 − A表）|Difference (B − A)
数据质量|Quality
不可汇总|Unavailable
A 原始行|A source row
B 原始行|B source row
匹配依据（A）|Key (A)
A 名称|Name (A)
差异字段|Changed fields
A 表原值|Source A
B 表原值|Source B
核查状态|Review status
备注|Notes
原始行|Source row
内部 ID|Record ID
系统发现|Observation
另一表无相同有效组合|No corresponding valid key
问题组编号|Group
问题类型|Issue
关联依据|Evidence
问题说明|Explanation
建议核查方向|Review guidance
联合键重复|Duplicate key
按组核实所有原始行|Check every source row in the group
匹配字段缺失或无效|Missing or invalid key
核实匹配字段及其类型|Check key values and types
核实原值、编号或公式缓存|Check values, IDs or formula cache
关联后不可比|Unavailable comparison
检查类型或重算后保存|Check type or recalculate and save
人工标记|Manual review
已关联，无字段差异|Linked, no differences
查看备注|See notes
辅助线索|Candidate
核实是否为同一记录，勿直接认定|Verify manually before linking
01  匹配依据冲突|01  Key conflicts
02  独立数据质量问题及人工标记|02  Independent quality issues and manual reviews
03  辅助关联线索|03  Candidate links
待核查|Pending
已核实|Verified
重复录入|Duplicate entry
资产拆分|Asset split
资产合并|Asset merger
确认同一条记录|Same record
确认不同记录|Different records
确认重复记录|Confirmed duplicate
确认存在其他差异|Other difference
等待补充资料|Awaiting information
其他|Other
编号重复|Duplicate identifier
编号格式冲突|Identifier format collision
编号为空|Missing identifier
无法解析为数值|Invalid number
公式无可读结果，请在 Excel 中重新计算并保存|Recalculate and save in Excel
空值|Blank
原始读取|Source rows
已排除|Excluded
数量勾稽通过|Row coverage verified
A表实际值|Source A values
B表实际值|Source B values
判断用途|Evidence roles
标准名称|Display label""".splitlines())

def translate(value):
    if not isinstance(value,str): return value
    if value in TEXT: return TEXT[value]
    if value.startswith('组合重复'):
        a,b=re.findall(r'\d+',value)
        return f'Duplicate key (A {a}, B {b})'
    if value.startswith('Excel 错误值'):return value.replace('错误值','error')
    return value

TEXT.update({
    '核对范围':'Scope','A表':'Table A','B表':'Table B',
    '原始读取 = 确认排除 + 有效核对':'Source = excluded + in scope',
    '原始读取记录':'Source rows','区域非空行，可能含小计及合计行':'Nonempty rows, possibly including totals',
    '确认排除记录':'Confirmed exclusions','不参与核对及汇总':'Excluded from comparison and totals',
    '有效核对记录':'In-scope rows','包含一致、有差异、不可比及冲突':'Identical, changed, unavailable and conflicting',
    '含两侧单边，已排除行不计':'Includes unmatched rows, excludes removed rows',
    '零值有效，空值不按零计':'Zero counts, blanks skipped',
    '无效金额另示，按原精度计算':'Invalid amounts flagged, full precision used'
})
