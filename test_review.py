from io import BytesIO
from unittest import TestCase
from openpyxl import load_workbook
from core import compare, inspect, select_rows
from test_core import table, mapping, book
from report import export

HEAD=['卡片编号','资产编码','原值','资产名称','型号','资产类别','净值']
BASE=['C1','BR1',100,'设备','MX','机械',50]


def check(a,b):
    p=mapping((0,1),7)
    p[6]['kind']='number'
    ts=[table(side,rows,HEAD) for side,rows in zip('AB',(a,b))]
    return compare(ts,p)


class Review(TestCase):
    def test_name_only(self):
        r=check([BASE],[BASE[:3]+['改名']+BASE[4:]])
        self.assertEqual(r['items'][0]['diff'],[3])
        self.assertEqual(r['counts'],[{'different':1}]*2)
        self.assertFalse(r['candidates'])

    def test_missing_each_identifier(self):
        for i in (0,1):
            b=BASE.copy()
            b[i]=None
            r=check([BASE],[b])
            self.assertEqual(r['counts'],[{'only':1},{'review':1}])
            self.assertIn(HEAD[i]+'缺失',r['candidates'][0]['description'])

    def test_changed_ids(self):
        r=check([BASE],[['X','Y']+BASE[2:]])
        self.assertEqual(len(r['candidates']),1)
        self.assertEqual(r['matched'],0)

    def test_multiple_both_directions(self):
        for n,m in [(1,2),(2,1),(2,3),(1,12)]:
            r=check([BASE]*n,[BASE]*m)
            self.assertEqual(len(r['items']),n+m)
            self.assertEqual({(c['a'],c['b']) for c in r['candidates']},
                             {(str(i+2),str(j+2)) for i in range(n) for j in range(m)})

    def test_low_signal(self):
        for row in [['X','Y',100,'设备',None,'机械',50],['X','Y',80,'另一台','MX','机械',10],
                    ['X','Y',100,'别名',None,None,None],['X','Y',200,'设备',None,None,None]]:
            self.assertFalse(check([BASE],[row])['candidates'])
        self.assertFalse(check([BASE]*40,[['X','Y']+BASE[2:]]*40)['candidates'])

    def test_unselected_empty_identifier(self):
        ts=[table(s,[[1,None,10]],HEAD[:3]) for s in 'AB']
        r=compare(ts,mapping())
        self.assertEqual((r['matched'],r['issues'],r['counts'][0]),(1,2,{'same':1}))

    def test_totals_and_exclusions(self):
        ts=[]
        for s in 'AB':
            t=inspect(book([HEAD,BASE,['小计',None,100],['C2','BR2',0.1],['合计',None,100.1],['C3','BR3',0.2]]),header=1)
            ts.append(select_rows(dict(t,name=s),s,[3,5]))
        p=mapping((0,1),7)
        p[6]['kind']='number'
        r=compare(ts,p,summary_fields=[2,6])
        self.assertEqual([x[1] for x in r['totals']],['100.3','50'])
        self.assertEqual(r['items'][-1]['a'],'6')
        wb=load_workbook(BytesIO(export(ts,p,r)))
        self.assertEqual(list(wb.worksheets[0].values)[-2][1:4],(100.30,100.30,0.00))

    def test_invalid_total(self):
        p=mapping()
        ts=[table(s,[['C','X',v]]) for s,v in zip('AB',[10,'=1+2'])]
        r=compare(ts,p,summary_fields=[2])
        self.assertEqual(r['totals'][0][1:4],['10','不可汇总','不可汇总'])
        self.assertEqual(r['counts'][0],{'unknown':1})
        wb=load_workbook(BytesIO(export(ts,p,r)))
        self.assertEqual(wb.worksheets[1].max_row,1)
        self.assertIn('重新计算',str(list(wb.worksheets[4].values)))

    def test_five_sheets(self):
        ts=[table('A',[BASE,['A','A',0],['C2','BR2',20]],HEAD),
            table('B',[['C1','BR1',200,'设备','MX','车辆',40],['B','B',0],['C2',None,20]],HEAD)]
        p=mapping((0,1),7)
        r=compare(ts,p)
        r['items'][0].update(status='已核实',note='=1+1')
        wb=load_workbook(BytesIO(export(ts,p,r)))
        summary,diff,a,b,q=wb.worksheets
        self.assertEqual([s.max_row for s in (diff,a,b)],[2,3,2])
        self.assertEqual(diff['G2'].value.splitlines(),['原值','资产类别','净值'])
        self.assertEqual((diff['J2'].value,diff['K2'].data_type),('已核实','s'))
        self.assertEqual([sum(row[i] for row in list(summary.values)[4:9]) for i in (1,2)],[3,3])
        self.assertIn('辅助线索',str(list(q.values)))

    def test_decimal_cache_and_delta(self):
        ts=[table('A',[['A','X','=1/10'],['B','X',0.2]],cached='0.1'),
            table('B',[['A','X',0.1],['B','X',0.3]])]
        p=mapping()
        r=compare(ts,p,summary_fields=[2])
        self.assertEqual(r['totals'][0][1:4],['0.3','0.4','0.1'])
        self.assertEqual(r['counts'][0],{'same':1,'different':1})
        self.assertEqual(list(load_workbook(BytesIO(export(ts,p,r))).worksheets[0].values)[-1][1:4],(0.30,0.40,0.10))

    def test_repeated_column_does_not_change_key(self):
        data=[BASE,['C1','BR2',100,'设备','MX','机械',50]]
        r=check(data,data[::-1])
        self.assertEqual((r['matched'],r['issues'],r['ambiguous']),(2,4,0))
        self.assertFalse(r['candidates'])

    def test_candidate_counts_and_explanation(self):
        r=check([BASE],[BASE,BASE])
        self.assertEqual(r['involved'],[1,2])
        self.assertEqual(len(r['candidates']),2)
        self.assertEqual(r['counts'],[{'review':1},{'review':2}])
        for c in r['candidates']:
            self.assertIn('共同字段',c['description'])
            self.assertIn('缺失或无效：无',c['description'])

    def test_display_rounding_after_subtraction(self):
        p=mapping()
        ts=[table(s,[['ID','商品',v], [s,'商品',None]]) for s,v in zip('AB',['1.004','1.005'])]
        r=compare(ts,p,summary_fields=[2])
        self.assertEqual(r['totals'][0][1:4],['1.004','1.005','0.001'])
        self.assertEqual(r['display_totals'][0][1:4],['1.00','1.01','0.00'])
        self.assertIn('B 空 1',r['display_totals'][0][-1])

    def test_totals_separate_from_mapping(self):
        p=mapping()
        ts=[table(s,[['A','B',10]]) for s in 'AB']
        before=compare(ts,p)
        after=compare(ts,p,summary_fields=[2])
        self.assertEqual(before['totals'],[])
        self.assertEqual(after['totals'][0][1:4],['10','10','0'])
        for k in ('items','counts','candidates','stats'):
            self.assertEqual(before[k],after[k])
        with self.assertRaises(ValueError):
            compare(ts,p,summary_fields=[0])
