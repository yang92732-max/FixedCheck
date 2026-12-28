from unittest import TestCase
from io import BytesIO
from openpyxl import load_workbook
from test_core import table,mapping
from core import compare
from report import export
from fields import names

class Display(TestCase):
    def test_labels(self):
        ts=[table('A',[['1','x',5]],['编号','原值人民币','净值']),table('B',[['1','y',8]],['代码','资产原值','账面净值'])]
        p=mapping()
        self.assertEqual(names(ts,p),['编号','原值人民币','净值'])
        p[1]['label']=p[2]['label']='金额'
        r=compare(ts,p)
        for lang in ('zh','en'):
            w=load_workbook(BytesIO(export(ts,p,r,lang)))
            self.assertEqual(len(set(w.worksheets[1]['G2'].value.splitlines())),2)
            self.assertIn('资产原值',str(list(w.worksheets[0].values)))
            self.assertNotIn('B · 资产原值',str(list(w.worksheets[0].values)))
        self.assertEqual(p[1]['label'],'金额')

    def test_states_and_order(self):
        ts=[table(s,[[str(i),'   ' if s=='A' else 'ok',0 if s=='A' else 'bad'] for i in range(11)]) for s in 'AB']
        p=mapping()
        r=compare(ts,p)
        r['items'][0].update(status='已核实',note='首行')
        r['items'].reverse()
        w=load_workbook(BytesIO(export(ts,p,r)))
        self.assertEqual(w.worksheets[1]['K2'].value,'首行')
        self.assertEqual(w.worksheets[1]['H2'].value,'商品：空值')
        self.assertIn('不可比：无法解析为数值',str(list(w.worksheets[4].values)))
        self.assertEqual(r['items'][0]['a'],'12')

    def test_candidate_proof(self):
        from test_demo import fixture
        ts,p=fixture(True)
        r=compare(ts,p)
        c=next(h for h in r['candidates'] if h['a']=='6')
        self.assertIn([1,0],c['proof']['missing'])
        w=load_workbook(BytesIO(export(ts,p,r)))
        row=next(z for z in w.worksheets[-1].values if z[1:3]==(6,6))
        self.assertIn('C004',row[11])
        self.assertIn('空值',row[12])
        self.assertIn('编号判断',row[13])

    def test_scope(self):
        from test_demo import fixture
        for advanced,counts in [(True,[(46,46),(3,3),(43,43)]),(False,[(15,16),(1,1),(14,15)])]:
            ts,p=fixture(advanced)
            r=compare(ts,p)
            w=load_workbook(BytesIO(export(ts,p,r)))
            rows=list(w.worksheets[0].values)
            n=next(i for i,row in enumerate(rows) if row[0]=='核对范围')
            self.assertEqual([row[1:3] for row in rows[n+1:n+4]],counts)
            self.assertNotIn('汇总字段',[row[0] for row in rows])
