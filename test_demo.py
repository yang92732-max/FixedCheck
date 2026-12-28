from pathlib import Path
from unittest import TestCase
from core import inspect,select_rows,compare

def fixture(advanced):
    tables=[]
    for side in 'AB':
        name=('advanced_' if advanced else '')+side+'.xlsx'
        t=inspect((Path(__file__).parent/'examples'/name).read_bytes())
        tables.append(select_rows(dict(t,name=name),side,list(t['hints'])))
    pairs=[dict(a=i,b=i,key=i in ((0,1) if advanced else (7,)),kind='number' if i in ((3,4) if advanced else (2,3,4)) else 'text') for i in range(len(t['titles']))]
    return tables,pairs

class Demo(TestCase):
    def verify(self,advanced,counts,diffs,hints):
        ts,p=fixture(advanced)
        r=compare(ts,p)
        self.assertEqual([[c[k] for k in ('same','different','review','only')] for c in r['counts']],counts)
        self.assertEqual({int(d['a']):d['diff'] for d in r['items'] if d['diff']},diffs)
        self.assertEqual(sorted((int(d['a']),int(d['b'])) for d in r['candidates']),hints)
        return r

    def test_basic(self):
        self.verify(False,[[2,8,1,3],[2,8,2,3]],{4:[0],5:[0],6:[1],7:[2],8:[3],9:[6],10:[1,2],14:[2,3,4,5,6]},[(13,13),(13,17)])

    def test_advanced(self):
        r=self.verify(True,[[27,5,3,8],[27,5,5,6]],{4:[2],5:[3,4],18:[3],19:[4],20:[5,6]},
                      [(6,6),(7,7),(8,8),(9,9),(9,10),(10,11),(11,11),(21,21),(22,22)])
        self.assertEqual(r['invalid'],2)
        self.assertEqual(r['ambiguous'],6)
        self.assertTrue(any(d['kind']=='linked' and d['issues'] for d in r['items']))

    def test_bilingual_reports(self):
        from openpyxl import load_workbook
        from io import BytesIO
        from report import export
        ts,p=fixture(True)
        r=compare(ts,p,summary_fields=[3,4])
        r['items'][1].update(note='=A1',status='已核实')
        for lang in ('zh','en'):
            w=load_workbook(BytesIO(export(ts,p,r,lang)))
            self.assertEqual(len(w.worksheets),5)
            self.assertEqual(w.worksheets[0].cell(w.worksheets[0].max_row,2).data_type,'n')
            self.assertEqual(w.worksheets[1]['K2'].data_type,'s')
            self.assertEqual(w.worksheets[1]['J2'].value,'Verified' if lang=='en' else '已核实')
            self.assertEqual(len(w.worksheets[4].tables),3)
            self.assertIn('100.001',str(list(w.worksheets[1].values)))
