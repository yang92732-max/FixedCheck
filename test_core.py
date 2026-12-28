"""Regression tests on physical workbooks. All fixtures are synthetic."""
from io import BytesIO
from pathlib import Path
from unittest import TestCase
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from core import compare, inspect, select_rows
from report import export


def book(rows, cached=None, text_cache=False):
    wb=Workbook()
    for row in rows:
        wb.active.append(row)
    buf=BytesIO()
    wb.save(buf)
    if cached is None:
        return buf.getvalue()
    # OpenPyXL does not calculate formulas. Supply a known saved value just for this fixture.
    out=BytesIO()
    with ZipFile(buf) as z, ZipFile(out,'w') as dst:
        for name in z.namelist():
            xml=z.read(name)
            if name=='xl/worksheets/sheet1.xml':
                from xml.etree import ElementTree as ET
                root=ET.fromstring(xml)
                targets=root.findall('.//{*}c[{*}f]')
                assert len(targets)==sum(c.data_type=='f' for row in wb.active for c in row)
                for cell in targets:
                    value=cell.find('{*}v')
                    assert value is not None
                    value.text=str(cached)
                    if text_cache:
                        cell.set('t','str')
                xml=ET.tostring(root,encoding='utf-8')
            dst.writestr(name,xml)
    return out.getvalue()


def table(s,rows,headers=('订单号','商品','金额'),cached=None):
    raw=book([headers,*rows],cached)
    return select_rows(dict(inspect(raw,header=1),name=s+'.xlsx'),s,[])


def mapping(keys=(0,),n=3):
    return [dict(a=i,b=i,key=i in keys,kind='number' if i==2 else 'text') for i in range(n)]


def run(a,b,keys=(0,)):
    return compare([table('A',a),table('B',b)],mapping(keys))


ROW=['001','设备',100]


class Matching(TestCase):
    def test_no_key(self):
        with self.assertRaisesRegex(ValueError,'至少'):
            run([ROW],[ROW],())

    def test_broken_mapping(self):
        p=mapping()
        p[1]['b']=0
        with self.assertRaises(ValueError):
            compare([table(s,[ROW]) for s in 'AB'],p)

    def test_generic_different_layouts(self):
        a=table('A',[ROW])
        raw=book([['说明'],[],['价格','编码','货物'],['单位元'],[105,'001','设备']])
        b=select_rows(inspect(raw,header=3,start=5,end=5),'B',[])
        p=mapping()
        for pair,j in zip(p,[1,2,0]):
            pair['b']=j
        d=compare([a,b],p)['items'][0]
        self.assertEqual((d['a'],d['b'],d['kind'],d['diff']),('2','5','linked',[2]))

    def test_unselected_differences(self):
        d=run([ROW],[['001','耗材',110]])['items'][0]
        self.assertEqual(d['kind'],'linked')
        self.assertEqual(d['diff'],[1,2])

    def test_combination_resolves_repeated_column(self):
        rows=[ROW,['001','文具',200]]
        r=run(rows,rows[::-1],(0,1))
        self.assertEqual(r['matched'],2)
        self.assertEqual(r['stats'][0][0]['repeated'],2)
        self.assertEqual(r['stats'][0][-1]['unique'],2)
        self.assertEqual([d['b'] for d in r['items']],['3','2'])

    def test_ambiguous_all_members(self):
        for m,n in [(1,2),(2,1),(2,2),(3,1)]:
            with self.subTest(m=m,n=n):
                r=run([ROW]*m,[ROW]*n)
                self.assertEqual(r['matched'],0)
                self.assertEqual(r['ambiguous'],m+n)
                self.assertEqual({d['group'] for d in r['items']},{'K0001'})
                self.assertTrue(all(d['kind']=='review' for d in r['items']))

    def test_duplicates_in_one_bucket_do_not_block_others(self):
        other=['002','设备',100]
        r=run([ROW,other],[ROW,ROW,other])
        self.assertEqual((r['matched'],r['ambiguous']),(1,3))

    def test_high_frequency_no_cartesian_product(self):
        a=[[str(i),'设备',100] for i in range(100)]
        r=run(a,a,(1,))
        self.assertEqual(len(r['items']),200)
        self.assertEqual(r['matched'],0)
        self.assertEqual(run(a,a)['matched'],100)

    def test_empty_keys_never_equal(self):
        r=run([[' ',1,0]],[[None,1,0]])
        self.assertEqual(r['invalid'],2)
        self.assertEqual(r['stats'][0][-1]['blank'],1)
        self.assertEqual(r['matched'],0)

    def test_zero_as_key(self):
        self.assertEqual(run([['a','a',0]],[['b','b','0.00']],(2,))['matched'],1)

    def test_empty_optional(self):
        d=run([['a',None,0]],[['a',None,0]])['items'][0]
        self.assertEqual((d['kind'],d['diff'],d['empty']),('linked',[],[1]))

    def test_text_preserves_identifier(self):
        for code in ('1','0 01','0-01'):
            r=run([ROW],[[code,'设备',100]])
            self.assertEqual([d['kind'] for d in r['items']],['only','only'])

    def test_independent_identifiers(self):
        headers=['明细号','资产编码','卡片编号']
        ts=[table(s,[['1','X','Y'],['2','X','Y']],headers) for s in 'AB']
        for n in (1,3):
            p=mapping(n=n)
            p[-1]['kind']='text'
            r=compare(ts,p)
            self.assertEqual(r['matched'],2)
            self.assertEqual(r['issues'],8)
            self.assertEqual(len({q['group'] for d in r['items'] for q in d['issues']}),4)

    def test_format_collision(self):
        ts=[table(s,[['1','T-1'],['2','T 1']],['明细号','资产编码']) for s in 'AB']
        r=compare(ts,mapping(n=2))
        self.assertEqual(r['matched'],2)
        self.assertEqual(r['issues'],4)

    def test_amounts(self):
        for x,y in [(1000,'1,000.00'),(0,'0.00')]:
            self.assertFalse(run([['a','a',x]],[['a','a',y]])['items'][0]['diff'])
        self.assertEqual(run([ROW],[['001','设备','错误']])['items'][0]['unknown'],[2])

    def test_cached_formula(self):
        a=table('A',[['001','设备','=50+50']],cached=100)
        for value in [100,'=20*5']:
            b=table('B',[['001','设备',value]],cached=100)
            for keys in [(0,),(2,)]:
                r=compare([a,b],mapping(keys))
                self.assertEqual(r['matched'],1)
                self.assertFalse(r['items'][0]['diff'])
                self.assertFalse(r['items'][0]['unknown'])
        b=table('B',[['001','设备',101]])
        self.assertEqual(compare([a,b],mapping())['items'][0]['diff'],[2])

    def test_no_cache(self):
        row=['001','设备','=1+1']
        r=run([row],[ROW])
        self.assertEqual(r['items'][0]['unknown'],[2])
        self.assertIn('重新计算',r['items'][0]['issues'][0]['reason'])
        self.assertEqual(run([row],[row],(2,))['invalid'],2)

    def test_error_value(self):
        d=run([['001','设备','#DIV/0!']],[ROW])['items'][0]
        self.assertIn('错误值',d['issues'][0]['reason'])

    def test_physical_rows_and_ids(self):
        raw=book([['标题'],[],['编号','数量'],ROW,[],['小计'],ROW,['合计'],['总计']])
        t=inspect(raw,header=3)
        self.assertEqual(list(t['hints']),['6','8','9'])
        self.assertEqual(select_rows(t,'A',t['hints'])['ids'],{'4':'A-0001','7':'A-0002'})
        self.assertIn('6',t['rows'])
        with self.assertRaises(ValueError):
            select_rows(t,'A',t['rows'])

    def test_demo_export(self):
        ts=[]
        for s in 'AB':
            path=Path(__file__).parent/'examples'/f'{s}.xlsx'
            t=inspect(path.read_bytes())
            ts.append(select_rows(dict(t,name=path.name),s,t['hints']))
        p=mapping((7,),8)
        r=compare(ts,p)
        self.assertEqual((r['matched'],r['ambiguous'],len(r['items'])),(10,3,19))
        self.assertEqual(sum(bool(d['diff']) for d in r['items']),8)
        for s,k in enumerate('ab'):
            self.assertEqual(sorted(d[k] for d in r['items'] if d[k]),sorted(ts[s]['rows']))
        r['items'][1]['note']='=1+2'
        wb=load_workbook(BytesIO(export(ts,p,r)))
        self.assertEqual(wb.sheetnames,['核对总览','字段差异及待核查','A 表未匹配','B 表未匹配','数据质量及匹配冲突'])
        ws=wb.worksheets[1]
        self.assertEqual(ws['K2'].data_type,'s')
        self.assertEqual(ws['K2'].value,'=1+2')
        self.assertTrue(any('12000' in row[7] and '6000' in row[8] for row in ws.values))
        self.assertNotIn('总计',str([list(s.values) for s in wb]))
        self.assertEqual(ws.max_row,9)
        self.assertEqual(wb.worksheets[4].max_row,7+r['issues']+r['ambiguous']+len(r['candidates']))
