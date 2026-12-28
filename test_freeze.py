"""Only synthetic workbooks are used for UI boundary checks."""
from io import BytesIO
from unittest import TestCase
from openpyxl import load_workbook
from core import compare, inspect, select_rows
from report import export
from test_core import book, table, mapping


class Freeze(TestCase):
    def test_formula_display_does_not_infer_a_missing_cache(self):
        original = book([['订单号','商品','金额'],['001','=" "','0']])
        self.assertIn('公式无可读结果', inspect(original, header=1)['errors']['2'][1])
        cached = book([['订单号','商品','金额'],['001','=" "','0']], cached=' ', text_cache=True)
        a = select_rows(dict(inspect(cached,header=1), name='A.xlsx'),'A',[])
        self.assertEqual(a['formulaBlanks'],{'2':[1]})
        b = table('B',[['001','设备',0]])
        result = compare([a,b],mapping())
        self.assertEqual(result['items'][0]['diff'],[1])
        for lang,label in [('zh','公式结果为空'),('en','Blank formula result')]:
            w = load_workbook(BytesIO(export([a,b],mapping(),result,lang)))
            self.assertIn(label,w.worksheets[1]['H2'].value)

    def test_unnamed_column_locations(self):
        raw = book([['编号',None,None,None,'备注'],['001',None,0,'=1',None]])
        data = inspect(raw,header=1)
        self.assertEqual(data['titles'],['编号','','','','备注'])
        self.assertEqual(data['rows']['2'][2],'0')
        self.assertIn(3,data['errors']['2'])
