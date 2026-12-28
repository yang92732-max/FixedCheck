from io import BytesIO
from unittest import TestCase
from openpyxl import load_workbook
from test_core import table, mapping
from core import compare
from report import export
from test_demo import fixture


class Release(TestCase):
    def test_internal_columns_and_business_ids(self):
        ts,p=fixture(True)
        result=compare(ts,p)
        for lang in ('zh','en'):
            w=load_workbook(BytesIO(export(ts,p,result,lang)))
            for sh,letters in zip(w.worksheets[1:],('CD','B','B','ADE')):
                for letter in letters:
                    self.assertTrue(sh.column_dimensions[letter].hidden)
            values=str([list(sh.values) for sh in w])
            self.assertNotRegex(values,r'\b(?:[AB]-G?\d{3,}|K\d{4})\b')
            self.assertIn('Z008',values)
            self.assertEqual(len(w.worksheets[-1].tables),3)
            bands=list(w.worksheets[-1].merged_cells.ranges)
            self.assertEqual(len(bands),3)
            for band in bands:
                self.assertEqual(band.min_col,2)
                self.assertTrue(w.worksheets[-1].cell(band.min_row,2).value)
            self.assertTrue(any(r[1:3]==(9,10) for r in w.worksheets[-1].values))

    def test_do_not_strip_real_codes_or_notes(self):
        ts=[table(s,[['K0001','CARD0008',amount]]) for s,amount in zip('AB',[10,20])]
        pairs=mapping()
        r=compare(ts,pairs)
        r['items'][0]['note']='A-G001'
        w=load_workbook(BytesIO(export(ts,pairs,r)))
        row=list(w.worksheets[1].values)[1]
        self.assertEqual((row[0],row[1],row[4],row[10]),(2,2,'K0001','A-G001'))
