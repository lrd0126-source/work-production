import unittest
from excel_io import rates_table

class ExcelRatesTests(unittest.TestCase):
    def test_columns_and_percent(self):
        for offset in (0,1):
            data=[[None]*offset+['P/NO','발주비율'],[None]*offset+['A',1],[None]*offset+['B','50%'],[None]*offset+['A',0.2]]
            self.assertEqual(rates_table(data),{'A':1,'B':0.5})
    def test_title_rows(self):
        self.assertEqual(rates_table([['설명'],['품번','비율'],['A',0]]),{'A':0})
    def test_invalid_values(self):
        for v in (None,'오류',float('nan'),-1):
            with self.assertRaises(ValueError): rates_table([['P/NO','발주비율'],['A',v]])
    def test_unrelated_sheet(self):
        self.assertIsNone(rates_table([['다른자료',1]]))
