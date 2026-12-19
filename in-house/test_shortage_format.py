import unittest,re
from types import SimpleNamespace as NS
from shortage_format import repair, verify
class Conditions:
    def __init__(self): self.formulas=[]
    def Delete(self): self.formulas=[]
    def Add(self,Type,Operator,Formula1):
        self.formulas.append(Formula1)
        return NS(Interior=NS(Color=None))
class Sheet:
    def __init__(self):self.cells={}
    def Range(self,address):
        n=int(re.search(r'\d+',address)[0])
        if not hasattr(self,'bands'):self.bands={}
        sheet=self
        class BandConditions(Conditions):
            def Delete(self):
                super().Delete()
                for c in range(11,22):sheet.Cells(n,c).FormatConditions.Delete()
        return self.bands.setdefault(n,NS(FormatConditions=BandConditions()))
    def Cells(self,r,c):
        return self.cells.setdefault((r,c),NS(FormatConditions=Conditions(),DisplayFormat=NS(Interior=NS(Color=16777215))))
class Tests(unittest.TestCase):
    def test_continuity_and_repeat(self):
        rows=[[None]*25 for _ in range(7)];row=rows[5]
        row[3]='EAD65926028-22';row[8]=100;row[10:13]=[50,60,-200]
        rows[6][3]='EAD65926029-22';rows[6][8]='#N/A'
        sh=Sheet();repair(sh,rows);repair(sh,rows)
        for c in range(11,22):
            fs=sh.Cells(6,c).FormatConditions.formulas
            self.assertEqual(len(fs),1)
            self.assertIn('MAX(SUM($K6:$K6)',fs[0])
            if c>=12:self.assertIn('SUM($K6:$L6)',fs[0])
            sh.Cells(6,c).DisplayFormat.Interior.Color=65535 if c>=12 else 16777215
        self.assertFalse(any(r==7 for r,c in sh.cells))
        verify(sh,rows)
        sh.Cells(6,21).DisplayFormat.Interior.Color=16777215
        with self.assertRaises(RuntimeError):verify(sh,rows)

    def test_normal_row_one_rule_and_dynamic_formula(self):
        rows=[[None]*25 for _ in range(6)]
        rows[5][3]='EAD65926028-22';rows[5][8]=100
        rows[5][10:13]=[50,60,0]
        sh=Sheet();repair(sh,rows);repair(sh,rows)
        self.assertEqual(sh.bands[6].FormatConditions.formulas,
                         ['=IFERROR(SUM($K6:K6)>$I6,FALSE)'])
        self.assertTrue(all(not sh.Cells(6,c).FormatConditions.formulas for c in range(11,22)))
    def test_fixed_row_untouched(self):
        rows=[[None]*25 for _ in range(6)]
        rows[5][3]='EAD65926028-22';rows[5][8]=100
        sh=Sheet();repair(sh,rows,skip={5})
        self.assertEqual(sh.cells,{})
