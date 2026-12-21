import unittest
import tempfile
from pathlib import Path
from datetime import date
from source_inputs import *
from path_auto import discover,discover_sources

def closing(rows):
    return [[None,'P/NO&제번']+[None]*8+['차이']]+[[None,k]+[None]*8+[v] for k,v in rows]

class Sources(unittest.TestCase):
    def test_aggregate_both_files_and_numeric_text(self):
        self.assertEqual(delivered_from_tables([('a',closing([('WO1PN1',12),('WO1PN1',-2)])),('b',closing([('WO1PN1','1,000')]))]),{'WO1PN1':1010})
    def test_stock_first_occurrence_not_sum(self):
        h=[None,'P/NO']+[None]*14+['총재고']
        row=lambda v:[None,'PN1']+[None]*14+[v]
        self.assertEqual(stocks_from_table([h,[],row('35,808'),row(None)]),{'PN1':35808})
    def test_bad_value_stops(self):
        with self.assertRaises(ValueError):delivered_from_tables([('a',closing([('PN','#VALUE!')]))])
    def test_year_boundary(self):
        self.assertEqual(closing_date('마감 - 1231.xls',date(2027,1,1)),date(2026,12,31))
    def test_discovery_separates_raw_and_inventory(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);today=date(2026,11,12)
            names=['PLAN_LIST(20261112)S7.xls','PLAN_LIST(20261112)S2,S7.xls','26년직거래 마감 - 1111.xls','이세놀행 마감시트(옥) - 1111.xls','26년직거래 마감 - 1110.xls']
            for n in names:(root/n).touch()
            sources=discover_sources(root,{},today,downloads=root)
            self.assertEqual(Path(sources['closing_direct']).name,names[2])
            self.assertEqual(Path(sources['inventory']).name,names[1])
            self.assertEqual(Path(discover(root,{},today,downloads=root,desktop=root)['current']).name,names[0])
            self.assertEqual(validate_sources(sources,today),date(2026,11,11))
            sources['closing_other']=sources['closing_direct']
            with self.assertRaises(ValueError):validate_sources(sources,today)
    def test_wrong_dates_and_missing_sources(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d);today=date(2026,11,12)
            paths={}
            for k,n in [('closing_direct','직거래 마감 - 1111.xls'),('closing_other','이세놀행 마감 - 1110.xls'),('inventory','PLAN_LIST(20261112)S2,S7.xls')]:
                (root/n).touch();paths[k]=str(root/n)
            with self.assertRaises(ValueError):validate_sources(paths,today)
            self.assertFalse(discover_sources(root,{},today,downloads=root)['closing_other'])
    def test_sheet_selection_excludes_ratio_sheet(self):
        from types import SimpleNamespace as NS
        class Sheet:
            def __init__(self,name,values):self.Name=name;self.data=values
            def Cells(self,r,c):return NS(Value2=cell(self.data[r-1],c-1))
        table=closing([('WO1PN1',3)])
        book=NS(Name='마감.xls',Worksheets=[Sheet('발주비율',[['P/NO','발주비율']]),Sheet('마감시트',table)])
        self.assertEqual(select_table(book,'closing',lambda s:s.data),table)
        book.Worksheets.append(Sheet('복사',table))
        with self.assertRaises(ValueError):select_table(book,'closing',lambda s:s.data)


    def test_w_combines_both_closings_for_numeric_work_order(self):
        from test_core import raw_rows, prev_rows
        from core import build
        raw = raw_rows([100], ['20261007'])
        raw[2][2] = 12345.0
        totals = delivered_from_tables([
            ('마감1', closing([('12345PN', 12)])),
            ('마감2', closing([('12345\xa0PN', '8')])),
        ])
        result = build(raw, prev_rows([]), {'PN': 1}, {'PN': 50}, totals,
                       date(2026,10,7), date(2026,10,6), set())
        self.assertEqual(result['rows'][0]['v'][22], 20)
        self.assertEqual(result['rows'][0]['v'][23], 50)
