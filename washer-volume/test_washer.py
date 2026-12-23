from datetime import date
import unittest
from closing import extract_rates, read_closings
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock, patch
import reference_path
from core import enrich_model, rate_differences, apply_selected, build_rows
from weekly_input import import_plan


class WasherTests(unittest.TestCase):
    def test_first_launch_downloads(self):
        with TemporaryDirectory() as tmp, patch.object(Path, 'home', return_value=Path(tmp)):
            downloads = Path(tmp) / 'Downloads'
            template = Path(tmp) / '물동 원본파일(발주비율)★.xlsx'
            template.touch()
            source = downloads / '세탁기물동_자동작성' / template.name
            source.parent.mkdir(parents=True)
            source.touch()
            plan = downloads / 'Week_Plan_List.xls'
            plan.touch()
            for saved in ({}, {'source':str(template), 'plan':str(template)}):
                self.assertEqual(reference_path.startup_paths(template, saved), (source, str(plan)))

    def test_missing_standard_paths(self):
        with TemporaryDirectory() as tmp, patch.object(Path, 'home', return_value=Path(tmp)):
            template = Path(tmp) / '양식.xlsx'
            template.touch()
            previous = Path(tmp) / '수정양식.xlsx'
            previous.touch()
            downloads = Path(tmp) / 'Downloads'
            downloads.mkdir()
            (downloads / 'Week_Plan_List (1).xls').touch()
            self.assertEqual(reference_path.startup_paths(template, {}), (template, ''))
            saved = {'source':str(previous), 'plan':str(downloads / '다른계획.xls')}
            self.assertEqual(reference_path.startup_paths(template, saved), (previous, saved['plan']))

    def test_discovery(self):
        with TemporaryDirectory() as folder:
            for name in ('세테 마감(1231).xls', '세테 마감(0102).xls', '26년직거래 마감 - 1231.xls',
                         '~$세테 마감(0103).xls', '무관0103.xlsx', '과거 마감1211.xlsx', '미래 마감0105.xls'):
                (Path(folder)/name).touch()
            found = reference_path.closing_files(folder, date(2027,1,3))
            self.assertEqual({p.name for p in found}, {'세테 마감(0102).xls','26년직거래 마감 - 1231.xls'})

    def test_closings(self):
        excel = MagicMock()
        books = []
        for value in ('50%',0):
            book, sheet = MagicMock(), MagicMock()
            sheet.Name = '발주 비율'
            book.Worksheets = [sheet]
            used = sheet.UsedRange
            used.Rows.Count, used.Columns.Count = 4, 3
            used.Value2 = [('제목',None,None),('P/NO','업체명','발주비율'),
                           ('A1',None,value),('A2',None,'오류')]
            books.append(book)
        excel.Workbooks.Open.side_effect = books
        raw = [(None,'A1',2,3,4)]
        rows, warnings = read_closings(excel,[Path('a.xls'),Path('b.xls')],raw,lambda _:None)
        self.assertEqual([r[3] for r in rows],[.5,0])
        self.assertIn('충돌',warnings[0])
        self.assertEqual(enrich_model(raw,[],rows,{})[1],[])
        for book in books:
            book.Close.assert_called_once_with(SaveChanges=False)
        self.assertEqual(extract_rates([('품번','발주비율'),('A1',0)]),[('A1',None,None,0)])
        with self.assertRaises(ValueError):
            extract_rates([('품번','SL 점유율')])

    def test_selection(self):
        parts = ['A1','A2','A3','A4','A5','A6','A7','A8']
        raw = [(None,p,10,20,30) for p in parts]
        models = [[p,None,None,v,None,None,None] for p,v in zip(parts,[0,1,1,None,1,1,1])]
        refs = [(p,None,None,'50%') for p in parts] + [('A5',None,None,0)]
        fixed, excluded = {'A2':2}, ['A3']
        differences = rate_differences(raw,models,refs,fixed,excluded)
        self.assertEqual(differences, {'A1':(0,.5),'A6':(1,.5),'A7':(1,.5)})
        updated, changes, _ = enrich_model(raw,models,refs,fixed,excluded)
        self.assertEqual([r[1] for r in changes], ['A4','A8'])
        self.assertFalse(apply_selected(updated,differences,set()))
        apply_selected(updated,differences,{'A6'})
        rows,_ = build_rows(raw,updated,fixed,excluded)
        self.assertEqual([row[3] for row in rows], [0,2,.5,1,.5,1,.5])
        self.assertEqual(models[5][3],1)

    def test_paths(self):
        with TemporaryDirectory() as folder, patch.object(reference_path,'INPUTS',Path(folder)/'inputs.json'):
            self.assertEqual(reference_path.load_inputs(),{})
            paths = dict(source='물동.xlsx',reference='비율.xlsx',plan='')
            reference_path.save_inputs(**paths)
            self.assertEqual(reference_path.load_inputs(),paths)

    def test_weekly(self):
        excel, sheet, target = MagicMock(), MagicMock(), MagicMock()
        book = excel.Workbooks.Open.return_value
        sheet.Name = 'Week_Plan_List'
        book.Worksheets = [sheet]
        sheet.Cells.return_value.End.return_value.Row = 3
        target.UsedRange.Row, target.UsedRange.Rows.Count = 1, 42
        cells = {}
        target.Range.side_effect = lambda key: cells.setdefault(key,MagicMock())
        values = (('사업부','품번',*range(17)),(None,None,*range(1,18)),('DFZ','A1',*range(17)))
        sheet.Range.return_value.Value2 = values
        import_plan(excel,'test.xlsx',target)
        book.Close.assert_called_once_with(SaveChanges=False)
        cells['A3:S42'].ClearContents.assert_called_once()
        self.assertEqual(cells['A3:S3'].Value2,values[2:])
        self.assertEqual(cells['C1:N2'].Value2,tuple(row[2:14] for row in values[:2]))
        sheet.Range.return_value.Value2 = values[::-1]
        with self.assertRaises(ValueError):
            import_plan(excel,'test.xlsx',target)
        cells['A3:S42'].ClearContents.assert_called_once()


if __name__ == '__main__':
    unittest.main()
