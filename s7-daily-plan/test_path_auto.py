import unittest
import tempfile
from pathlib import Path
from datetime import date
from path_auto import discover,file_date

class Paths(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.home=Path(self.tmp.name);self.root=self.home/'app';self.root.mkdir()
        self.downloads=self.home/'Downloads';self.downloads.mkdir()
        self.desktop=self.home/'Desktop';self.plans=self.desktop/'필수파일'/'s7계획서';self.plans.mkdir(parents=True)
    def touch(self,folder,name):
        p=folder/name;p.touch();return str(p)
    def scan(self,day=date(2026,11,12),settings=None):
        return discover(self.root,settings or {},day,self.downloads,self.desktop)
    def test_daily_and_exclude_same_day(self):
        today=self.touch(self.downloads,'PLAN_LIST(20261112)S7.xls')
        prev=self.touch(self.plans,'1111s7.xlsx')
        self.touch(self.plans,'1112s7.xlsx')
        self.assertEqual(self.scan()['current'],today)
        self.assertEqual(self.scan()['previous'],prev)
    def test_weekend_and_year_rollover(self):
        prev=self.touch(self.plans,'1106s7.xlsx')
        self.assertEqual(self.scan(date(2026,11,9))['previous'],prev)
        prev=self.touch(self.plans,'1231s7.xlsx')
        self.assertEqual(self.scan(date(2027,1,1))['previous'],prev)
        self.assertEqual(file_date(prev,date(2027,1,1)),date(2026,12,31))
    def test_missing_today_never_falls_back(self):
        self.touch(self.downloads,'PLAN_LIST(20261111)S7.xls')
        self.touch(self.downloads,'PLAN_LIST(20261112)S2.xls')
        self.assertEqual(self.scan()['current'],'')
    def test_remembered_folder_and_ratio_output(self):
        custom=self.home/'custom';custom.mkdir()
        self.touch(custom,'PLAN_LIST(20261111)S7.xls')
        current=self.touch(custom,'PLAN_LIST(20261112)S7(1).xls')
        prev=self.touch(custom,'1111s7.xlsx')
        ratio=self.touch(custom,'발주비율(1).xls')
        settings={'current':str(custom/'PLAN_LIST(20261111)S7.xls'),'previous':str(custom/'1110s7.xlsx'),'ratio':ratio,'output':str(custom)}
        found=self.scan(settings=settings)
        self.assertEqual(found,dict(current=current,previous=prev,ratio=ratio,output=str(custom)))
    def test_ignore_locks_and_invalid_dates(self):
        self.touch(self.plans,'~$1111s7.xlsx')
        self.touch(self.plans,'0230s7.xlsx')
        self.assertEqual(self.scan()['previous'],'')
    def test_manual_plan_folder_preferred_over_generated_copy(self):
        prev=self.touch(self.plans,'1111s7.xlsx')
        out=self.root/'결과';out.mkdir();self.touch(out,'1111s7_165000.xlsx')
        self.assertEqual(self.scan()['previous'],prev)

if __name__=='__main__':unittest.main()
