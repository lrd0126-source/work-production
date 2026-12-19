import unittest
from core import calculate,sort_mapping,cumulative_shortage,error,completion_actions
def plan(pn='EAD12345678-7',inv=10,note=None):
    r=[None]*25;r[3]=pn;r[8]=inv;r[9]=note;return r
def receipt(qty,label,w=0,x=100):
    r=[None]*25;r[4]='EAD12345678';r[8]=qty;r[9]=label;r[22]=w;r[23]=x;return r
class Rules(unittest.TestCase):
    def test_prior_all_labels_and_exclude_target(self):
        rows=[[None]*25 for _ in range(5)]+[plan()]
        s2=[[None]*25,receipt(20,'필10-2',5),receipt(30,'서10-3',7),receipt(50,'조10-7')]
        self.assertEqual(calculate(rows,s2)[0][5],162)
    def test_ambiguous_keep(self):
        rows=[[None]*25 for _ in range(5)]+[plan()]
        self.assertNotIn(5,calculate(rows,[[None]*25,receipt(5,'조9-7'),receipt(5,'조10-7')])[0])
    def test_override(self):
        for note in ('svc','RX 20','마이컵'):
            rows=[[None]*25 for _ in range(5)]+[plan(note=note)]
            self.assertEqual(calculate(rows,[])[0][5],9999)
    def test_error_inventory_preserved(self):
        rows=[[None]*25 for _ in range(5)]+[plan(inv='#N/A',note='SVC')]
        self.assertNotIn(5,calculate(rows,[])[0])
    def test_error_position_and_blank_blocks(self):
        rows=[[None]*25 for _ in range(5)]+[plan(),plan(),plan(),[None]*25,plan(),plan()]
        rows[6][10]='#N/A'
        m=sort_mapping(rows,{5:20,7:10,9:30,10:5})
        self.assertEqual(m,{5:7,7:5,6:6,9:10,10:9})
    def test_equal_date_stable(self):
        rows=[[None]*25 for _ in range(5)]+[plan(),plan()]
        self.assertEqual(sort_mapping(rows,{5:2,6:2}),{5:5,6:6})
    def test_shortage_is_cumulative(self):
        r=plan(inv=100);r[10]=60;r[11]=40;r[12]=1
        self.assertEqual(cumulative_shortage(r),12)
    def test_error_codes(self):
        self.assertTrue(error(-2146826246));self.assertFalse(error(-10))
    def test_latest_month_delete(self):
        r=plan('EAD66049716-18');r[5]=19
        a=[None]*11;a[1]='EAD66049716-VER001';a[3]=20260818;a[6]=300
        b=a.copy();b[3]=20260918;b[6]=19
        result=completion_actions([[None]*25]*5+[r],[[None]*11,a,b])
        self.assertEqual(result[0],[5]);self.assertEqual(result[3][0][3],'2026-09-18')
    def test_positive_remainder(self):
        r=plan();r[5]=100;a=[None]*11;a[1]='EAD12345678-VER003';a[3]=20260907;a[6]=40
        self.assertEqual(completion_actions([[None]*25]*5+[r],[[None]*11,a])[1],{5:60})
    def test_latest_blank_does_not_use_old_completed(self):
        r=plan();r[5]=100;a=[None]*11;a[1]='EAD12345678';a[3]=20260807;a[6]=100
        b=a.copy();b[3]=20260907;b[6]=''
        result=completion_actions([[None]*25]*5+[r],[[None]*11,a,b])
        self.assertEqual(result[0],[]);self.assertEqual(result[1],{})
    def test_negative_and_duplicate_preserved(self):
        r=plan();r[5]=10;a=[None]*11;a[1]='EAD12345678';a[3]=20260907;a[6]=20
        for entries in ([a],[a,a]):
            result=completion_actions([[None]*25]*5+[r],[[None]*11]+entries)
            self.assertEqual(result[0],[]);self.assertEqual(result[1],{});self.assertEqual(len(result[2]),1)
    def test_completion_error_row_preserved(self):
        r=plan();r[5]=10;r[10]='#N/A';a=[None]*11;a[1]='EAD12345678';a[3]=20260907;a[6]=10
        self.assertEqual(completion_actions([[None]*25]*5+[r],[[None]*11,a])[0],[])
if __name__=='__main__':unittest.main()
