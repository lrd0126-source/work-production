import unittest
from row_sort import ranks_for
from core import sort_mapping
class Tests(unittest.TestCase):
    def test_pinned_error_and_stable_tie(self):
        rows=[[None]*25 for _ in range(10)]
        for r in range(5,10): rows[r][3]=f'EAD6592602{r}-20'
        rows[7][8]='#N/A'
        mapping=sort_mapping(rows,{5:4,6:2,8:2,9:1})
        keys=ranks_for(list(range(5,10)),mapping)
        sorted_sources=sorted(range(5,10),key=lambda r:keys[r-5])
        self.assertEqual(sorted_sources,[9,6,7,8,5])
        self.assertEqual(sorted_sources[2],7)
    def test_cross_group_rejected(self):
        with self.assertRaises(ValueError):ranks_for([5,6],{5:8,6:6})
