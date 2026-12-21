import unittest
from datetime import date
from core import arrival_date,deadline,build

def raw_rows(qtys, dates):
    h=[None]*22;h[0]='LVL';h[5]='P/NO'
    dates_header=[None]*22;dates_header[10:20]=list(range(1007,1017))
    out=[h,dates_header]
    for i,(q,d) in enumerate(zip(qtys,dates)):
        r=[None]*22;r[0]=1;r[1]='D1';r[2]=f'WO{i}';r[5]='PN';r[6]=q;r[20]=d
        out.append(r)
    return out

def prev_rows(entries):
    h=[None]*25;h[4]='P/NO';out=[h]
    for q,m,k in entries:
        r=[None]*25;r[4]='PN';r[8:11]=[q,m,k];out.append(r)
    return out

class Tests(unittest.TestCase):
    def test_three_assemblies_reuse_leading_hole(self):
        raw=raw_rows([36,180,216],['20261026','20261026','20261027'])
        raw[1][10]=1023
        r=build(raw,prev_rows([(150,'조10-16',None),(200,'조10-20',None),(30,'조10-21',None)]),{'PN':1},{'PN':53},{},date(2026,10,23),date(2026,10,22),set())
        self.assertEqual(r['inserted'],0)
        self.assertEqual(len(r['rows']),3)
        self.assertEqual([x['v'][8:10] for x in r['rows']],[[150,'조10-16'],[200,'조10-20'],[30,'조10-21']])
        self.assertEqual([x['v'][5] for x in r['rows']],[36,180,216])
    def test_shipping_chain_reclaims_hole_in_order(self):
        r=self.make([(100,'필81',7),(100,'필82',8),(100,'필83',9)],qty=(10,100,200),stock=30)
        self.assertEqual(r['inserted'],0)
        self.assertEqual([x['v'][9] for x in r['rows']],['필81','필82','필83'])
    def test_reclaim_does_not_move_shipment_before_deadline(self):
        raw=raw_rows([10,100,200],['20261008','20261015','20261015'])
        raw[2][10]=77
        r=build(raw,prev_rows([(100,'필81',9),(100,'필82',10),(100,'필83',11)]),{'PN':1},{'PN':30},{},date(2026,10,7),date(2026,10,6),set())
        self.assertEqual(r['rows'][0]['v'][8:11],[None,None,77])
        self.assertEqual([x['v'][9] for x in r['rows'] if x['entry']],['필81','필82','필83'])
        self.assertEqual(r['inserted'],1)
    def absent(self,entries):
        raw=raw_rows([10],['20261015'])
        raw[2][5]='OTHER'
        return build(raw,prev_rows(entries),{'OTHER':1,'PN':1},{'OTHER':100,'PN':0},{},date(2026,10,7),date(2026,10,6),set())
    def test_absent_assembly_does_not_create_orphan_row(self):
        r=self.absent([(74,'조8-18',None)])
        self.assertEqual([x['v'][4] for x in r['rows']],['OTHER'])
        self.assertEqual(r['placements'],[])
        self.assertEqual(len(r['excluded']),1)
        self.assertIn('조립',r['excluded'][0]['excluded_reason'])
    def test_absent_assembly_does_not_remove_shipping_or_memo(self):
        r=self.absent([(74,'조8-18',None),(500,'필85',14),(None,'확인메모',None)])
        self.assertEqual([e['memo'] for e in r['placements']],['필85','확인메모'])
        self.assertEqual([e['memo'] for e in r['excluded']],['조8-18'])
    def test_existing_assembly_and_production_preserved(self):
        r=self.make([(74,'조8-18',None)],qty=(25,30))
        self.assertEqual([e['memo'] for e in r['placements']],['조8-18'])
        self.assertEqual(r['excluded'],[])
        self.assertEqual([x['v'][5] for x in r['rows']],[25,30])
    def test_surplus_arrival_after_last_production_uses_existing_space(self):
        raw=raw_rows([72,27,32,72,72,72,33,20,36,36,144,36],['20261026']*12)
        raw[1][10]=1014
        r=build(raw,prev_rows([(500,'필83',21),(500,'필85',28)]),{'PN':1},{'PN':2084},{},date(2026,10,14),date(2026,10,13),set())
        self.assertEqual(r['inserted'],0)
        self.assertEqual(r['rows'][-1]['v'][8:11],[500,'필85',28])
        self.assertFalse(any(e.get('review') for e in r['placements']))
    def test_surplus_reserves_space_for_three_shipments_and_memo(self):
        raw=raw_rows([50]*15,['20261028']*14+['20261103'])
        raw[1][10]=1014
        r=build(raw,prev_rows([(940,'필83',26),(800,'필85',28),(200,'필86',28),(None,'베트남이관11월단종',None)]),{'PN':1},{'PN':3549},{},date(2026,10,14),date(2026,10,13),set())
        self.assertEqual(r['inserted'],0)
        self.assertEqual([x['v'][9] for x in r['rows'] if x['entry']],['필83','필85','필86','베트남이관11월단종'])
        self.assertFalse(any(e.get('review') for e in r['placements']))
    def test_immediate_shortage_requires_assembly_before_later_ship(self):
        raw=raw_rows([80,45,40,45,40,40,53],['20261013','20261014','20261015','20261022','20261024','20261028','20261030'])
        raw[1][10]=1009
        r=build(raw,prev_rows([(60,'서111',12),(180,'서114@@',16),(30,'조9-29',None)]),{'PN':1},{'PN':94},{},date(2026,10,9),date(2026,10,8),set())
        self.assertEqual([x['v'][9] for x in r['rows'] if x['entry']],['서111','조9-29','서114@@'])
        self.assertEqual(r['rows'][2]['v'][9],'조9-29')
        self.assertEqual(r['rows'][2]['expected_h'],59)
    def test_shipping_order_with_tail_space(self):
        raw=raw_rows([30]*9,['20261026']*6+['20261106']*3)
        raw[1][10]=1009
        r=build(raw,prev_rows([(1000,'필82',13),(800,'필83',21),(200,'필84',21)]),{'PN':1},{'PN':1403},{},date(2026,10,9),date(2026,10,8),set())
        self.assertEqual([x['v'][9] for x in r['rows'] if x['entry']],['필82','필83','필84'])
        self.assertEqual(r['inserted'],0)
    def test_memo_after_negative_uses_existing_row(self):
        r=self.make([(-15000,'13',None),(-15000,'20',None),(None,'32000폐기해야함',None)],qty=(180,56,8,6),stock=35000)
        self.assertEqual(r['inserted'],0)
        self.assertEqual(r['rows'][2]['v'][9],'32000폐기해야함')
    def test_memo_reuses_space_above_last_plan(self):
        r=self.make([(400,'조9-23',None),(None,'서@@',None)],qty=(32,16,16,152),stock=236)
        self.assertEqual(r['inserted'],0)
        self.assertEqual(len(r['placements']),2)
    def test_separator_does_not_force_added_supply_row(self):
        r=self.make([(100,'필82',7),(200,'필83',7),(300,'필84',7)],qty=(10,10,10),stock=1000)
        self.assertEqual(r['inserted'],0)
        self.assertEqual(len(r['placements']),3)
    def make(self,entries,qty=(100,100,100),stock=0):
        return build(raw_rows(qty,['20261015 0800']*len(qty)),prev_rows(entries),{'PN':1},{'PN':stock},{},date(2026,10,7),date(2026,10,6),{date(2026,10,9)})
    def test_month_rollover(self):
        self.assertEqual(arrival_date(1,date(2026,9,29)),date(2026,10,1))
        self.assertEqual(arrival_date(26,date(2026,10,6)),date(2026,9,26))
        self.assertEqual(arrival_date(1,date(2026,12,29)),date(2027,1,1))
    def test_holiday(self):
        self.assertEqual(deadline(date(2026,10,12),2,{date(2026,10,9)}),date(2026,10,7))
    def test_zero_preserved_expired_removed(self):
        r=self.make([(0,'서112@@',14),(500,'필80',6)])
        self.assertEqual(len(r['placements']),1);self.assertEqual(r['placements'][0]['q'],0)
        self.assertEqual(len(r['excluded']),1)
    def test_late_arrival_not_used_for_earlier_shortage(self):
        r=self.make([(200,'필84',21)])
        self.assertEqual(r['rows'][0]['expected_h'],0)
        self.assertTrue(r['rows'][-1]['extra']);self.assertEqual(r['placements'][0]['q'],200)
    def test_space_insert_not_discard(self):
        r=self.make([(10,'조10-1',None),(20,'조10-2',None),(None,'확인메모',None)],qty=(5,))
        self.assertEqual(len(r['placements']),3);self.assertGreaterEqual(r['inserted'],2)
        self.assertEqual(sum(x['v'][5] or 0 for x in r['rows']),5)
    def test_domestic_priority(self):
        r=self.make([(500,'필84',21),(100,'조10-2',None)])
        self.assertEqual(r['placements'][0]['memo'],'조10-2')
        self.assertEqual(r['rows'][0]['expected_h'],100)
    def test_negative_inventory_adjustment(self):
        r=self.make([(-40,'SVC',None)],stock=100)
        self.assertEqual(r['rows'][0]['expected_h'],60)
    def test_negative_adjustment_preserves_k2_erp_quantity(self):
        raw=raw_rows([180],['20261007 0800'])
        raw[2][10]=180
        r=build(raw,prev_rows([(-15000,'9M5W',None)]),{'PN':1},{'PN':35037},{},date(2026,10,7),date(2026,10,6),set())
        self.assertEqual(r['rows'][0]['row'],2)
        self.assertEqual(r['rows'][0]['v'][10],180)
        self.assertEqual(r['rows'][0]['v'][8],-15000)
    def test_shipping_arrival_still_replaces_daily_cell(self):
        raw=raw_rows([180],['20261015 0800'])
        raw[2][10]=180
        r=build(raw,prev_rows([(500,'서110',7)]),{'PN':1},{'PN':0},{},date(2026,10,7),date(2026,10,6),set())
        self.assertEqual(r['rows'][0]['v'][10],7)

if __name__=='__main__':unittest.main()
