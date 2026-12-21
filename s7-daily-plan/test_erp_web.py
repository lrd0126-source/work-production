from unittest import TestCase

from erp_web import LEARN_STEPS, LearnSession, selector_candidates


def click(**desc):
    base = {'frame_path': '/main.aspx', 'css': desc.get('id', 'x'), 'text': ''}
    base.update(desc)
    return {'kind': 'click', 'desc': base}


class SelectorTests(TestCase):
    def test_stable_id_first_and_text_kept(self):
        kinds = [k for k, _ in selector_candidates(
            {'tag': 'a', 'id': 'btnSave', 'text': '저장', 'css': 'a[id="btnSave"]', 'xpath': '/html[1]'})]
        self.assertEqual(kinds[:2], ['id', 'text'])

    def test_generated_id_goes_after_text(self):
        kinds = [k for k, _ in selector_candidates({'tag': 'span', 'id': 'ext-gen1234', 'text': 'PRODUCTION'})]
        self.assertLess(kinds.index('text'), kinds.index('id'))

    def test_checkbox_name_includes_value(self):
        sel = dict(selector_candidates({'tag': 'input', 'type': 'checkbox', 'name': 'chk', 'value': 'S7'}))
        self.assertEqual(sel['name'], 'input[name="chk"][value="S7"]')


class LearnTests(TestCase):
    def run_all(self, select=True):
        s = LearnSession()
        s.handle({'kind': 'start'})
        s.handle(click(id='prod', text='PRODUCTION'))
        s.handle({'kind': 'skip'})                       # 계획정보 already open
        s.handle(click(id='m1', text='라인별생산계획정보'))
        if select:
            s.handle(click(id='line', tag='select'))
        else:
            s.handle(click(id='line', tag='div'))
            s.handle(click(id='opt', text='S7'))          # option pick absorbed
        s.handle(click(id='save1', text='저장'))
        s.handle(click(id='prod', text='PRODUCTION'))    # re-open menu: ignored
        s.handle(click(id='m2', text='라인별생산계획(NEW)'))
        s.handle(click(css='tr1', type='checkbox'))
        s.handle(click(css='tr1', type='checkbox'))      # re-check same box: ignored
        s.handle(click(css='tr2', type='checkbox'))
        s.handle(click(id='save1', text='저장'))          # same save button allowed
        return s

    def test_full_sequence(self):
        for select in (True, False):
            s = self.run_all(select)
            self.assertTrue(s.done())
            self.assertEqual(set(s.steps), {k for k, *_ in LEARN_STEPS} - {'planning_section'})
            self.assertEqual(s.steps['stock_menu']['id'], 'm2')
            self.assertEqual(s.steps['stock_s7']['css'], 'tr2')
            self.assertEqual(s.steps['stock_save']['id'], 'save1')

    def test_clicks_before_start_ignored_and_cancel(self):
        s = LearnSession()
        s.handle(click(id='login'))
        self.assertEqual(s.steps, {})
        with self.assertRaises(ValueError):
            s.handle({'kind': 'cancel'})
