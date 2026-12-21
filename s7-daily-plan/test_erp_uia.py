from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import patch

import erp_uia
from erp_uia import ErpWindow, combo_is_line, download_erp_uia, find_line_checkbox, find_line_combo, find_named, pick_named


class Info(SimpleNamespace):
    __eq__ = object.__eq__
    __hash__ = object.__hash__


class Node:
    def __init__(self, ct, name='', aid='', kids=(), visible=True):
        self.element_info = Info(control_type=ct, name=name, automation_id=aid)
        self.kids = list(kids); self.up = None; self.visible = visible
        self.invoked = 0; self.state = 0; self.value = ''
        for kid in self.kids:
            kid.up = self
            kid.visible = kid.visible and visible
        if ct == 'ComboBox':
            self.iface_value = SimpleNamespace(CurrentValue='')
        if ct in ('Hyperlink', 'Button'):
            self.iface_invoke = SimpleNamespace(Invoke=self._invoke)
    def _invoke(self): self.invoked += 1; self.on_invoke() if hasattr(self, 'on_invoke') else None
    def window_text(self): return self.element_info.name
    def is_visible(self): return self.visible
    def parent(self): return self.up
    def children(self): return self.kids
    def descendants(self, title=None, control_type=None):
        out = []
        for kid in self.kids:
            for node in [kid] + kid.descendants():
                if (title is None or node.element_info.name == title) and (control_type is None or node.element_info.control_type == control_type):
                    out.append(node)
        return out
    def get_toggle_state(self): return self.state
    def toggle(self): self.state = 1 - self.state
    def select(self, line): self.iface_value.CurrentValue = line


def link(name, **kw): return Node('Hyperlink', name, kids=[Node('Text', name)], **kw)


class FinderTests(TestCase):
    def test_link_beats_its_inner_text(self):
        root = Node('Document', kids=[link('PRODUCTION'), Node('Text', '생산')])
        found = find_named(root, ['PRODUCTION'])
        self.assertEqual([n.element_info.control_type for n in found], ['Hyperlink'])

    def test_spaces_in_menu_name_still_match(self):
        root = Node('Document', kids=[Node('TreeItem', '라인별생산계획 (NEW)')])
        self.assertEqual(len(find_named(root, ['라인별생산계획(NEW)'])), 1)

    def test_hidden_menu_is_still_found(self):
        # 창이 작아 메뉴가 스크롤 아래(화면 밖)에 있어도 찾아야 합니다. (2026-11-17 진단: 라인별생산계획(NEW) (숨김))
        root = Node('Document', kids=[link('라인별생산계획(NEW)', visible=False)])
        self.assertEqual(len(find_named(root, ['라인별생산계획(NEW)'])), 1)

    def test_visible_copy_wins_over_hidden_copy(self):
        shown, hidden = link('계획정보'), link('계획정보', visible=False)
        root = Node('Document', kids=[hidden, shown])
        self.assertEqual(find_named(root, ['계획정보']), [shown])

    def test_hidden_s7_checkbox_found_by_row(self):
        row = lambda token, vis=True: Node('DataItem', kids=[Node('CheckBox'), Node('Text', token)], visible=vis)
        root = Node('Document', kids=[Node('Table', kids=[row('S2'), row('S6'), row('S7', vis=False)])])
        s7 = find_line_checkbox(root, 'S7')
        self.assertEqual(len(s7), 1)
        self.assertEqual(s7[0].up.kids[1].element_info.name, 'S7')

    def test_checkbox_found_by_row_text(self):
        row = lambda token: Node('DataItem', kids=[Node('CheckBox'), Node('Text', token), Node('Text', '1,234')])
        root = Node('Document', kids=[Node('Table', kids=[row('S1'), row('S2'), row('S7'), row('S27')])])
        s7 = find_line_checkbox(root, 'S7')
        self.assertEqual(len(s7), 1)
        self.assertEqual(s7[0].up.kids[1].element_info.name, 'S7')

    def test_line_combo_found_by_options(self):
        combo = Node('ComboBox', '라인', kids=[Node('List', kids=[Node('ListItem', x) for x in ('S2', 'S7', 'STR')])])
        other = Node('ComboBox', '공장', kids=[Node('ListItem', '창원')])
        self.assertEqual(find_line_combo(Node('Document', kids=[other, combo])), [combo])
        self.assertTrue(combo_is_line([], 'S7'))

    def test_two_save_buttons_ask_for_registration(self):
        root = Node('Document', kids=[Node('Button', '저장'), Node('Button', '저장')])
        window = Node('Window', kids=[root])
        with patch.object(erp_uia, 'page_root', return_value=root):
            with self.assertRaises(ValueError) as error:
                ErpWindow(window, {}).find('plan_save', timeout=0)
        self.assertIn('2개', str(error.exception))

    def test_learned_automation_id_wins(self):
        root = Node('Document', kids=[Node('Button', '저장', aid='btnSave'), Node('Button', '저장', aid='btnDel')])
        learned = {'plan_save': {'control_type': 'Button', 'name': '저장', 'automation_id': 'btnSave'}}
        with patch.object(erp_uia, 'page_root', return_value=root):
            self.assertEqual(ErpWindow(Node('Window'), learned).find('plan_save', 0).element_info.automation_id, 'btnSave')


class FlowTests(TestCase):
    def test_full_download_flow_on_fake_erp(self):
        combo = Node('ComboBox', 'LINE', kids=[Node('ListItem', x) for x in ('S2', 'S7')])
        boxes = Node('Table', kids=[Node('DataItem', kids=[Node('CheckBox'), Node('Text', t)]) for t in ('S2', 'S7')])
        boxes.kids[0].kids[0].state = 1  # S2 already checked
        plan_save, stock_save = Node('Button', '저장'), Node('Button', '저장')
        root = Node('Document', kids=[link('PRODUCTION'), link('라인별생산계획정보'), link('라인별생산계획(NEW)')])
        page = {'now': []}
        root.kids[1].on_invoke = lambda: page.update(now=[combo, plan_save])
        root.kids[2].on_invoke = lambda: page.update(now=[boxes, stock_save])
        def current_root(_):
            doc = Node('Document', kids=root.kids + page['now'])
            for kid in doc.kids: pass
            return doc
        events = []
        plan_save.on_invoke = lambda: events.append('plan')
        stock_save.on_invoke = lambda: events.append('stock')
        window = Node('Window')
        with TemporaryDirectory() as temp, \
                patch.object(erp_uia, 'edge_windows', return_value=[window]), \
                patch.object(erp_uia, 'page_root', side_effect=current_root), \
                patch.object(erp_uia, 'load_elements', return_value={}), \
                patch.object(erp_uia.time, 'sleep'):
            window.is_minimized = lambda: False
            folder = Path(temp)
            def wait_file(folder_, before, accepts, label):
                name = 'PLAN_LIST(20261117)S2,S7.xls' if events[-1] == 'stock' else 'PLAN_LIST(20261117)S7.xls'
                self.assertTrue(accepts(name))
                (folder / name).write_text('x'); return folder / name
            target = folder / 'out'; target.mkdir()
            from daily_download import erp_matches
            paths = download_erp_uia({}, date(2026, 11, 17), 'S7', target, lambda m: None,
                                     filename_matches=erp_matches, snapshot=lambda f: {}, wait_file=wait_file, folder=folder)
        self.assertEqual(events, ['plan', 'stock'])
        self.assertEqual(combo.iface_value.CurrentValue, 'S7')
        self.assertEqual([row.kids[0].state for row in boxes.kids], [1, 1])
        self.assertEqual(sorted(paths), ['current', 'inventory'])


class WindowTests(TestCase):
    def test_found_erp_window_is_maximized_not_shrunk(self):
        root = Node('Document', kids=[link('PRODUCTION')])
        window = Node('Window', kids=[root])
        calls = []
        window.is_minimized = lambda: True
        window.is_maximized = lambda: False
        window.restore = lambda: calls.append('restore')
        window.maximize = lambda: calls.append('maximize')
        with patch.object(erp_uia, 'edge_windows', return_value=[window]), \
                patch.object(erp_uia, 'page_root', return_value=root), \
                patch.object(erp_uia.time, 'sleep'):
            erp_uia.find_erp_window({}, {}, lambda m: None, timeout=0)
        self.assertNotIn('restore', calls)
        self.assertIn('maximize', calls)

    def test_collapsed_left_menu_is_expanded(self):
        menu_link = link('라인별생산계획(NEW)')
        left = Node('Document', 'leftmenu', kids=[Node('Group', '', aid='arrowbutton', kids=[Node('Image', '')])])
        root = Node('Document', kids=[link('PRODUCTION'), left])
        arrow = left.kids[0]
        arrow.iface_invoke = SimpleNamespace(Invoke=lambda: (left.kids.append(menu_link), setattr(menu_link, 'up', left)))
        with patch.object(erp_uia, 'page_root', return_value=root), patch.object(erp_uia.time, 'sleep'):
            erp_uia.open_menu(ErpWindow(Node('Window'), {}), 'stock_menu')
        self.assertEqual(menu_link.invoked, 1)


class StopTests(TestCase):
    def tearDown(self):
        import stop_flag; stop_flag.reset()

    def test_nap_raises_after_stop(self):
        import stop_flag
        stop_flag.reset(); stop_flag.nap(0)
        stop_flag.request()
        with self.assertRaises(stop_flag.Stopped):
            stop_flag.nap(0)

    def test_stop_keeps_received_files_and_skips_diagnostics(self):
        import stop_flag
        combo = Node('ComboBox', 'LINE', kids=[Node('ListItem', x) for x in ('S2', 'S7')])
        plan_save = Node('Button', '저장')
        root = Node('Document', kids=[link('PRODUCTION'), link('라인별생산계획정보'), link('라인별생산계획(NEW)'), combo, plan_save])
        window = Node('Window'); window.is_minimized = lambda: False; window.is_maximized = lambda: True
        with TemporaryDirectory() as temp, \
                patch.object(erp_uia, 'edge_windows', return_value=[window]), \
                patch.object(erp_uia, 'page_root', return_value=root), \
                patch.object(erp_uia, 'load_elements', return_value={}), \
                patch.object(erp_uia, 'write_diagnostics') as diag, \
                patch.object(erp_uia.time, 'sleep'):
            folder = Path(temp); target = folder / 'out'; target.mkdir()
            def wait_file(folder_, before, accepts, label):
                (folder / 'PLAN_LIST(20261117)S7.xls').write_text('x')
                stop_flag.request()  # 첫 파일을 받은 직후 사용자가 정지
                return folder / 'PLAN_LIST(20261117)S7.xls'
            from daily_download import erp_matches
            with self.assertRaises(stop_flag.Stopped) as caught:
                download_erp_uia({}, date(2026, 11, 17), 'S7', target, lambda m: None,
                                 filename_matches=erp_matches, snapshot=lambda f: {}, wait_file=wait_file, folder=folder)
        self.assertEqual(list(caught.exception.paths), ['current'])
        diag.assert_not_called()


def setUpModule():
    import tempfile
    erp_uia.DIAGNOSTIC_ROOT = Path(tempfile.mkdtemp()) / '진단'


PLACEHOLDER = '누락된 이미지 설명을 확인하려면 컨텍스트 메뉴를 여세요.'


def real_plan_screen():
    """Structure copied from the user's diagnostic dump (2026-11-17 15:49)."""
    hidden = Node('Hyperlink', '', kids=[Node('Image', '')], visible=False)
    save = Node('Hyperlink', '', kids=[Node('Image', '')])
    combo = Node('ComboBox', '', aid='line', kids=[Node('ListItem', x) for x in ('S2', 'S7')])
    group = Node('Group', '계획일 LINE SUM FACTORY   20261117 S7 1공장', kids=[
        Node('Image', ''), Node('Group', '계획일'), Node('Group', 'LINE'), hidden, save,
        Node('Group', '20261117', kids=[Node('Edit', '', aid='ilja'), Node('Image', '')]),
        Node('Group', 'S7', kids=[combo]), Node('CheckBox', '', aid='sum')])
    top = Node('Document', 'lineplan_pub_top', kids=[Node('Table', kids=[
        Node('DataItem', kids=[Node('DataItem', kids=[Node('Image', PLACEHOLDER)])]),
        Node('DataItem', kids=[Node('DataItem', group.element_info.name, kids=[group])])])])
    left = Node('Document', 'leftmenu', kids=[Node('Group', '', aid='arrowbutton', kids=[Node('Image', PLACEHOLDER)])])
    menu = Node('Document', 'menu', kids=[link('PRODUCTION'), Node('Hyperlink', '로고', kids=[Node('Image', '로고')])])
    root = Node('Document', '(주)에스엘전자 ERP', kids=[menu, Node('Document', '', kids=[left, Node('Document', '', kids=[top])])])
    return root, save, group


class RealScreenTests(TestCase):
    def test_finds_unnamed_excel_save_picture(self):
        root, save, _ = real_plan_screen()
        with patch.object(erp_uia, 'page_root', return_value=root):
            self.assertIs(ErpWindow(Node('Window'), {}).find('plan_save', 0), save)

    def test_users_wrong_registrations_are_ignored(self):
        root, save, _ = real_plan_screen()
        learned = {'plan_save': {'control_type': 'Group', 'name': '계획일 LINE SUM FACTORY   20261117 1공장', 'automation_id': ''},
                   'stock_save': {'control_type': 'Image', 'name': PLACEHOLDER, 'automation_id': ''},
                   'stock_s2': {'control_type': 'CheckBox', 'name': '', 'automation_id': 'CHK'}}
        with patch.object(erp_uia, 'page_root', return_value=root):
            self.assertIs(ErpWindow(Node('Window'), learned).find('plan_save', 0), save)
        self.assertFalse(erp_uia.usable_learned(learned['plan_save']))
        self.assertFalse(erp_uia.usable_learned(learned['stock_save']))

    def test_registration_over_row_picks_the_button_under_mouse(self):
        root, save, group = real_plan_screen()
        for node, rect in ((group, (0, 0, 1000, 50)), (save, (870, 178, 930, 196))):
            node.rectangle = (lambda r: lambda: SimpleNamespace(left=r[0], top=r[1], right=r[2], bottom=r[3],
                                                                width=lambda: r[2]-r[0], height=lambda: r[3]-r[1]))(rect)
        for node in group.descendants():
            if not hasattr(node, 'rectangle'):
                node.rectangle = lambda: SimpleNamespace(left=0, top=0, right=0, bottom=0, width=lambda: 0, height=lambda: 0)
        self.assertIs(erp_uia.actionable_at(group, 900, 187), save)
        self.assertIs(erp_uia.actionable_at(save.kids[0], 900, 187), save)
        desc = erp_uia.describe_element(save, root)
        self.assertEqual((desc['doc'], desc['index'], desc['count']), ('lineplan_pub_top', 0, 1))
        with patch.object(erp_uia, 'page_root', return_value=root):
            self.assertIs(ErpWindow(Node('Window'), {'plan_save': desc}).find('plan_save', 0), save)

    def test_two_picture_buttons_prefer_excel_link(self):
        a = Node('Hyperlink', '', kids=[Node('Image', '')]); a.iface_value = SimpleNamespace(CurrentValue='javascript:search()')
        b = Node('Hyperlink', '', kids=[Node('Image', '')]); b.iface_value = SimpleNamespace(CurrentValue='javascript:fnExcel()')
        root = Node('Document', kids=[a, b])
        self.assertEqual(erp_uia.find_image_save(root, None), [b])
