from datetime import date
from pathlib import Path
from types import SimpleNamespace
from unittest import TestCase
from unittest.mock import Mock, patch
from daily_download import CaptureBoundsError, STEPS, WindowsScreen, closing_matches, direct_save_points, download_erp, erp_matches, find_closing_save_points, ocr_lines, open_closing_room, open_planning_section, planning_items_visible, room_row_point, close_closing_room, visible_capture_bounds


class DailyDownloadTests(TestCase):
    def test_erp_date_line_and_inventory_are_distinct(self):
        today = date(2026, 11, 12)
        self.assertTrue(erp_matches('PLAN_LIST(20261112)S7.xls', today, 'S7', False))
        self.assertTrue(erp_matches('PLAN_LIST(20261112)S2 (1).xls', today, 'S2', False))
        self.assertTrue(erp_matches('PLAN_LIST(20261112)S2,S7.xls', today, 'S2', True))
        self.assertFalse(erp_matches('PLAN_LIST(20261111)S7.xls', today, 'S7', False))
        self.assertFalse(erp_matches('PLAN_LIST(20261112)S2,S7.xls', today, 'S7', False))

    def test_previous_calendar_day_and_type(self):
        today = date(2026, 11, 12)
        self.assertTrue(closing_matches('26년직거래 마감 - 1111.xls', '직거래', today))
        self.assertTrue(closing_matches('세테 마감(1111).xls', '세테', today))
        self.assertFalse(closing_matches('세테 마감(1111).xls', '직거래', today))
        self.assertFalse(closing_matches('세테 마감(1112).xls', '세테', today))
        self.assertTrue(closing_matches('이세놀행 마감시트(옥) 1231.xls', '이세놀행', date(2027, 1, 1)))


    def test_expands_planning_section_when_collapsed(self):
        screen = Mock()
        screen.planning_menu_visible.side_effect = [False, True]
        points = {'planning_section': [42, 52, 1920, 1080]}
        open_planning_section(screen, 10, points)
        screen.click.assert_called_once_with(10, points, 'planning_section')

    def test_does_not_collapse_open_planning_section(self):
        screen = Mock()
        screen.planning_menu_visible.return_value = True
        open_planning_section(screen, 10, {})
        screen.click.assert_not_called()

    def test_ocr_result_preserves_korean_text_and_click_position(self):
        box = SimpleNamespace(x=12, y=25, width=41, height=15)
        word = SimpleNamespace(text='다른', bounding_rect=box)
        result = SimpleNamespace(lines=[SimpleNamespace(text='다른 이름으로 저장', words=[word])])
        row, = ocr_lines(result)
        self.assertEqual(row['text'], '다른 이름으로 저장')
        self.assertEqual(row['y'], 25)
        self.assertEqual(row['words'][0]['x'], 12)
        self.assertEqual(row['words'][0]['width'], 41)


    def test_planning_menu_allows_ocr_typos_and_neighboring_rows(self):
        self.assertTrue(planning_items_visible([{'text': '라인별생산계획정도', 'y': 270}], 285, 3))
        rows = [{'text': 'UL품목관리', 'y': 210}, {'text': '라인별생산계획(NEW)', 'y': 420}]
        self.assertTrue(planning_items_visible(rows, 285, 3))
        self.assertFalse(planning_items_visible([{'text': '계획정보', 'y': 285}], 285, 3))


    def test_line_dropdown_uses_keyboard_from_list_end(self):
        for line, up_count in [('S7', 1), ('S2', 6)]:
            with self.subTest(line=line):
                screen = Mock()
                points = {'plan_line': [702, 118, 1920, 1080]}
                WindowsScreen.select_plan_line(screen, 10, points, line)
                screen.click.assert_called_once_with(10, points, 'plan_line')
                self.assertEqual([call.args for call in screen.mouse.press.call_args_list],
                                 [('end',), ('up',), ('enter',)])
                self.assertEqual(screen.mouse.press.call_args_list[1].kwargs['presses'], up_count)


    def test_erp_reopens_production_before_inventory_menu(self):
        screen = Mock()
        screen.windows.return_value = [10]
        screen.planning_menu_visible.return_value = True
        config = {'erp_title': 'ERP', 'downloads': 'downloads',
                  'points': dict.fromkeys(STEPS)}
        files = [Path('PLAN_LIST(20261112)S7.xls'), Path('PLAN_LIST(20261112)S2,S7.xls')]
        with patch('daily_download.snapshot'), patch('daily_download.shutil.copy2'), \
             patch('daily_download.wait_file', side_effect=files):
            download_erp(screen, config, date(2026, 11, 12), 'S7', Path('target'), Mock())
        self.assertEqual([call.args[2] for call in screen.click.call_args_list],
                         ['production', 'plan_menu', 'plan_save',
                          'production', 'stock_menu', 'stock_save'])
        self.assertEqual(screen.planning_menu_visible.call_count, 2)


    def test_window_border_outside_primary_monitor_is_cropped(self):
        self.assertEqual(visible_capture_bounds((-8, -7, 1928, 1087), (1920, 1080), 'ERP'),
                         (0, 0, 1920, 1080))
        self.assertEqual(visible_capture_bounds((-8, 60, 510, 720), (1920, 1080), '대화방'),
                         (0, 60, 510, 720))
        with self.assertRaisesRegex(ValueError, '네이트온'):
            visible_capture_bounds((1921, 60, 2400, 720), (1920, 1080), '네이트온 대화방')


    def test_direct_save_targets_first_link_for_matching_attachment(self):
        lines = [{'text': '이세놀행 마감시트(옥) -...xls', 'y': 25, 'words': []},
                 {'text': '저장 다른 이름으로 저장 전달', 'y': 100,
                  'words': [{'text': '저장', 'x': 110, 'y': 100, 'width': 40, 'height': 20},
                            {'text': '다른', 'x': 180, 'y': 100, 'width': 40, 'height': 20}]}]
        self.assertEqual(direct_save_points(lines, '이세놀행', 2), [(65, 55)])
        self.assertEqual(direct_save_points(lines, '직거래', 2), [])


    def test_direct_save_joins_separately_recognized_actions_to_file_card(self):
        rows = [
            {'text': '이 세 놀 행 마감시트(옥) -...xls', 'y': 40,
             'words': [{'text': '이', 'x': 208, 'y': 40, 'width': 20, 'height': 20}]},
            {'text': '저장', 'y': 146,
             'words': [{'text': '저장', 'x': 110, 'y': 146, 'width': 40, 'height': 20}]},
            {'text': '다른 이름으로 저장', 'y': 148,
             'words': [{'text': '저장', 'x': 340, 'y': 148, 'width': 40, 'height': 20}]},
        ]
        self.assertEqual(direct_save_points(rows, '이세놀행', 2), [(65, 78)])
        self.assertEqual(direct_save_points(rows[::2], '이세놀행', 2), [])


    def test_nate_capture_keeps_coordinates_on_secondary_monitors(self):
        right_window = (2030, 80, 2530, 700)
        left_window = (-1300, -65, -800, 555)
        self.assertEqual(visible_capture_bounds(right_window, (3840, 1080), '네이트온'),
                         right_window)
        self.assertEqual(visible_capture_bounds(left_window, (3840, 1200), '네이트온',
                                               origin=(-1920, -120)), left_window)


    def test_nate_room_opens_from_list_and_only_that_handle_closes(self):
        rows = [{'text': '마감시트전달 10 ☆ 오전 8:28', 'words': [
            {'text': '마감시트전달', 'x': 200, 'y': 100, 'width': 110, 'height': 24}]}]
        self.assertEqual(room_row_point(rows, 2), (128, 56))
        screen = Mock()
        screen.windows.side_effect = [[], [20], [20], []]
        screen.nate_list_windows.return_value = [10]
        screen.win.GetWindowRect.return_value = (-800, 20, -300, 740)
        screen.ocr.return_value = (-800, 20, rows)
        handle = open_closing_room(screen)
        self.assertEqual(handle, 20)
        screen.mouse.doubleClick.assert_called_once_with(-672, 76, interval=0.12)
        self.assertTrue(close_closing_room(screen, handle))
        screen.win.PostMessage.assert_called_once_with(20, 0x0010, 0, 0)


    def test_sete_save_link_is_read_from_small_crop_when_full_scan_misses_it(self):
        screen = Mock()
        rows = [{'text': '세테 마감(1111).xls', 'y': 200,
                 'words': [{'text': '세테', 'x': 200, 'y': 200}]}]
        screen.ocr.return_value = (10, 128, [{'words': [
            {'text': '저장', 'x': 120, 'y': 48, 'width': 60, 'height': 30}]}])
        self.assertEqual(find_closing_save_points(screen, 10, (10, 0, rows), '세테', 2,
                                                  (10, 0, 510, 600)), [(60, 149)])
        screen.ocr.assert_called_once_with(10, (10, 128, 110, 178), scale=3,
                                           window_label='네이트온 첨부파일 저장 링크', all_monitors=True)

    def test_room_search_skips_nate_window_outside_capture_area(self):
        screen = Mock()
        screen.windows.side_effect = [[], [30]]
        screen.nate_list_windows.return_value = [10, 20]
        screen.win.GetWindowRect.return_value = (0, 0, 500, 700)
        screen.ocr.side_effect = [CaptureBoundsError('offscreen'), (0, 0, [
            {'text': '마감시트전달', 'words': [
                {'text': '마감시트전달', 'x': 140, 'y': 120, 'width': 100, 'height': 20}]}])]
        self.assertEqual(open_closing_room(screen), 30)
        screen.mouse.doubleClick.assert_called_once_with(95, 65, interval=0.12)

    def test_room_name_is_found_among_other_text_on_the_same_row(self):
        words = [{'text': text, 'x': x, 'y': 120, 'width': 40, 'height': 20}
                 for x, text in [(0, 'Q'), (140, '마감시트'), (185, '전달10'),
                                 (240, '★'), (300, '오전'), (370, '08:23'), (450, '친구')]]
        self.assertEqual(room_row_point([{'words': words}], 2), (80, 65))
