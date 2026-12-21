from datetime import date
from queue import Queue
from unittest import TestCase
from unittest.mock import Mock, patch

from app import App


class CombinedRunTests(TestCase):
    def test_download_completion_starts_plan_with_downloaded_files(self):
        app = Mock()
        app.events = Queue()
        app.vars = {'current': Mock(), 'inventory': Mock()}
        today = date(2026, 11, 12)
        paths = {'current': 'plan.xls', 'inventory': 'inventory.xls'}
        plan = object()
        app.events.put(('downloaded', (today, paths, True, plan)))
        App.poll(app)
        app.launch_plan.assert_called_once_with(plan, paths, room_closed=True)

    def test_download_failure_does_not_start_plan(self):
        app = Mock()
        app.events = Queue()
        app.vars = {key: Mock() for key in ('current', 'inventory', 'closing_direct', 'closing_other')}
        app.events.put(('download_error', '파일 누락'))
        with patch('app.messagebox.showerror'):
            App.poll(app)
        app.launch_plan.assert_not_called()
