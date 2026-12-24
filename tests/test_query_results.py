import csv
import json
import sys
import tempfile
import threading
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import lookexpress_gui as gui


class QueryTests(unittest.TestCase):
    def setUp(self):
        self.app = gui.App.__new__(gui.App)
        self.app._pause_event = threading.Event()
        self.app._pause_event.set()
        self.app._closing = self.app._paused = False
        self.app._running = True
        self.app._poll_id = None
        self.app._total = 2
        self.app.results = []
        self.app.root = Mock()
        self.app.progress = Mock()
        self.app.pause_btn = Mock()

    def test_pause_during_retry(self):
        app = self.app
        session = Mock()
        session.post.side_effect = [Mock(status_code=503), Mock(status_code=200, text="ok")]
        waiting = threading.Event()

        def gate():
            if session.post.call_count:
                waiting.set()
            app._before_request()

        with patch.object(gui, "company", return_value="1"), patch.object(
            gui.time, "sleep", side_effect=lambda _: app._toggle_pause()
        ), gui.ThreadPoolExecutor(1) as pool:
            task = pool.submit(gui.fetch_raw, session, "A", gate)
            try:
                self.assertTrue(waiting.wait(2))
                self.assertFalse(task.done())
                self.assertEqual(session.post.call_count, 1)
            finally:
                app._pause_event.set()
            self.assertEqual(task.result(timeout=2), "ok")

    def test_paused_batch_resumes_once(self):
        app = self.app
        app._running = False
        app.cookies = True
        app.tree = Mock()
        app.tree.get_children.return_value = ()
        app.id_text = Mock()
        app.id_text.get.return_value = "A B C D E F G H I"
        app._append_row = Mock()
        app._on_done = Mock()
        app._fetch_one = Mock(side_effect=lambda i: (i, {"出仓单号": i, "物流状态": "有"}))
        app._start()
        app._toggle_pause()
        for future in app._active:
            future.result(timeout=2)
        app._poll_queries()
        self.assertEqual(app.results, [])
        self.assertEqual(app._fetch_one.call_count, gui.MAX_WORKERS)
        app._toggle_pause()
        for _ in range(10):
            if not app._running:
                break
            for future in app._active:
                future.result(timeout=2)
            app._poll_queries()
        self.assertCountEqual([r["出仓单号"] for r in app.results], list("ABCDEFGHI"))
        app._on_done.assert_called_once()

    def test_history_csv(self):
        nodes = [{"l_id": "X", "detail": "签收", "created": "12:00"},
                 {"detail": "运输,途中", "created": "11:00"},
                 {"l_id": "Y", "detail": "揽收", "created": "10:00"}]
        row = gui.parse_response("1|" + json.dumps({"ReturnValue": nodes}))
        self.assertEqual(row["最新轨迹"], "签收")
        self.app.results = [{"出仓单号": "A", **row},
                            {"出仓单号": "B", **gui.parse_response('{"ReturnValue":[]}')},
                            {"出仓单号": "C", "物流状态": "失败"}]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "results.csv"
            with patch.object(gui.filedialog, "asksaveasfilename", return_value=path), patch.object(
                gui.messagebox, "showinfo"
            ):
                self.app._export()
            with path.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.DictReader(stream))
        self.assertEqual([r["轨迹详情"] for r in rows], ["签收", "运输,途中", "揽收", "", ""])
        self.assertEqual([r["快递单号"] for r in rows[:3]], ["X", "X", "Y"])
        self.assertEqual([r["物流轨迹"] for r in rows[-2:]], ["无", "失败"])
