from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch, Mock
import json

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import lookexpress_gui as gui


class SettingsTests(unittest.TestCase):
    def test_switch(self):
        for sample in ("31", "42"):
            values = gui.parse_cookie_string("u_co_id=" + sample + "; sample=a=b")
            self.assertEqual(values["sample"], "a=b")
            session = Mock(cookies=values)
            session.post.return_value.status_code = 200
            gui.fetch_raw(session, "ABC")
            args = session.post.call_args.kwargs
            for field in ("owner_co_id", "co_id"):
                self.assertEqual(args["params"][field], sample)
                self.assertIn(field + "=" + sample, args["headers"]["referer"])

    def test_reject_invalid(self):
        for value in ("", "0", "abc", "1&x", "2; u_co_id=" + "3"):
            with self.assertRaises(ValueError):
                gui.parse_cookie_string("u_co_id=" + value)

    def test_migrate_and_reopen(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "cookies.dpapi"
            legacy = path.with_suffix(".json")
            values = {"u_co_id": str(42), "sample": "placeholder-data"}
            legacy.write_text(json.dumps(values))
            with patch.object(gui, "COOKIE_FILE", path):
                with patch.object(gui, "read_secure", side_effect=ValueError):
                    with self.assertRaises(ValueError):
                        gui.load_cookies()
                self.assertTrue(legacy.exists())
                self.assertFalse(path.exists())
                self.assertEqual(gui.load_cookies(), values)
                self.assertFalse(legacy.exists())
                self.assertNotIn(b"placeholder-data", path.read_bytes())
                self.assertEqual(gui.load_cookies(), values)
