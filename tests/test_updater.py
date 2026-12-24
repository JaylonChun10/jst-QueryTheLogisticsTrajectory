import hashlib
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import updater as u


class UpdateTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.exe = self.root / "工具.exe"
        self.exe.write_bytes(b"old")
        self.enterContext(patch.multiple(u, DIRECTORY=self.root, EXE=self.exe,
                                        REPOSITORY="team/app", VERSION="1.9.0"))
        get = self.enterContext(patch.object(u.requests, "get"))
        self.response = get.return_value.__enter__.return_value
        self.response.status_code = 200
        self.asset = dict(name=u.ASSET, size=3, digest="sha256:" + hashlib.sha256(b"new").hexdigest(),
                          browser_download_url="https://github.com/team/app/releases/download/v1.10.0/" + u.ASSET)
        self.data = dict(tag_name="v1.10.0", draft=False, prerelease=False, assets=[self.asset])
        self.response.json.return_value = self.data
        self.response.iter_content.return_value = [b"n", b"ew"]

    def test_version_order(self):
        self.assertEqual(u.latest().tag, "v1.10.0")
        for tag in ["v1.9.0", "1.8.9"]:
            self.data["tag_name"] = tag
            self.assertIsNone(u.latest())
        self.data.update(tag_name="v2.0.0-rc1", prerelease=True)
        self.assertIsNone(u.latest())

    def test_bad_metadata(self):
        self.asset["digest"] = None
        with self.assertRaises(ValueError):
            u.latest()
        self.data["assets"] = []
        with self.assertRaises(ValueError):
            u.latest()

    def test_rate_limit_manifest(self):
        with patch.object(u.requests, "get") as get:
            from unittest.mock import MagicMock
            limited = MagicMock()
            limited.__enter__.return_value.status_code = 403
            manifest = MagicMock()
            manifest.__enter__.return_value = self.response
            get.side_effect = [limited, manifest]
            self.assertEqual(u.latest().tag, "v1.10.0")
            self.assertEqual(get.call_args.args[0],
                             "https://github.com/team/app/releases/latest/download/update.json")
            self.assertIn("check", get.call_args.kwargs["params"])

    def test_corrupt_download(self):
        for data in [b"x", b"bad", b"long"]:
            self.response.iter_content.return_value = [data]
            with self.assertRaises(ValueError):
                u.download(u.latest())
            self.assertEqual(list(self.root.iterdir()), [self.exe])

    def test_install(self):
        with patch.object(u, "launch_checked") as launch:
            u.replace_and_launch(u.download(u.latest()))
            launch.assert_called_once()
        self.assertEqual(self.exe.read_bytes(), b"new")
        self.assertEqual(self.exe.with_suffix(".exe.bak").read_bytes(), b"old")

    def test_launch_failure(self):
        with patch.object(u.subprocess, "Popen", side_effect=OSError), self.assertRaises(OSError):
            u.replace_and_launch(u.download(u.latest()))
        self.assertEqual(self.exe.read_bytes(), b"old")

    def test_early_exit_rolls_back(self):
        with patch.object(u.subprocess, "Popen") as launch:
            launch.return_value.poll.return_value = 1
            with self.assertRaisesRegex(OSError, "已恢复旧版"):
                u.replace_and_launch(u.download(u.latest()))
        self.assertEqual(self.exe.read_bytes(), b"old")
