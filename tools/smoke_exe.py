"""Launch the packaged GUI in an empty directory and require its ready signal."""
from pathlib import Path
import shutil
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import updater


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as folder:
        exe = Path(folder) / "启动测试.exe"
        shutil.copyfile(sys.argv[1], exe)
        updater.launch_checked(exe, smoke=True)
        print("Window startup OK", updater.VERSION)
