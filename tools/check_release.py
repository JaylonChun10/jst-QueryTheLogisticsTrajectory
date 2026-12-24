"""Report locations only."""
from pathlib import Path
import re
import subprocess
import sys

rules = re.compile(
    r"""(?i)(?:\b(?:owner_co_id|co_id|u_co_id)["']?\s*[:=]\s*["']?[0-9]+"""
    r"""|\b(?:u_sso_token|u_lid|u_cid|p_50|j_d_3|u_json|acw_tc)\s*=\s*\S"""
    r"""|(?:gh[pousr]_|github_pat_)[\w]{20,}|-----BEGIN [A-Z ]*PRIVATE KEY-----"""
    r"""|(?:password|api_key|access_token|secret|cookie)["']?\s*[:=]\s*["'][^"'\s]{8,}["']"""
    r"""|[\w.+-]+@(?!users\.noreply\.github\.com\b)[\w.-]+\.[a-z]{2,})"""
)
failed = False
files = subprocess.check_output(["git", "ls-files", "-z"]).decode().split("\0")
for name in filter(None, files):
    p = Path(name)
    if p.name.lower() in {"cookies.json", ".env", "express_result.csv"} or p.suffix.lower() in {
            ".dpapi", ".exe", ".key", ".pem", ".pfx", ".bundle", ".zip"}:
        print("Forbidden release file", name)
        failed = True
    elif p.suffix.lower() not in {".png", ".ico"}:
        for i, line in enumerate(p.read_text(encoding="utf-8").splitlines(), 1):
            if rules.search(line):
                print("Review sensitive content", name, i)
                failed = True
emails = subprocess.check_output(["git", "log", "--format=%ae%n%ce"]).decode().splitlines()
if any(not e.endswith("@users.noreply.github.com") for e in emails):
    print("Use GitHub noreply addresses for author and committer")
    failed = True
sys.exit(int(failed))
