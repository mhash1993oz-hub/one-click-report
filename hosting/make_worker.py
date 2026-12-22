"""Writes hosting/worker.js, the Cloudflare Worker that serves the web folder.

    python hosting/make_worker.py <commit>

The Worker sends files from that one commit only, and checks each against its fingerprint.
"""
import hashlib
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TYPES = {".html": "text/html; charset=utf-8", ".css": "text/css; charset=utf-8", ".js": "text/javascript; charset=utf-8",
         ".txt": "text/plain; charset=utf-8", ".woff2": "font/woff2", ".svg": "image/svg+xml", ".png": "image/png",
         ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}

files = {p.relative_to(ROOT / "web").as_posix(): [TYPES[p.suffix], hashlib.sha256(p.read_bytes()).hexdigest()]
         for p in sorted((ROOT / "web").rglob("*")) if p.is_file()}
template = (ROOT / "hosting" / "worker.template.js").read_text(encoding="utf-8")
(ROOT / "hosting" / "worker.js").write_text(
    template.replace("COMMIT", sys.argv[1]).replace("{ /* FILES */ }", json.dumps(files, indent=2)), encoding="utf-8")
print(f"{len(files)} files listed for commit {sys.argv[1]}")
