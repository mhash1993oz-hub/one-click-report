"""Copies the input files and the SQL into "web", so the browser demo runs the same steps.

The page is static: put the web folder on any web server. It reads the real Excel files
and runs the same four SQL files as make_report.py.
"""
import json
import shutil
from pathlib import Path

from make_report import ROOT, input_files

WEB = ROOT / "web"


def main():
    data = WEB / "data"
    shutil.rmtree(data, ignore_errors=True)
    data.mkdir(parents=True)
    files = []
    for i, (path, name) in enumerate(input_files(ROOT / "input")):
        shutil.copyfile(path, data / f"{i:02d}.xlsx")
        files.append({"name": name, "path": f"data/{i:02d}.xlsx"})
    steps = [{"name": p.name, "sql": p.read_text(encoding="utf-8")} for p in sorted((ROOT / "sql").glob("*.sql"))]
    (WEB / "steps.js").write_text(
        "// Written by build_web.py from the input and sql folders. Do not edit by hand.\n"
        f"const FILES = {json.dumps(files, indent=1)};\nconst STEPS = {json.dumps(steps, indent=1)};\n", encoding="utf-8")
    print(f"{len(files)} files and {len(steps)} SQL steps copied to web")


if __name__ == "__main__":
    main()
