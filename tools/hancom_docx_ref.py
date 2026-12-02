# -*- coding: utf-8 -*-
"""Reference for the HWPX/HWP -> DOCX direction, made by desktop Hangul itself (black-box: open, save, look).

For each input (.hwpx or .hwp):
  1. open it in one hidden Hangul, record its page count and page PNGs   -> <out>/orig/
  2. save Hangul's own DOCX of it                                         -> <out>/hancom/<stem>.docx
  3. (also, for a .hwpx input with --make-hwp) save a .hwp copy           -> <out>/hwp/<stem>.hwp
Then, for every .docx given with --reopen (ours or Hangul's), open it in Hangul and record pages + PNGs
  -> <out>/reopen/<label>/.

    comv python -X utf8 hancom_docx_ref.py <out_dir> [--make-hwp] [--dpi N] [--reopen label=<dir>]... <inputs...>

Never writes next to the inputs and never overwrites an input. Refuses to run while another Hangul is open.
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import threading
import time
from pathlib import Path

import pythoncom
import win32com.client
from PIL import Image

MAX_PAGES = 12


def pids() -> set[int]:
    o = subprocess.run(["tasklist", "/FI", "IMAGENAME eq Hwp.exe", "/FO", "CSV", "/NH"], capture_output=True,
                       text=True, encoding="mbcs", errors="replace").stdout
    return {int(line.split('","')[1]) for line in o.splitlines() if line.startswith('"Hwp.exe"')}


def kill(mine: set[int]) -> None:
    for p in mine:
        subprocess.run(["taskkill", "/PID", str(p), "/F"], capture_output=True)


def start():
    before = pids()
    if before:
        print("ABORT: Hangul is already running", sorted(before), flush=True)
        sys.exit(3)
    hwp = win32com.client.DispatchEx("HWPFrame.HwpObject")
    mine = pids() - before
    if not mine:
        print("ABORT: COM attached to an existing Hwp process", flush=True)
        sys.exit(3)
    try:
        hwp.XHwpWindows.Item(0).Visible = False
    except Exception:  # noqa: BLE001
        pass
    try:  # answer Hangul's message boxes (OK / Yes) instead of waiting on a hidden window
        hwp.SetMessageBoxMode(0x2FFF1)
    except Exception:  # noqa: BLE001
        pass
    return hwp, mine


def main(argv: list[str]) -> int:
    out = Path(argv[0])
    rest = argv[1:]
    make_hwp = False
    dpi = 50
    reopen: list[tuple[str, Path]] = []
    inputs: list[Path] = []
    i = 0
    while i < len(rest):
        a = rest[i]
        if a == "--make-hwp":
            make_hwp = True
        elif a == "--dpi":
            i += 1
            dpi = int(rest[i])
        elif a == "--reopen":
            i += 1
            label, d = rest[i].split("=", 1)
            reopen.append((label, Path(d)))
        else:
            inputs.append(Path(a))
        i += 1
    for sub in ("orig", "hancom", "hwp", "reopen"):
        (out / sub).mkdir(parents=True, exist_ok=True)
    stage = Path(os.environ["TEMP"]) / "hwpx2docx-ref"
    stage.mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    hwp, mine = start()
    log = open(out / "ref.jsonl", "a", encoding="utf-8")

    def pages_png(png_dir: Path, stem: str, rec: dict) -> None:
        png_dir.mkdir(parents=True, exist_ok=True)
        for old in png_dir.glob(stem + "-p*.png"):
            old.unlink()
        hwp.MovePos(2)
        for page in range(min(rec["pages"], MAX_PAGES)):
            bmp = stage / f"p{page}.bmp"
            hwp.CreatePageImage(str(bmp), page, dpi, 24, "bmp")
            Image.open(bmp).save(png_dir / f"{stem}-p{page + 1}.png")
            bmp.unlink()

    def run(job: str, path: Path, body) -> None:
        nonlocal hwp, mine
        rec = {"job": job, "name": path.name}
        fired: list[int] = []
        timer = threading.Timer(120, lambda m=mine: (fired.append(1), kill(m)))
        timer.start()
        t0 = time.time()
        try:
            body(rec)
            hwp.Clear(1)
        except Exception as ex:  # noqa: BLE001
            rec["error"] = ("hang " if fired else "") + type(ex).__name__ + " " + str(ex)[:200]
        finally:
            timer.cancel()
        rec["sec"] = round(time.time() - t0, 1)
        log.write(json.dumps(rec, ensure_ascii=False) + "\n")
        log.flush()
        print(json.dumps(rec, ensure_ascii=False), flush=True)
        if "error" in rec:
            kill(mine)
            hwp, mine = start()

    def open_file(src_path: Path, rec: dict) -> None:
        ext = src_path.suffix.lower()
        src = stage / ("in" + ext)
        shutil.copy(src_path, src)
        fmt = {".hwpx": "HWPX", ".hwp": "HWP", ".docx": "OOXML"}.get(ext, "")
        rec["opened"] = bool(hwp.Open(str(src), fmt, "forceopen:true;versionwarning:false;suspendpassword:true"))
        rec["pages"] = int(hwp.PageCount) if rec["opened"] else 0

    for path in inputs:
        def body(rec, path=path):
            open_file(path, rec)
            if not rec["opened"]:
                return
            pages_png(out / "orig", path.stem, rec)
            dst = stage / "conv.docx"
            dst.unlink(missing_ok=True)
            rec["saved_docx"] = bool(hwp.SaveAs(str(dst), "OOXML", ""))
            if dst.exists():
                shutil.copy(dst, out / "hancom" / (path.stem + ".docx"))
            if make_hwp and path.suffix.lower() == ".hwpx":
                h = stage / "conv.hwp"
                h.unlink(missing_ok=True)
                rec["saved_hwp"] = bool(hwp.SaveAs(str(h), "HWP", ""))
                if h.exists():
                    shutil.copy(h, out / "hwp" / (path.stem + ".hwp"))
        run("ref", path, body)

    for label, d in reopen:
        for path in sorted(d.glob("*.docx")):
            def body(rec, path=path, label=label):
                rec["label"] = label
                open_file(path, rec)
                if rec["opened"]:
                    pages_png(out / "reopen" / label, path.stem, rec)
            run("reopen", path, body)

    try:
        hwp.Quit()
    except Exception:  # noqa: BLE001
        pass
    kill(mine & pids())
    log.close()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
