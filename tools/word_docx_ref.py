# -*- coding: utf-8 -*-
"""Open .docx files in desktop Microsoft Word (black-box: open, count pages, export PDF, look).

    comv python -X utf8 word_docx_ref.py <out_dir> <label> [--dpi N] <docx files or folders...>

For each .docx: copy it to a temp folder, open it read-only in one hidden Word, record the page count Word
computes, export a PDF and write page PNGs to <out_dir>/word/<label>/<stem>-p<N>.png. One JSON line per file
goes to <out_dir>/word.jsonl. Never writes next to the inputs; closes only the Word it started.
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
import pypdfium2 as pdfium
import win32com.client

MAX_PAGES = 12
WD_STAT_PAGES = 2
WD_EXPORT_PDF = 17


def pids() -> set[int]:
    o = subprocess.run(["tasklist", "/FI", "IMAGENAME eq WINWORD.EXE", "/FO", "CSV", "/NH"], capture_output=True,
                       text=True, encoding="mbcs", errors="replace").stdout
    return {int(line.split('","')[1]) for line in o.splitlines() if line.upper().startswith('"WINWORD.EXE"')}


def kill(mine: set[int]) -> None:
    for p in mine:
        subprocess.run(["taskkill", "/PID", str(p), "/F"], capture_output=True)


def start():
    before = pids()
    word = win32com.client.DispatchEx("Word.Application")
    mine = pids() - before
    if not mine:
        print("ABORT: COM attached to a Word that was already running", flush=True)
        sys.exit(3)
    word.Visible = False
    word.DisplayAlerts = 0  # wdAlertsNone
    try:
        word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable: no macros
    except Exception:  # noqa: BLE001
        pass
    return word, mine


def main(argv: list[str]) -> int:
    out, label = Path(argv[0]), argv[1]
    rest = argv[2:]
    dpi = 50
    files: list[Path] = []
    i = 0
    while i < len(rest):
        if rest[i] == "--dpi":
            dpi = int(rest[i + 1])
            i += 2
            continue
        p = Path(rest[i])
        files.extend(sorted(p.glob("*.docx")) if p.is_dir() else [p])
        i += 1
    png_dir = out / "word" / label
    png_dir.mkdir(parents=True, exist_ok=True)
    stage = Path(os.environ["TEMP"]) / "word-docx-ref"
    stage.mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    word, mine = start()
    log = open(out / "word.jsonl", "a", encoding="utf-8")
    for path in files:
        rec = {"label": label, "name": path.name}
        fired: list[int] = []
        timer = threading.Timer(120, lambda m=mine: (fired.append(1), kill(m)))
        timer.start()
        t0 = time.time()
        src = stage / "in.docx"
        pdf = stage / "out.pdf"
        doc = None
        try:
            shutil.copy(path, src)
            pdf.unlink(missing_ok=True)
            doc = word.Documents.Open(str(src), False, True, False)  # ConfirmConversions, ReadOnly, AddToRecent
            doc.Repaginate()
            rec["pages"] = int(doc.ComputeStatistics(WD_STAT_PAGES))
            doc.ExportAsFixedFormat(str(pdf), WD_EXPORT_PDF)
            for old in png_dir.glob(path.stem + "-p*.png"):
                old.unlink()
            pdoc = pdfium.PdfDocument(str(pdf))
            rec["pdf_pages"] = len(pdoc)
            for n in range(min(len(pdoc), MAX_PAGES)):
                pdoc[n].render(scale=dpi / 72).to_pil().save(png_dir / f"{path.stem}-p{n + 1}.png")
            pdoc.close()
        except Exception as ex:  # noqa: BLE001
            rec["error"] = ("hang " if fired else "") + type(ex).__name__ + " " + str(ex)[:200]
        finally:
            timer.cancel()
            try:
                if doc is not None:
                    doc.Close(0)
            except Exception:  # noqa: BLE001
                pass
        rec["sec"] = round(time.time() - t0, 1)
        log.write(json.dumps(rec, ensure_ascii=False) + "\n")
        log.flush()
        print(json.dumps(rec, ensure_ascii=False), flush=True)
        if "error" in rec:
            kill(mine)
            word, mine = start()
    try:
        word.Quit(0)
    except Exception:  # noqa: BLE001
        pass
    time.sleep(1)
    kill(mine & pids())
    log.close()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
