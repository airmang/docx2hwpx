"""Converter core: one file in, one file out (see api.convert for the contract).

The direction comes from the source suffix: .docx -> .hwpx (docx_reader + writer), .hwpx/.hwp -> .docx
(hwpx_reader + docx_writer). The source is only read; nothing is ever written next to it except the
chosen output, and never an .hwp/.hwpx in the Hangul -> Word direction.
"""
from __future__ import annotations

import os
import tempfile
import time
import zipfile
from pathlib import Path

from .api import ConversionResult, ProgressCallback
from .losses import LossLog

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
WORD_SUFFIXES = (".docx",)
HANGUL_SUFFIXES = (".hwpx", ".hwp")


def direction_for(source: Path | str) -> str | None:
    """"to_hwpx" for a Word source, "to_docx" for a Hangul source, None otherwise."""
    suffix = Path(source).suffix.lower()
    if suffix in WORD_SUFFIXES:
        return "to_hwpx"
    if suffix in HANGUL_SUFFIXES:
        return "to_docx"
    return None


def output_suffix(direction: str) -> str:
    return ".hwpx" if direction == "to_hwpx" else ".docx"


def _check_input(source: Path) -> str | None:
    """A one-line Korean reason the .docx cannot be converted, or None."""
    if not source.exists():
        return "원본 파일을 찾을 수 없습니다."
    if not source.is_file():
        return "원본이 파일이 아닙니다."
    try:
        with open(source, "rb") as fh:
            head = fh.read(8)
            if head == OLE_MAGIC:
                fh.seek(0)
                blob = fh.read(1 << 20)
                if "EncryptionInfo".encode("utf-16-le") in blob or b"EncryptedPackage" in blob \
                        or "EncryptedPackage".encode("utf-16-le") in blob:
                    return "암호가 걸린 문서는 바꿀 수 없습니다. Word에서 암호를 푼 뒤 다시 시도해 주세요."
                return "예전 Word 형식(.doc)은 바꿀 수 없습니다. Word에서 .docx로 저장한 뒤 다시 시도해 주세요."
    except OSError:
        return "원본 파일을 읽을 수 없습니다."
    if not zipfile.is_zipfile(source):
        return "Word 문서(.docx)가 아니거나 파일이 손상되었습니다."
    return None


def _check_hangul_input(source: Path) -> str | None:
    """A one-line Korean reason the Hangul file cannot be converted, or None (deeper checks in the reader)."""
    if not source.exists():
        return "원본 파일을 찾을 수 없습니다."
    if not source.is_file():
        return "원본이 파일이 아닙니다."
    try:
        with open(source, "rb") as fh:
            head = fh.read(8)
    except OSError:
        return "원본 파일을 읽을 수 없습니다."
    if head != OLE_MAGIC and not zipfile.is_zipfile(source):
        return "한글 문서(.hwpx/.hwp)가 아니거나 파일이 손상되었습니다."
    return None


def _same_file(a: Path, b: Path) -> bool:
    try:
        if a.exists() and b.exists():
            return os.path.samefile(a, b)
    except OSError:
        pass
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


def convert_file(source: Path, output: Path, *, overwrite: bool = False,
                 progress: ProgressCallback | None = None, keep_hangul_breaks: bool = True) -> ConversionResult:
    t0 = time.time()
    source, output = Path(source), Path(output)

    def fail(msg: str) -> ConversionResult:
        return ConversionResult(source=source, output=output, ok=False, error=msg, seconds=time.time() - t0)

    def report(frac: float, text: str) -> None:
        if progress:
            try:
                progress(frac, text)
            except Exception:  # noqa: BLE001 - a GUI callback must not break the conversion
                pass

    report(0.0, "준비 중")
    direction = direction_for(source)
    if direction is None:
        return fail("워드(.docx)나 한글(.hwpx, .hwp) 파일만 바꿀 수 있습니다.")
    out_suffix = output.suffix.lower()
    if direction == "to_docx" and out_suffix in HANGUL_SUFFIXES:
        return fail("한글 문서를 바꾼 결과는 .docx 로만 저장합니다. 한글 파일(.hwp/.hwpx)에는 쓰지 않습니다.")
    if out_suffix != output_suffix(direction):
        if direction == "to_docx":
            return fail("저장할 파일 이름은 .docx 로 끝나야 합니다.")
        return fail("저장할 파일 이름은 .hwpx 로 끝나야 합니다.")
    if _same_file(source, output):
        return fail("원본 파일에 덮어쓸 수 없습니다. 다른 이름으로 저장해 주세요.")
    if output.exists() and output.is_dir():
        return fail("저장할 곳이 폴더입니다. 파일 이름을 정해 주세요.")
    if output.exists() and not overwrite:
        return fail("같은 이름의 파일이 이미 있습니다.")
    if direction == "to_docx":
        return _to_docx(source, output, overwrite, report, fail, t0, keep_hangul_breaks)

    reason = _check_input(source)
    if reason:
        return fail(reason)

    from .docx_reader import DocxError, DocxReader
    from .writer import HwpxWriter

    losses = LossLog()
    try:
        report(0.05, "Word 문서를 읽는 중")
        reader = DocxReader(str(source), losses)
        model = reader.read()
        report(0.3, "한글 문서로 옮기는 중")
        doc = HwpxWriter(model, losses, report).write()
        report(0.88, "저장 중")
        data = doc.to_bytes()
    except DocxError as ex:
        return fail(str(ex))
    except (zipfile.BadZipFile, KeyError, EOFError):
        return fail("Word 문서(.docx)가 손상되어 읽을 수 없습니다.")
    except MemoryError:
        return fail("문서가 너무 커서 바꿀 수 없습니다.")
    except Exception as ex:  # noqa: BLE001 - never raise to the GUI
        return fail(f"변환 중 오류가 났습니다({type(ex).__name__}).")

    err = _save(data, output, overwrite, ".hwpx")
    if err:
        return fail(err)
    report(1.0, "끝")
    return ConversionResult(source=source, output=output, ok=True, losses=losses.to_list(),
                            seconds=time.time() - t0)


def _to_docx(source: Path, output: Path, overwrite: bool, report, fail, t0,
             keep_breaks: bool = True) -> ConversionResult:
    reason = _check_hangul_input(source)
    if reason:
        return fail(reason)

    from .docx_writer import DocxWriter
    from .hwpx_reader import HangulReadError, read_hangul

    losses = LossLog()
    try:
        report(0.05, "한글 문서를 읽는 중")
        model = read_hangul(source, losses, keep_breaks=keep_breaks)
        report(0.3, "Word 문서로 옮기는 중")
        data = DocxWriter(model, losses, report, keep_breaks=keep_breaks).write()
    except HangulReadError as ex:
        return fail(str(ex))
    except (zipfile.BadZipFile, EOFError):
        return fail("한글 문서가 손상되어 읽을 수 없습니다.")
    except MemoryError:
        return fail("문서가 너무 커서 바꿀 수 없습니다.")
    except RecursionError:
        return fail("문서 구조가 너무 깊어서 바꿀 수 없습니다.")
    except Exception as ex:  # noqa: BLE001 - never raise to the GUI
        return fail(f"변환 중 오류가 났습니다({type(ex).__name__}).")
    report(0.92, "저장 중")
    err = _save(data, output, overwrite, ".docx")
    if err:
        return fail(err)
    report(1.0, "끝")
    return ConversionResult(source=source, output=output, ok=True, losses=losses.to_list(),
                            seconds=time.time() - t0)


def _save(data: bytes, output: Path, overwrite: bool, suffix: str) -> str | None:
    """Write data to output through a temp file in the same folder. A Korean reason on failure."""
    try:
        output.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(prefix=".~" + output.stem, suffix=suffix + ".tmp", dir=str(output.parent))
        try:
            with os.fdopen(fd, "wb") as fh:
                fh.write(data)
            if output.exists() and not overwrite:
                return "같은 이름의 파일이 이미 있습니다."
            os.replace(tmp, output)
        finally:
            if os.path.exists(tmp):
                os.unlink(tmp)
    except PermissionError:
        app = "한글" if suffix == ".hwpx" else "Word"
        return f"파일을 저장할 수 없습니다. 같은 파일이 다른 프로그램({app} 등)에서 열려 있는지 확인해 주세요."
    except OSError:
        return "파일을 저장할 수 없습니다. 저장할 곳을 확인해 주세요."
    return None
