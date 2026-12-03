"""Public contract shared by the converter core and the GUI. Do not change field names without updating both."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Literal

LossKind = Literal["dropped", "changed"]


@dataclass(frozen=True)
class Loss:
    """Something the converted copy does not carry as the source had it (Word -> Hangul or Hangul -> Word).

    feature: short stable id ("textbox", "equation", "comment", "floating_picture", "master_page", ...)
    kind: "dropped" (gone) or "changed" (there, but different)
    count: how many places
    label: Korean text for the person ("글상자 3개가 빠졌습니다")
    """

    feature: str
    kind: LossKind
    count: int
    label: str


@dataclass
class ConversionResult:
    source: Path
    output: Path
    ok: bool
    losses: list[Loss] = field(default_factory=list)
    error: str | None = None  # Korean, one line, when ok is False
    seconds: float = 0.0
    pages_hint: int | None = None  # None: unknown


class ConversionError(Exception):
    """A file that cannot be converted at all (not a Word/Hangul file, encrypted, broken)."""


ProgressCallback = Callable[[float, str], None]  # (0.0-1.0, Korean status text)


def convert(source: Path | str, output: Path | str, *, overwrite: bool = False,
            progress: ProgressCallback | None = None, keep_hangul_breaks: bool = True) -> ConversionResult:
    """Convert one file. Never raises for a bad input file: returns ok=False with a Korean one-line error.

    The direction comes from the source suffix: .docx -> .hwpx, .hwpx/.hwp -> .docx. The output suffix
    must match the direction (an .hwp/.hwpx output is always refused for a Hangul source: Hangul files
    are only read). Refuses to overwrite an existing output unless overwrite=True, and never writes over
    the source.

    keep_hangul_breaks (Hangul -> Word only): Word keeps each line and page where Hangul broke it, so the
    pages look as in Hangul; text edited later in Word keeps those breaks. False: Word lays the text out
    itself.
    """
    from .core import convert_file  # the core lives in core.py; imported lazily so the GUI starts fast

    return convert_file(Path(source), Path(output), overwrite=overwrite, progress=progress,
                        keep_hangul_breaks=keep_hangul_breaks)
