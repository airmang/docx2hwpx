"""Word (.docx) <-> Hangul (.hwpx, .hwp) converter built on python-hwpx 7."""
from .api import ConversionError, ConversionResult, Loss, convert

__all__ = ["convert", "ConversionResult", "ConversionError", "Loss"]
__version__ = "0.2.0"
