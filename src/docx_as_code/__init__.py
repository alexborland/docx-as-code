"""
docx-as-code: Define Word documents as YAML, with round-trip DOCX support.
"""

__version__ = "0.1.0"

from .decompose import decompose_docx
from .compile import compile_docx

__all__ = ["decompose_docx", "compile_docx"]
