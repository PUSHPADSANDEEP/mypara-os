"""
HTML → DOCX via Microsoft Word (Windows COM) — same flow as Desktop htmlToword.py.
Requires: Microsoft Word + pywin32 on this machine (not Cloud Run / Linux).
"""
from __future__ import annotations

import atexit
import os
import tempfile
import threading
from pathlib import Path

from html_word_prep import prepare_html_document

WD_FORMAT_DOCUMENT_DEFAULT = 16
WD_DO_NOT_SAVE_CHANGES = 0

_lock = threading.Lock()
_word = None


def _decode_html(data: bytes) -> str:
    for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _get_word():
    global _word
    if _word is not None:
        return _word
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError(
            "pywin32 required (Windows): pip install pywin32"
        ) from exc

    try:
        pythoncom.CoInitialize()
    except Exception:
        pass

    # Late binding — matches content_migration / htmlToword.py
    word = win32com.client.dynamic.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        word.Options.ConfirmConversions = False
        word.Options.UpdateLinksAtOpen = False
    except Exception:
        pass
    _word = word
    return _word


def _quit_word() -> None:
    global _word
    with _lock:
        if _word is None:
            return
        try:
            _word.Quit()
        except Exception:
            pass
        _word = None


atexit.register(_quit_word)


def word_available() -> tuple[bool, str]:
    try:
        with _lock:
            _get_word()
        return True, "Microsoft Word ready"
    except Exception as exc:  # noqa: BLE001
        return False, str(exc)


def convert_html_bytes_to_docx(data: bytes, *, title: str = "Document") -> bytes:
    """Prepare HTML (html_word_prep) → Word Open → SaveAs DOCX → bytes."""
    prepared = prepare_html_document(_decode_html(data))
    # Ensure title in prepared head
    if "<title>" in prepared.lower():
        import re

        prepared = re.sub(
            r"<title>.*?</title>",
            f"<title>{title}</title>",
            prepared,
            count=1,
            flags=re.I | re.DOTALL,
        )

    with tempfile.TemporaryDirectory(prefix="h2w_") as tmp:
        root = Path(tmp)
        html_path = root / "prepared.html"
        docx_path = root / "out.docx"
        html_path.write_text(prepared, encoding="utf-8-sig")
        html_abs = os.path.abspath(str(html_path))
        docx_abs = os.path.abspath(str(docx_path))

        with _lock:
            word = _get_word()
            doc = word.Documents.Open(html_abs)
            try:
                if docx_path.exists():
                    try:
                        docx_path.unlink()
                    except OSError:
                        pass
                doc.SaveAs(docx_abs, FileFormat=WD_FORMAT_DOCUMENT_DEFAULT)
            finally:
                doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)

        if not docx_path.is_file() or docx_path.stat().st_size < 64:
            raise RuntimeError("Word did not produce a valid DOCX")
        return docx_path.read_bytes()
