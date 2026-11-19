"""Экспортёры документов .docx, шаблонов .dotx и интеграция с MS Word."""

from .docx_writer import save_docx
from .dotx_writer import (
    WML_DOC_MAIN,
    WML_TEMPLATE_MAIN,
    build_dotx_template,
    create_template_document,
    open_raw_package,
    save_dotx,
)
from .word_com import update_and_export_pdf, verify_dotx_with_word

__all__ = [
    "WML_DOC_MAIN",
    "WML_TEMPLATE_MAIN",
    "build_dotx_template",
    "create_template_document",
    "open_raw_package",
    "save_docx",
    "save_dotx",
    "update_and_export_pdf",
    "verify_dotx_with_word",
]
