"""Генерация и экспорт валидных шаблонов Microsoft Word в формате .dotx."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import docx
from lxml import etree

from ..authoring._context import unwrap_doc
from ..authoring.document import GostDocument, _resolve_config, create_document
from ..config import DocConfig
from ..enums import StandardPreset
from ..setup.styles import resolve_paragraph_style

WML_DOC_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
WML_TEMPLATE_MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"


def _patch_content_types(xml_bytes: bytes, target_type: str) -> bytes:
    """Установить ContentType для /word/document.xml."""
    root = etree.fromstring(xml_bytes)
    patched = False
    for el in root:
        if el.tag.endswith("}Override") and el.attrib.get("PartName") == "/word/document.xml":
            el.set("ContentType", target_type)
            patched = True
    if not patched:
        raw_text = xml_bytes.decode("utf-8")
        source_type = WML_DOC_MAIN if target_type == WML_TEMPLATE_MAIN else WML_TEMPLATE_MAIN
        if source_type not in raw_text:
            raise ValueError(f"В [Content_Types].xml не найден тип документа для замены на {target_type}.")
        return raw_text.replace(source_type, target_type).encode("utf-8")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def open_raw_package(path: str | Path) -> docx.Document:
    """Открыть .docx или .dotx файл как python-docx Document (для .dotx в памяти подменяет ContentType)."""
    src = Path(path)
    if src.suffix.lower() != ".dotx":
        try:
            return docx.Document(str(src))
        except ValueError:
            pass

    out_buf = io.BytesIO()
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = _patch_content_types(data, WML_DOC_MAIN)
            zout.writestr(item, data)
    out_buf.seek(0)
    return docx.Document(out_buf)


def save_dotx(doc, out_path: str | Path) -> Path:
    """
    Сохранить документ в формате шаблона Word (.dotx) с корректным MIME-типом
    WML_TEMPLATE_MAIN в [Content_Types].xml.
    """
    raw_doc, _cfg, _nh, fn = unwrap_doc(doc)
    fn.finalize_blob()

    buf = io.BytesIO()
    raw_doc.save(buf)
    buf.seek(0)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(buf, "r") as zin, zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                data = _patch_content_types(data, WML_TEMPLATE_MAIN)
            zout.writestr(item, data)

    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_bytes(out_buf.getvalue())
    return target


def create_template_document(config: DocConfig | StandardPreset | str | Path | None = None) -> GostDocument:
    """
    Создать чистый документ-заготовку для шаблона .dotx:
    настроены поля, settings.xml, все экспресс-стили, word/numbering.xml и колонтитулы,
    а в теле документа оставлен один чистый стартовый абзац в стиле Обычный (Normal).

    ``config`` — DocConfig, имя пресета / StandardPreset, путь к .toml (``Path`` / строка на ``.toml``) или None
    (пресет ГОСТ 7.32-2017, как у create_document).
    """
    cfg = _resolve_config(config)
    gdoc = create_document(config=cfg)
    raw = gdoc.raw_doc
    body_style = cfg.elements.body_style

    # Гарантируем ровно один чистый стартовый абзац со стилем Normal
    for extra in list(raw.paragraphs[1:]):
        extra._element.getparent().remove(extra._element)
    if raw.paragraphs:
        p0 = raw.paragraphs[0]
        p0.style = resolve_paragraph_style(raw, body_style, cfg)
        p0.text = ""
    else:
        raw.add_paragraph(style=resolve_paragraph_style(raw, body_style, cfg))

    return gdoc


def build_dotx_template(
    out_path: str | Path,
    config: DocConfig | StandardPreset | str | Path | None = None,
) -> Path:
    """Сгенерировать чистый шаблон .dotx для выбранной конфигурации (DocConfig / имя / путь к .toml; None — пресет
    ГОСТ 7.32-2017) и сохранить на диск."""
    gdoc = create_template_document(config)
    return save_dotx(gdoc, out_path)
