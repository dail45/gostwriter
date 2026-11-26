"""Normalization of generated .docx/.dotx packages into comparable text snapshots.

What is included
    * every part under ``word/`` ending in ``.xml`` or ``.rels`` (incl. ``word/_rels/*.rels``)
    * ``[Content_Types].xml``
    * every other binary part under ``word/`` (e.g. media) as ``<part name>: <sha256 hex>``

What is excluded
    * ``docProps/*`` (core/app properties contain timestamps), ``_rels/.rels``, customXml, etc.

What is stripped / normalized (and nothing else)
    * all attributes whose local name starts with ``rsid`` (``w:rsidR``, ``w:rsidRDefault``,
      ``w:rsidP``, ``w:rsidRPr``, ``w:rsidSect``, ``w:rsidTr``, ``w:rsidDel`` ...)
    * the ``<w:rsids>`` element (in settings.xml)
    * whitespace-only text between elements (lxml ``remove_blank_text``), then pretty-printed
      with ``etree.tostring(pretty_print=True)``.  Attribute order is kept as produced.

Nondeterminism review: the library/python-docx emit no timestamps, GUIDs, paraId or textId
into ``word/*``; python-docx's default template is a static package.  Two consecutive runs
(in separate interpreter processes) produce identical snapshots, so nothing else is stripped.
"""

from __future__ import annotations

import hashlib
import io
import zipfile

from lxml import etree

# Static parts of python-docx's default template that the library never writes.
# Stored as a hash of the normalized XML (still detects any change) to keep snapshots small.
HASH_ONLY_PARTS = frozenset({
    "word/stylesWithEffects.xml",
    "word/theme/theme1.xml",
    "word/fontTable.xml",
    "word/webSettings.xml",
})


def _local(name: str) -> str:
    return name.rsplit("}", 1)[-1] if "}" in name else name


def normalize_xml(data: bytes) -> str:
    parser = etree.XMLParser(remove_blank_text=True, resolve_entities=False, huge_tree=True)
    root = etree.fromstring(data, parser)
    for el in list(root.iter()):
        if not isinstance(el.tag, str):  # comments / PIs
            continue
        for attr in list(el.attrib):
            if _local(attr).startswith("rsid"):
                del el.attrib[attr]
    for rsids in [e for e in root.iter() if isinstance(e.tag, str) and _local(e.tag) == "rsids"]:
        parent = rsids.getparent()
        if parent is not None:
            parent.remove(rsids)
    return etree.tostring(root, pretty_print=True, encoding="unicode")


def extract_parts(docx_bytes: bytes) -> dict[str, str]:
    parts: dict[str, str] = {}
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        for name in sorted(zf.namelist()):
            if name.endswith("/"):
                continue
            if name == "[Content_Types].xml":
                parts[name] = normalize_xml(zf.read(name))
            elif name in HASH_ONLY_PARTS:
                parts[name] = "sha256:" + hashlib.sha256(normalize_xml(zf.read(name)).encode()).hexdigest()
            elif name.startswith("word/"):
                if name.endswith((".xml", ".rels")):
                    parts[name] = normalize_xml(zf.read(name))
                else:
                    parts[name] = hashlib.sha256(zf.read(name)).hexdigest()
    return parts


def snapshot_case(name: str) -> dict[str, str]:
    from .cases import CASES

    return extract_parts(CASES[name]())


def part_to_filename(part: str) -> str:
    """Map a part path to a flat snapshot file name (``word/media/x.png`` -> ``word__media__x.png.xml``)."""
    return part.replace("/", "__") + ".xml"
