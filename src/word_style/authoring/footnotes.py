"""Управление постраничными сносками OOXML (word/footnotes.xml) с поддержкой чтения существующих сносок."""

from __future__ import annotations

from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from lxml import etree

from ..enums import BuiltinParagraphStyle
from ..setup.xml_utils import W_NS, order_rpr, set_fonts, set_sz

RT_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
CT_FOOTNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"


class FootnoteManager:
    """Создаёт, дочитывает из существующего документа и сериализует word/footnotes.xml."""

    def __init__(
        self,
        doc,
        *,
        closing_paren: bool = True,
        font_name: str = "Times New Roman",
        size_pt: float = 12.0,
    ) -> None:
        self.doc = doc
        self.closing_paren = closing_paren
        self.font_name = font_name
        self.size_pt = size_pt
        self.next_id = 1
        self.footnotes_el = None
        self._part = None
        self._load_existing_if_present()

    def _load_existing_if_present(self) -> None:
        """Если в открытом документе уже есть /word/footnotes.xml, загрузить его без потери сносок."""
        for rel in self.doc.part.rels.values():
            if rel.reltype == RT_FOOTNOTES:
                self._part = rel.target_part
                blob = getattr(self._part, "blob", None) or getattr(self._part, "_blob", b"")
                if blob:
                    self.footnotes_el = parse_xml(blob)
                    ids = []
                    for fn in self.footnotes_el.findall(qn("w:footnote")):
                        raw_id = fn.get(qn("w:id"))
                        if raw_id is not None:
                            try:
                                ids.append(int(raw_id))
                            except ValueError:
                                pass
                    self.next_id = max([i for i in ids if i > 0], default=0) + 1
                break

    def _ensure_part(self) -> None:
        if self.footnotes_el is not None:
            return
        xml_init = (
            f'<w:footnotes xmlns:w="{W_NS}">'
            f'<w:footnote w:type="separator" w:id="-1">'
            f'<w:p><w:r><w:separator/></w:r></w:p>'
            f'</w:footnote>'
            f'<w:footnote w:type="continuationSeparator" w:id="0">'
            f'<w:p><w:r><w:continuationSeparator/></w:r></w:p>'
            f'</w:footnote>'
            f'</w:footnotes>'
        )
        self.footnotes_el = parse_xml(xml_init)
        part = Part(
            PackURI("/word/footnotes.xml"),
            CT_FOOTNOTES,
            blob=b"",
            package=self.doc.part.package,
        )
        self._part = part
        self.doc.part.relate_to(part, RT_FOOTNOTES)

    def _footnote_style_id(self) -> str:
        try:
            return self.doc.styles[BuiltinParagraphStyle.FOOTNOTE_TEXT.value].style_id
        except KeyError:
            return "FootnoteText"

    def count_existing(self) -> int:
        """Вернуть число пользовательских сносок (w:id > 0) в документе."""
        if self.footnotes_el is None:
            return 0
        cnt = 0
        for fn in self.footnotes_el.findall(qn("w:footnote")):
            raw_id = fn.get(qn("w:id"))
            if raw_id is not None and int(raw_id) > 0:
                cnt += 1
        return cnt

    def sync_format(self, *, closing_paren: bool, font_name: str, size_pt: float) -> int:
        """Обновить формат существующих сносок (наличие скобки ')' и шрифт/кегль) при смене пресета."""
        self.closing_paren = closing_paren
        self.font_name = font_name
        self.size_pt = size_pt
        if self.footnotes_el is None:
            return 0

        style_id = self._footnote_style_id()
        updated = 0
        for fn in self.footnotes_el.findall(qn("w:footnote")):
            raw_id = fn.get(qn("w:id"))
            if raw_id is None or int(raw_id) <= 0:
                continue
            updated += 1
            for p in fn.findall(qn("w:p")):
                pPr = p.find(qn("w:pPr"))
                if pPr is None:
                    pPr = OxmlElement("w:pPr")
                    p.insert(0, pPr)
                ps = pPr.find(qn("w:pStyle"))
                if ps is None:
                    ps = OxmlElement("w:pStyle")
                    pPr.insert(0, ps)
                ps.set(qn("w:val"), style_id)

                runs = p.findall(qn("w:r"))
                ref_idx = None
                for idx, r in enumerate(runs):
                    rPr = r.find(qn("w:rPr"))
                    if rPr is None:
                        rPr = OxmlElement("w:rPr")
                        r.insert(0, rPr)
                    set_fonts(rPr, font_name)
                    set_sz(rPr, size_pt)
                    order_rpr(rPr)
                    if r.find(qn("w:footnoteRef")) is not None:
                        ref_idx = idx

                if ref_idx is not None:
                    next_run = runs[ref_idx + 1] if ref_idx + 1 < len(runs) else None
                    next_t = next_run.find(qn("w:t")) if next_run is not None else None
                    has_paren_run = next_t is not None and (next_t.text or "") == ")"
                    if closing_paren and not has_paren_run:
                        fr_paren = OxmlElement("w:r")
                        frPr2 = OxmlElement("w:rPr")
                        set_fonts(frPr2, font_name)
                        set_sz(frPr2, size_pt)
                        fva2 = OxmlElement("w:vertAlign")
                        fva2.set(qn("w:val"), "superscript")
                        frPr2.append(fva2)
                        order_rpr(frPr2)
                        fr_paren.append(frPr2)
                        t_paren = OxmlElement("w:t")
                        t_paren.text = ")"
                        fr_paren.append(t_paren)
                        runs[ref_idx].addnext(fr_paren)
                    elif not closing_paren and has_paren_run:
                        p.remove(next_run)
        return updated

    def add_footnote(self, paragraph, text_str: str, *, mark: str | None = None) -> int:
        """Добавить сноску к абзацу (цифровой автономер или пользовательский знак, например '*')."""
        self._ensure_part()
        fid = self.next_id
        self.next_id += 1

        # Ссылка на сноску в основном тексте
        r = paragraph.add_run()
        rPr = r._r.get_or_add_rPr()
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "superscript")
        rPr.append(va)
        fn_ref = OxmlElement("w:footnoteReference")
        fn_ref.set(qn("w:id"), str(fid))
        if mark is not None:
            fn_ref.set(qn("w:customMarkFollows"), "1")
            r._r.append(fn_ref)
            t_mark = OxmlElement("w:t")
            t_mark.text = mark
            r._r.append(t_mark)
        else:
            r._r.append(fn_ref)

        # Содержимое сноски внизу страницы
        fn = OxmlElement("w:footnote")
        fn.set(qn("w:id"), str(fid))
        fp = OxmlElement("w:p")
        fpPr = OxmlElement("w:pPr")
        ps = OxmlElement("w:pStyle")
        ps.set(qn("w:val"), self._footnote_style_id())
        fpPr.append(ps)
        fp.append(fpPr)

        fr_mark = OxmlElement("w:r")
        frPr = OxmlElement("w:rPr")
        set_fonts(frPr, self.font_name)
        set_sz(frPr, self.size_pt)
        fva = OxmlElement("w:vertAlign")
        fva.set(qn("w:val"), "superscript")
        frPr.append(fva)
        order_rpr(frPr)
        fr_mark.append(frPr)
        if mark is not None:
            t_fmark = OxmlElement("w:t")
            t_fmark.text = mark
            fr_mark.append(t_fmark)
        else:
            fr_mark.append(OxmlElement("w:footnoteRef"))
        fp.append(fr_mark)

        if self.closing_paren and mark is None:
            fr_paren = OxmlElement("w:r")
            frPr2 = OxmlElement("w:rPr")
            set_fonts(frPr2, self.font_name)
            set_sz(frPr2, self.size_pt)
            fva2 = OxmlElement("w:vertAlign")
            fva2.set(qn("w:val"), "superscript")
            frPr2.append(fva2)
            order_rpr(frPr2)
            fr_paren.append(frPr2)
            t_paren = OxmlElement("w:t")
            t_paren.text = ")"
            fr_paren.append(t_paren)
            fp.append(fr_paren)

        fr_txt = OxmlElement("w:r")
        frPr_txt = OxmlElement("w:rPr")
        set_fonts(frPr_txt, self.font_name)
        set_sz(frPr_txt, self.size_pt)
        fr_txt.append(frPr_txt)
        t_el = OxmlElement("w:t")
        t_el.set(qn("xml:space"), "preserve")
        t_el.text = f" {text_str}"
        fr_txt.append(t_el)
        fp.append(fr_txt)

        fn.append(fp)
        self.footnotes_el.append(fn)
        return fid

    def finalize_blob(self) -> None:
        """Сериализовать накопленный XML сносок в бинарный blob OPC-части."""
        if self.footnotes_el is not None and self._part is not None:
            self._part._blob = etree.tostring(
                self.footnotes_el, xml_declaration=True, encoding="UTF-8", standalone=True
            )
