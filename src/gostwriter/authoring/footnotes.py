"""Управление постраничными сносками OOXML (word/footnotes.xml) с поддержкой чтения существующих сносок."""

from __future__ import annotations

from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from lxml import etree

from ..config.elements import FootnoteSpec
from ..setup.xml_utils import W_NS, order_rpr, set_fonts, set_sz

RT_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
CT_FOOTNOTES = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"


class FootnoteManager:
    """Создаёт, дочитывает из существующего документа и сериализует word/footnotes.xml."""

    def __init__(
        self,
        doc,
        spec: FootnoteSpec | None = None,
        *,
        styles=None,
        closing_paren: bool | None = None,
        font_name: str | None = None,
        size_pt: float | None = None,
    ) -> None:
        """``spec`` — ``cfg.elements.footnote`` (None — умолчания ``FootnoteSpec``); ``styles`` — ``cfg.styles``
        (None — из ``doc._gostwriter_config``). ``closing_paren`` / ``font_name`` / ``size_pt`` — точечные подмены."""
        self.doc = doc
        self.spec = spec if spec is not None else FootnoteSpec()
        self.styles = styles
        self.closing_paren = closing_paren if closing_paren is not None else self.spec.closing_paren
        self.font_name = font_name if font_name is not None else self.spec.font
        self.size_pt = size_pt if size_pt is not None else self.spec.size_pt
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

    def _stylesheet(self):
        if self.styles is not None:
            return self.styles
        cfg = getattr(self.doc, "_gostwriter_config", None)
        return cfg.styles if cfg is not None else None

    def _footnote_style_id(self) -> str:
        sheet = self._stylesheet()
        sdef = sheet.get(self.spec.text_style) if sheet is not None else None
        name = sdef.name if sdef is not None else self.spec.text_style
        try:
            return self.doc.styles[name].style_id
        except KeyError:
            return sdef.style_id if sdef is not None else "".join(ch for ch in name if ch.isalnum())

    def _superscript_rpr(self):
        """rPr знака сноски / закрывающей скобки: шрифт, кегль, (опционально) верхний индекс."""
        rpr = OxmlElement("w:rPr")
        set_fonts(rpr, self.font_name)
        set_sz(rpr, self.size_pt)
        if self.spec.mark_superscript:
            va = OxmlElement("w:vertAlign")
            va.set(qn("w:val"), "superscript")
            rpr.append(va)
        order_rpr(rpr)
        return rpr

    def _paren_run(self):
        run = OxmlElement("w:r")
        run.append(self._superscript_rpr())
        t = OxmlElement("w:t")
        t.text = self.spec.closing_paren_text
        run.append(t)
        return run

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

    def sync_format(
        self,
        spec: FootnoteSpec | None = None,
        *,
        styles=None,
        closing_paren: bool | None = None,
        font_name: str | None = None,
        size_pt: float | None = None,
    ) -> int:
        """Обновить формат существующих сносок (закрывающая скобка, шрифт/кегль, стиль) по новой ``FootnoteSpec``."""
        if spec is not None:
            self.spec = spec
        if styles is not None:
            self.styles = styles
        self.closing_paren = closing_paren if closing_paren is not None else self.spec.closing_paren
        self.font_name = font_name if font_name is not None else self.spec.font
        self.size_pt = size_pt if size_pt is not None else self.spec.size_pt
        closing_paren = self.closing_paren
        font_name = self.font_name
        size_pt = self.size_pt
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
                    has_paren_run = next_t is not None and (next_t.text or "") == self.spec.closing_paren_text
                    if closing_paren and not has_paren_run:
                        runs[ref_idx].addnext(self._paren_run())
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
        if self.spec.mark_superscript:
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
        fr_mark.append(self._superscript_rpr())
        if mark is not None:
            t_fmark = OxmlElement("w:t")
            t_fmark.text = mark
            fr_mark.append(t_fmark)
        else:
            fr_mark.append(OxmlElement("w:footnoteRef"))
        fp.append(fr_mark)

        if self.closing_paren and mark is None:
            fp.append(self._paren_run())

        fr_txt = OxmlElement("w:r")
        frPr_txt = OxmlElement("w:rPr")
        set_fonts(frPr_txt, self.font_name)
        set_sz(frPr_txt, self.size_pt)
        fr_txt.append(frPr_txt)
        t_el = OxmlElement("w:t")
        t_el.set(qn("xml:space"), "preserve")
        t_el.text = f"{self.spec.leading_space}{text_str}"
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
