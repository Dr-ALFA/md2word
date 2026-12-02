"""تحويل Markdown إلى Word (docx) مع دعم كامل للعربية والاتجاه من اليمين لليسار."""
import os
import re

import mistune
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ---------------------------------------------------------------- القوالب
THEMES = {
    "رسمي (كحلي)": {"heading": "1F3864", "accent": "2E74B5", "light": "DEEAF6", "quote": "F2F6FB"},
    "حديث (أخضر)": {"heading": "0B5D3B", "accent": "12855A", "light": "E2F3EA", "quote": "F1F8F4"},
    "عنابي": {"heading": "6B1B30", "accent": "9C2C4A", "light": "F6E3E8", "quote": "FBF3F5"},
    "كلاسيكي (أسود)": {"heading": "000000", "accent": "404040", "light": "E7E7E7", "quote": "F5F5F5"},
}

DIRECTIONS = ["تلقائي", "يمين لليسار دائماً", "يسار لليمين دائماً"]

RTL_RE = re.compile(r"[֐-ࣿיִ-﷿ﹰ-﻿]")
LTR_RE = re.compile(r"[A-Za-zÀ-ɏЀ-ӿ]")
STRONG_RE = re.compile(r"[֐-ࣿיִ-﷿ﹰ-﻿A-Za-zÀ-ɏЀ-ӿ]")

BULLETS = ["•", "◦", "▪"]
# مقطع لاتيني: من أول حرف لاتيني حتى آخر حرف/رقم لاتيني قبل أي حرف عربي
LATIN_SEG_RE = re.compile(
    r"[A-Za-z\u00C0-\u024F\u0400-\u04FF]"
    r"(?:[^\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]*[A-Za-z0-9\u00C0-\u024F\u0400-\u04FF)\]])?")

# ترتيب العناصر داخل XML كما يشترطه Word
PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
             "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
             "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
             "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing",
             "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
             "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
             "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish",
             "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight",
             "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
             "eastAsianLayout", "specVanish", "oMath"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
               "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders",
               "shd", "tblLayout", "tblCellMar", "tblLook"]
TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
              "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"]


def _set_child(parent, el, order):
    """يضيف عنصراً (أو يستبدله) في موضعه الصحيح حسب ترتيب المخطط."""
    tag = el.tag.split("}")[1]
    for old in parent.findall(qn("w:" + tag)):
        parent.remove(old)
    idx = order.index(tag)
    later = {qn("w:" + t) for t in order[idx + 1:]}
    for i, child in enumerate(parent):
        if child.tag in later:
            parent.insert(i, el)
            return el
    parent.append(el)
    return el


def _el(tag, **attrs):
    e = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        e.set(qn("w:" + k), str(v))
    return e


def _shd(fill):
    return _el("shd", val="clear", color="auto", fill=fill)


def detect_dir(text, default_rtl):
    m = STRONG_RE.search(text or "")
    if not m:
        return default_rtl
    return bool(RTL_RE.match(m.group(0)))


def plain_text(tokens):
    out = []
    for t in tokens or []:
        if "raw" in t and t["type"] in ("text", "codespan", "inline_html"):
            out.append(t["raw"])
        if t.get("children"):
            out.append(plain_text(t["children"]))
    return "".join(out)


# ---------------------------------------------------------------- المحوّل
class Converter:
    def __init__(self, font="Sakkal Majalla", size=14, theme="رسمي (كحلي)",
                 direction="تلقائي", justify=True, page_numbers=True,
                 code_font="Consolas"):
        self.font = font
        self.size = float(size)
        self.theme = THEMES.get(theme, next(iter(THEMES.values())))
        self.direction = direction
        self.justify = justify
        self.page_numbers = page_numbers
        self.code_font = code_font
        self.md = mistune.create_markdown(
            renderer=None, plugins=["table", "strikethrough", "task_lists", "url"])

    # ------------------------------------------------ الواجهة العامة
    def convert(self, md_path, docx_path):
        with open(md_path, "r", encoding="utf-8-sig") as f:
            text = f.read()
        text = re.sub(r"\A---\s*\n.*?\n---\s*\n", "", text, flags=re.S)  # YAML front matter
        self.base_dir = os.path.dirname(os.path.abspath(md_path))

        if self.direction == DIRECTIONS[1]:
            self.default_rtl = True
        elif self.direction == DIRECTIONS[2]:
            self.default_rtl = False
        else:
            self.default_rtl = len(RTL_RE.findall(text)) >= len(LTR_RE.findall(text))

        self.doc = Document()
        self._setup_document()
        tokens = self.md(text)
        self._blocks(tokens, depth=0, quote=False)
        self.doc.save(docx_path)

    # ------------------------------------------------ تهيئة المستند
    def _setup_document(self):
        sec = self.doc.sections[0]
        sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)  # A4
        sec.top_margin = sec.bottom_margin = Cm(2.5)
        sec.left_margin = sec.right_margin = Cm(2.2)

        styles = self.doc.styles
        normal = styles["Normal"]
        self._style_rpr(normal, self.font, self.size, lang=True)
        pf = normal.paragraph_format
        pf.space_after = Pt(6)
        pf.line_spacing = 1.15

        sizes = {1: 10, 2: 6, 3: 4, 4: 2, 5: 1, 6: 0}
        for lvl, extra in sizes.items():
            st = styles["Heading %d" % lvl]
            color = self.theme["heading"] if lvl <= 2 else self.theme["accent"]
            self._style_rpr(st, self.font, self.size + extra, bold=True, color=color,
                            italic=(lvl == 6))
            st.paragraph_format.space_before = Pt(18 if lvl == 1 else 12)
            st.paragraph_format.space_after = Pt(8 if lvl <= 2 else 4)
            st.paragraph_format.keep_with_next = True
            if lvl == 1:  # خط سفلي تحت العنوان الرئيسي
                pPr = st.element.get_or_add_pPr()
                bdr = _el("pBdr")
                bdr.append(_el("bottom", val="single", sz="8", space="4",
                               color=self.theme["accent"]))
                _set_child(pPr, bdr, PPR_ORDER)

        # نمط الكود
        code = styles.add_style("Code Block", 1)
        code.base_style = normal
        self._style_rpr(code, self.code_font, max(self.size - 3, 9))
        code.paragraph_format.space_after = Pt(0)
        code.paragraph_format.line_spacing = 1.0
        cpPr = code.element.get_or_add_pPr()
        _set_child(cpPr, _shd("F4F4F4"), PPR_ORDER)

        if self.page_numbers:
            p = sec.footer.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self._field(p, "PAGE")

    def _style_rpr(self, style, font, size, bold=False, italic=False, color=None, lang=False):
        rPr = style.element.get_or_add_rPr()
        for tag in ("rFonts", "b", "bCs", "i", "iCs", "color", "sz", "szCs", "lang"):
            for old in rPr.findall(qn("w:" + tag)):
                rPr.remove(old)
        _set_child(rPr, _el("rFonts", ascii=font, hAnsi=font, cs=font, eastAsia=font), RPR_ORDER)
        if bold:
            _set_child(rPr, _el("b"), RPR_ORDER)
            _set_child(rPr, _el("bCs"), RPR_ORDER)
        if italic:
            _set_child(rPr, _el("i"), RPR_ORDER)
            _set_child(rPr, _el("iCs"), RPR_ORDER)
        if color:
            _set_child(rPr, _el("color", val=color), RPR_ORDER)
        half = str(int(round(size * 2)))
        _set_child(rPr, _el("sz", val=half), RPR_ORDER)
        _set_child(rPr, _el("szCs", val=half), RPR_ORDER)
        if lang:
            _set_child(rPr, _el("lang", val="en-US", bidi="ar-SA"), RPR_ORDER)

    def _field(self, p, instr):
        r = p.add_run()
        r._r.append(_el("fldChar", fldCharType="begin"))
        r = p.add_run()
        it = _el("instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = " %s " % instr
        r._r.append(it)
        r = p.add_run()
        r._r.append(_el("fldChar", fldCharType="end"))

    # ------------------------------------------------ الفقرات
    def _para(self, text_for_dir, style=None, rtl=None, justify=None):
        p = self.doc.add_paragraph(style=style)
        if rtl is None:
            rtl = detect_dir(text_for_dir, self.default_rtl)
        p._rtl = rtl
        if rtl:
            _set_child(p._p.get_or_add_pPr(), _el("bidi"), PPR_ORDER)
        if justify if justify is not None else self.justify:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        return p

    def _decorate_quote(self, p, depth):
        pPr = p._p.get_or_add_pPr()
        bdr = _el("pBdr")
        for side in ("left", "right"):
            bdr.append(_el(side, val="single", sz="18", space="8", color=self.theme["accent"]))
        _set_child(pPr, bdr, PPR_ORDER)
        _set_child(pPr, _shd(self.theme["quote"]), PPR_ORDER)
        p.paragraph_format.left_indent = Cm(0.6 + depth * 0.7)
        p.paragraph_format.right_indent = Cm(0.6)

    # ------------------------------------------------ الكتل
    def _blocks(self, tokens, depth, quote):
        for t in tokens:
            typ = t["type"]
            if typ == "heading":
                lvl = min(t["attrs"]["level"], 6)
                p = self._para(plain_text(t["children"]), style="Heading %d" % lvl, justify=False)
                self._inline(p, t["children"])
            elif typ in ("paragraph", "block_text"):
                # صورة منفردة في فقرة
                kids = t["children"]
                if len(kids) == 1 and kids[0]["type"] == "image" and self._image_block(kids[0]):
                    continue
                p = self._para(plain_text(kids))
                if quote:
                    self._decorate_quote(p, depth)
                elif depth:
                    p.paragraph_format.left_indent = Cm(0.9 * depth)
                self._inline(p, kids)
            elif typ == "list":
                self._list(t, depth, quote)
            elif typ == "block_quote":
                self._blocks(t["children"], depth, True)
            elif typ == "block_code":
                self._code(t["raw"], depth)
            elif typ == "thematic_break":
                p = self.doc.add_paragraph()
                bdr = _el("pBdr")
                bdr.append(_el("bottom", val="single", sz="6", space="1", color="BFBFBF"))
                _set_child(p._p.get_or_add_pPr(), bdr, PPR_ORDER)
            elif typ == "table":
                self._table(t)
            elif typ == "block_html":
                txt = re.sub(r"<[^>]+>", "", t.get("raw", "")).strip()
                if re.search(r"page-?break", t.get("raw", ""), re.I):
                    self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
                elif txt:
                    p = self._para(txt)
                    p.add_run(txt)
            elif t.get("children"):
                self._blocks(t["children"], depth, quote)

    def _list(self, t, depth, quote):
        ordered = t["attrs"].get("ordered", False)
        num = t["attrs"].get("start", 1) or 1
        for item in t["children"]:
            marker = "%d. " % num if ordered else BULLETS[depth % 3] + "  "
            if item["type"] == "task_list_item":
                marker = ("☑ " if item["attrs"].get("checked") else "☐ ")
            first = True
            for child in item["children"]:
                if child["type"] in ("paragraph", "block_text"):
                    p = self._para(plain_text(child["children"]), justify=False)
                    pf = p.paragraph_format
                    pf.left_indent = Cm(0.9 * (depth + 1))
                    pf.first_line_indent = Cm(-0.6) if first else None
                    pf.space_after = Pt(2)
                    if quote:
                        self._decorate_quote(p, depth + 1)
                    if first:
                        mfmt = {} if ordered else {"color": self.theme["accent"], "bold": True}
                        self._add_text(p, marker, mfmt)
                    self._inline(p, child["children"])
                    first = False
                elif child["type"] == "list":
                    self._list(child, depth + 1, quote)
                else:
                    self._blocks([child], depth + 1, quote)
            num += 1
        self.doc.paragraphs[-1].paragraph_format.space_after = Pt(8)

    def _code(self, raw, depth):
        p = self._para("", style="Code Block", rtl=False, justify=False)
        p.paragraph_format.left_indent = Cm(0.3 + 0.9 * depth)
        p.paragraph_format.right_indent = Cm(0.3)
        p.paragraph_format.space_after = Pt(10)
        lines = raw.rstrip("\n").split("\n")
        for i, line in enumerate(lines):
            if i:
                p.add_run().add_break()
            p.add_run(line)

    def _table(self, t):
        head = next((c for c in t["children"] if c["type"] == "table_head"), None)
        body = next((c for c in t["children"] if c["type"] == "table_body"), None)
        rows = []
        if head:
            rows.append(head["children"])
        if body:
            rows += [r["children"] for r in body["children"]]
        if not rows:
            return
        ncols = max(len(r) for r in rows)
        table = self.doc.add_table(rows=len(rows), cols=ncols)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        all_text = " ".join(plain_text(c["children"]) for r in rows for c in r)
        rtl = detect_dir(all_text, self.default_rtl)
        if rtl:
            _set_child(table._tbl.tblPr, _el("bidiVisual"), TBLPR_ORDER)

        for ri, cells in enumerate(rows):
            is_head = head is not None and ri == 0
            for ci in range(ncols):
                cell = table.cell(ri, ci)
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(2)
                if ci >= len(cells):
                    continue
                c = cells[ci]
                p._rtl = detect_dir(plain_text(c["children"]), rtl)
                if p._rtl:
                    _set_child(p._p.get_or_add_pPr(), _el("bidi"), PPR_ORDER)
                align = (c.get("attrs") or {}).get("align")
                if align == "center" or is_head:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                tcPr = cell._tc.get_or_add_tcPr()
                if is_head:
                    _set_child(tcPr, _shd(self.theme["heading"]), TCPR_ORDER)
                    self._inline(p, c["children"], base={"bold": True, "color": "FFFFFF"})
                else:
                    if ri % 2 == 0:
                        _set_child(tcPr, _shd(self.theme["light"]), TCPR_ORDER)
                    self._inline(p, c["children"])
        self.doc.add_paragraph().paragraph_format.space_after = Pt(4)

    def _resolve(self, url):
        if re.match(r"^[a-z]+://", url, re.I):
            return None
        path = url if os.path.isabs(url) else os.path.join(self.base_dir, url)
        path = path.split("#")[0].split("?")[0]
        return path if os.path.isfile(path) else None

    def _image_block(self, tok):
        path = self._resolve(tok["attrs"].get("url", ""))
        if not path:
            return False
        try:
            p = self.doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            shape = p.add_run().add_picture(path)
            max_w = Cm(16)
            if shape.width > max_w:
                ratio = max_w / shape.width
                shape.width = max_w
                shape.height = int(shape.height * ratio)
            alt = plain_text(tok.get("children"))
            if alt:
                cap = self._para(alt, justify=False)
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                self._add_text(cap, alt, {"italic": True, "color": "595959",
                                          "size": self.size - 2})
            return True
        except Exception:
            return False

    # ------------------------------------------------ النص المضمَّن
    def _run_fmt(self, r, bold=False, italic=False, strike=False, color=None, code=False,
                 underline=False, size=None, rtl=False, **_):
        rPr = r._r.get_or_add_rPr()
        if rtl:
            _set_child(rPr, _el("rtl"), RPR_ORDER)
        if code:
            _set_child(rPr, _el("rFonts", ascii=self.code_font, hAnsi=self.code_font), RPR_ORDER)
            _set_child(rPr, _shd("EFEFEF"), RPR_ORDER)
            size = size or max(self.size - 2, 9)
            color = color or "C7254E"
        if bold:
            _set_child(rPr, _el("b"), RPR_ORDER)
            _set_child(rPr, _el("bCs"), RPR_ORDER)
        if italic:
            _set_child(rPr, _el("i"), RPR_ORDER)
            _set_child(rPr, _el("iCs"), RPR_ORDER)
        if strike:
            _set_child(rPr, _el("strike"), RPR_ORDER)
        if color:
            _set_child(rPr, _el("color", val=color), RPR_ORDER)
        if size:
            half = str(int(round(size * 2)))
            _set_child(rPr, _el("sz", val=half), RPR_ORDER)
            _set_child(rPr, _el("szCs", val=half), RPR_ORDER)
        if underline:
            _set_child(rPr, _el("u", val="single"), RPR_ORDER)

    def _add_text(self, parent_p, text, fmt, container=None):
        # في الفقرات العربية: النص اللاتيني في تشغيل عادي، والباقي (عربي، مسافات، رموز) في تشغيل rtl
        # وإلا فإن Word يرتّب المسافات والنقاط والترقيم من اليسار لليمين.
        if getattr(parent_p, "_rtl", False) and not fmt.get("code"):
            parts, pos = [], 0
            for m in LATIN_SEG_RE.finditer(text):
                if m.start() > pos:
                    parts.append((text[pos:m.start()], True))
                parts.append((m.group(0), False))
                pos = m.end()
            if pos < len(text):
                parts.append((text[pos:], True))
        else:
            parts = [(text, False)]
        r = None
        for chunk, rtl in parts:
            r = parent_p.add_run(chunk)
            self._run_fmt(r, rtl=rtl, **fmt)
            if container is not None:  # نقل التشغيل داخل رابط
                container.append(r._r)
        return r

    def _inline(self, p, tokens, base=None, container=None):
        fmt = dict(base or {})
        for t in tokens:
            typ = t["type"]
            if typ == "text":
                self._add_text(p, t["raw"], fmt, container)
            elif typ == "strong":
                self._inline(p, t["children"], {**fmt, "bold": True}, container)
            elif typ == "emphasis":
                self._inline(p, t["children"], {**fmt, "italic": True}, container)
            elif typ == "strikethrough":
                self._inline(p, t["children"], {**fmt, "strike": True}, container)
            elif typ == "codespan":
                self._add_text(p, t["raw"], {**fmt, "code": True}, container)
            elif typ == "linebreak":
                r = p.add_run()
                r.add_break()
                if container is not None:
                    container.append(r._r)
            elif typ == "softbreak":
                self._add_text(p, " ", fmt, container)
            elif typ == "link":
                url = t["attrs"].get("url", "")
                hl = _el("hyperlink")
                if url.startswith("#"):
                    hl.set(qn("w:anchor"), url[1:])
                else:
                    rid = p.part.relate_to(url, RT.HYPERLINK, is_external=True)
                    hl.set(qn("r:id"), rid)
                p._p.append(hl)
                self._inline(p, t["children"],
                             {**fmt, "color": "0563C1", "underline": True}, hl)
            elif typ == "image":
                alt = plain_text(t.get("children")) or t["attrs"].get("url", "")
                self._add_text(p, "[صورة: %s]" % alt, {**fmt, "italic": True}, container)
            elif typ == "inline_html":
                raw = t.get("raw", "")
                if re.match(r"<br\s*/?>", raw, re.I):
                    r = p.add_run()
                    r.add_break()
            elif t.get("children"):
                self._inline(p, t["children"], fmt, container)
            elif "raw" in t:
                self._add_text(p, t["raw"], fmt, container)
