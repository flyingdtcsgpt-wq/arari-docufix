"""한글(HWPX) → 워드(DOCX) 서식 변환 (B)

HWPX 의 글자 모양(글꼴·크기·굵게·기울임·밑줄·취소선·색·장평·자간·위/아래 첨자·음영),
문단 모양(정렬·왼쪽/오른쪽 여백·첫 줄 들여쓰기/내어쓰기·문단 위/아래 간격·줄 간격),
표(열 너비·병합·테두리·칸 배경·세로 정렬·칸 여백·행 높이·중첩 표), 그림(크기 그대로),
용지(크기·방향·여백·머리말/꼬리말 거리), 머리말·꼬리말, 쪽 번호, 다단, 구역을 워드로 옮긴다.

HWP(5.x)는 kordoc 으로 먼저 서식 그대로 HWPX 로 바꾼 뒤 변환한다.
단위: HWPUNIT = 1/7200 인치 → twip = /5, EMU = ×127, pt = /100
"""
import io
import os
import re
import zipfile

from lxml import etree


def L(el):
    """요소 이름 (이름공간 뺀)"""
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def kids(el, name=None):
    return [c for c in el if isinstance(c.tag, str) and (name is None or L(c) == name)]


def kid(el, name):
    for c in el:
        if isinstance(c.tag, str) and L(c) == name:
            return c
    return None


def find(el, name):
    """자손 중 첫 번째 (hp:switch 는 hp:case 를 우선 — default 는 2배 값)"""
    for c in el.iter():
        if not isinstance(c.tag, str):
            continue
        if L(c) == "switch":
            case = kid(c, "case")
            if case is not None:
                r = find(case, name)
                if r is not None:
                    return r
        if L(c) == name and not _inside_default(c, el):
            return c
    return None


def _inside_default(c, root):
    p = c.getparent()
    while p is not None and p is not root:
        if L(p) == "default" and kid(p.getparent(), "case") is not None:
            return True
        p = p.getparent()
    return False


def ival(el, attr, default=0):
    try:
        return int(float(el.get(attr, default)))
    except (TypeError, ValueError):
        return default


# ====================================================================== 머리(header.xml) 읽기
class Head:
    def __init__(self, root):
        self.fonts = {}           # lang -> {id: face}
        for ff in root.iter():
            if L(ff) == "fontface":
                lang = ff.get("lang", "")
                self.fonts[lang] = {f.get("id"): f.get("face") for f in kids(ff, "font")}
        self.char = {}
        self.para = {}
        self.border = {}
        for el in root.iter():
            n = L(el)
            if n == "charPr":
                self.char[el.get("id")] = self._char(el)
            elif n == "paraPr":
                self.para[el.get("id")] = self._para(el)
            elif n == "borderFill":
                self.border[el.get("id")] = self._border(el)

    def _face(self, lang, idref):
        return (self.fonts.get(lang) or {}).get(idref)

    def _char(self, el):
        fr = kid(el, "fontRef")
        ratio = kid(el, "ratio")
        sp = kid(el, "spacing")
        rel = kid(el, "relSz")
        ul = kid(el, "underline")
        so = kid(el, "strikeout")
        size = ival(el, "height", 1000) / 100 * (ival(rel, "hangul", 100) / 100 if rel is not None else 1)
        return {
            "size": size,
            "color": el.get("textColor", "#000000"),
            "shade": el.get("shadeColor", "none"),
            "bold": kid(el, "bold") is not None,
            "italic": kid(el, "italic") is not None,
            "underline": ul is not None and ul.get("type", "NONE") not in ("NONE", "") and ul.get("shape", "SOLID") != "NONE",
            "strike": so is not None and so.get("shape", "NONE") not in ("NONE", ""),
            "sup": kid(el, "supscript") is not None,
            "sub": kid(el, "subscript") is not None,
            "hangul": self._face("HANGUL", fr.get("hangul")) if fr is not None else None,
            "latin": self._face("LATIN", fr.get("latin")) if fr is not None else None,
            "ratio": ival(ratio, "hangul", 100) if ratio is not None else 100,
            "spacing": ival(sp, "hangul", 0) if sp is not None else 0,
        }

    def _para(self, el):
        al = kid(el, "align")
        m = find(el, "margin")
        ls = find(el, "lineSpacing")
        bd = kid(el, "border")

        def mv(name):
            if m is None:
                return 0
            c = kid(m, name)
            if c is None:
                return 0
            v = ival(c, "value")
            return v * 100 if c.get("unit") == "CHAR" else v     # CHAR 단위는 대략 글자 크기(10pt) 기준
        bs = kid(el, "breakSetting")
        asp = kid(el, "autoSpacing")
        return {
            "auto_eng": asp is not None and asp.get("eAsianEng") == "1",
            "auto_num": asp is not None and asp.get("eAsianNum") == "1",
            "break_word": bs is not None and bs.get("breakNonLatinWord") == "BREAK_WORD",
            "align": al.get("horizontal", "JUSTIFY") if al is not None else "JUSTIFY",
            "left": mv("left"), "right": mv("right"), "indent": mv("intent"), "prev": mv("prev"), "next": mv("next"),
            "ls_type": ls.get("type", "PERCENT") if ls is not None else "PERCENT",
            "ls_value": ival(ls, "value", 160) if ls is not None else 160,
            "border": bd.get("borderFillIDRef") if bd is not None else None,
            "keep_next": bs is not None and bs.get("keepWithNext") == "1",
            "page_break": bs is not None and bs.get("pageBreakBefore") == "1",
        }

    def _border(self, el):
        out = {}
        for side in ("left", "right", "top", "bottom"):
            b = kid(el, side + "Border")
            if b is not None:
                out[side] = (b.get("type", "NONE"), b.get("width", "0.1 mm"), b.get("color", "#000000"))
        fill = None
        for c in el.iter():
            if L(c) == "winBrush":
                fc = c.get("faceColor", "none")
                if fc and fc.lower() not in ("none", "#ffffff") and c.get("alpha", "0") in ("0", "0.0"):
                    fill = fc
        out["fill"] = fill
        return out


# ====================================================================== DOCX 저수준 도우미
def _w(tag):
    from docx.oxml.ns import qn
    return qn("w:" + tag)


def _el(tag, **attrs):
    from docx.oxml import OxmlElement
    e = OxmlElement("w:" + tag)
    for k, v in attrs.items():
        e.set(_w(k), str(v))
    return e


def _hex(c):
    c = (c or "").lstrip("#")
    return c.upper() if re.fullmatch(r"[0-9a-fA-F]{6}", c) else None


BORDER_TYPES = {"SOLID": "single", "DASH": "dashed", "DOT": "dotted", "DASH_DOT": "dotDash",
                "DASH_DOT_DOT": "dotDotDash", "LONG_DASH": "dashed", "CIRCLE": "dotted",
                "DOUBLE_SLIM": "double", "SLIM_THICK": "thinThickSmallGap", "THICK_SLIM": "thickThinSmallGap",
                "SLIM_THICK_SLIM": "thinThickThinSmallGap", "WAVE": "wave", "DOUBLE_WAVE": "doubleWave"}


def _border_xml(tag, spec):
    t, width, color = spec
    if t == "NONE":
        return _el(tag, val="nil")
    try:
        mm = float(str(width).split()[0])
    except ValueError:
        mm = 0.12
    sz = max(2, min(96, round(mm / 25.4 * 72 * 8)))        # 1/8 pt
    return _el(tag, val=BORDER_TYPES.get(t, "single"), sz=sz, space=0, color=_hex(color) or "000000")


ALIGN = {"JUSTIFY": "both", "LEFT": "left", "RIGHT": "right", "CENTER": "center",
         "DISTRIBUTE": "distribute", "DISTRIBUTE_SPACE": "distribute"}


# ====================================================================== 변환기
class Converter:
    def __init__(self, hwpx_path, font_map=None):
        import docx
        self.z = zipfile.ZipFile(hwpx_path)
        self.head = Head(etree.fromstring(self.z.read(self._part("header"))))
        self.bin = self._bin_items()
        self.font_map = font_map or {}
        self.doc = docx.Document()
        body = self.doc.element.body
        for p in list(body):
            if L(p) == "p":
                body.remove(p)
        self.footnotes = []
        self.first_section = True
        self.page = {"w": 59528, "h": 84188, "left": 8504, "right": 8504, "top": 5668, "bottom": 4252}

    def _part(self, kind):
        names = self.z.namelist()
        if kind == "header":
            return next(n for n in names if n.lower().endswith("contents/header.xml"))
        return n

    def sections(self):
        names = self.z.namelist()
        try:
            hpf = etree.fromstring(self.z.read(next(n for n in names if n.lower().endswith("content.hpf"))))
            items = {i.get("id"): i.get("href") for i in hpf.iter() if L(i) == "item"}
            order = [items[r.get("idref")] for r in hpf.iter() if L(r) == "itemref" and
                     re.search(r"section\d+\.xml$", items.get(r.get("idref"), ""))]
            if order:
                return order
        except Exception:
            pass
        return sorted((n for n in names if re.search(r"Contents/section\d+\.xml$", n)),
                      key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)))

    def _bin_items(self):
        out = {}
        try:
            hpf = etree.fromstring(self.z.read(next(n for n in self.z.namelist() if n.lower().endswith("content.hpf"))))
            for i in hpf.iter():
                if L(i) == "item" and "BinData" in (i.get("href") or ""):
                    out[i.get("id")] = i.get("href")
        except Exception:
            pass
        for n in self.z.namelist():
            if n.startswith("BinData/"):
                out.setdefault(os.path.splitext(os.path.basename(n))[0], n)
        return out

    # ---------------------------------------------------------- 전체
    def convert(self, dst):
        for k, part in enumerate(self.sections()):
            root = etree.fromstring(self.z.read(part))
            if k > 0:
                from docx.enum.section import WD_SECTION
                self.doc.add_section(WD_SECTION.NEW_PAGE)
            self.sec_done = False
            self.block(root, self.doc, top=True)
        if self.footnotes:
            p = self.doc.add_paragraph()
            p.add_run("─" * 12)
            for i, t in enumerate(self.footnotes, 1):
                r = self.doc.add_paragraph().add_run(f"{i}) {t}")
                from docx.shared import Pt
                r.font.size = Pt(9)
        tmp = dst + ".tmp.docx"
        self.doc.save(tmp)
        os.replace(tmp, dst)
        return dst

    def block(self, parent, container, top=False):
        """parent 의 hp:p 들을 container(문서·표 칸·머리말)에 넣음"""
        reuse = None
        if not top and hasattr(container, "paragraphs") and container.paragraphs and not container.paragraphs[0].text:
            reuse = container.paragraphs[0]
        for p in kids(parent, "p"):
            reuse = self.paragraph(p, container, reuse)
        if reuse is not None:           # 표 뒤에 남은 자리 문단: 워드에 꼭 필요하므로 아주 작게
            self._tiny(reuse)

    @staticmethod
    def _tiny(para):
        from docx.enum.text import WD_LINE_SPACING
        from docx.shared import Pt
        pf = para.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(1)
        rPr = para._p.get_or_add_pPr()
        mark = _el("rPr")
        mark.append(_el("sz", val=2))
        rPr.append(mark)

    # ---------------------------------------------------------- 문단
    def _inline_tables(self, p):
        """글 없이 '글자처럼' 놓인 표가 여러 개인 문단 → 그 표 목록 (나란히 놓아야 함)"""
        tbls, other = [], False
        for run in kids(p, "run"):
            for ch in run:
                n = L(ch)
                if n == "tbl":
                    pos = kid(ch, "pos")
                    if pos is not None and pos.get("treatAsChar", "1") != "1":
                        return []
                    tbls.append(ch)
                elif n == "t" and "".join(ch.itertext()).strip():
                    other = True
                elif n in ("pic", "rect", "ellipse", "container", "equation"):
                    other = True
        return tbls if len(tbls) >= 2 and not other else []

    def _side_by_side(self, tbls, container, pp, reuse):
        """표 여러 개를 테두리 없는 한 줄 표에 나란히"""
        if reuse is not None:
            reuse._p.getparent().remove(reuse._p)
        widths = [ival(kid(t, "sz"), "width", 3000) + 300 if kid(t, "sz") is not None else 3300 for t in tbls]
        try:
            w = container.add_table(1, len(tbls))
        except TypeError:
            from docx.shared import Twips
            w = container.add_table(1, len(tbls), Twips(sum(widths) / 5))
        w.autofit = False
        tblPr = w._tbl.tblPr
        tblPr.append(_el("tblW", w=round(sum(widths) / 5), type="dxa"))
        tblPr.append(_el("tblLayout", type="fixed"))
        b = _el("tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b.append(_el(side, val="nil"))
        tblPr.append(b)
        m = _el("tblCellMar")
        for side in ("top", "left", "bottom", "right"):
            m.append(_el(side, w=0, type="dxa"))
        tblPr.append(m)
        for gc, wv in zip(w._tbl.tblGrid.findall(_w("gridCol")), widths):
            gc.set(_w("w"), str(round(wv / 5)))
        for k, t in enumerate(tbls):
            cell = w.cell(0, k)
            cell._tc.get_or_add_tcPr().append(_el("tcW", w=round(widths[k] / 5), type="dxa"))
            first = cell.paragraphs[0]
            self._table(t, cell, pp)
            first._p.getparent().remove(first._p)
            self._tiny(cell.add_paragraph())
        return container.add_paragraph()

    def paragraph(self, p, container, reuse=None):
        inline = self._inline_tables(p)
        if inline:
            return self._side_by_side(inline, container, self.head.para.get(p.get("paraPrIDRef"), {}), reuse)
        pp = self.head.para.get(p.get("paraPrIDRef"), {})
        cur = reuse if reuse is not None else container.add_paragraph()
        placeholder = False
        self._ppr(cur, pp)
        max_size = [0.0]
        has_content = [False]

        def new_para():
            np_ = container.add_paragraph()
            self._ppr(np_, pp)
            return np_

        for run in kids(p, "run"):
            cp = self.head.char.get(run.get("charPrIDRef"), {})
            for ch in run:
                n = L(ch)
                if n == "t":
                    max_size[0] = max(max_size[0], cp.get("size", 10))
                    self._text(cur, ch, cp)
                    has_content[0] = True
                elif n == "secPr":
                    self._section(ch)
                elif n == "ctrl":
                    self._ctrl(ch, cur, cp)
                elif n == "tbl":
                    if has_content[0] or cur.text.strip():
                        self._fix_line(cur, pp, max_size[0])
                    else:
                        cur._p.getparent().remove(cur._p)     # 표만 있는 문단 → 빈 줄 없이 표만
                    self._table(ch, container, pp)
                    cur = new_para()
                    max_size[0] = 0
                    has_content[0] = False
                    placeholder = True
                    continue
                elif n == "pic":
                    self._picture(ch, cur)
                    has_content[0] = True
                elif n in ("rect", "ellipse", "polygon", "curve", "container", "textart"):
                    if has_content[0] or cur.text.strip():
                        self._fix_line(cur, pp, max_size[0])
                    else:
                        cur._p.getparent().remove(cur._p)
                    self._textbox(ch, container, cp)
                    cur = new_para()
                    max_size[0] = 0
                    has_content[0] = False
                    placeholder = True
                elif n == "equation":
                    script = kid(ch, "script")
                    if script is not None and script.text:
                        r = cur.add_run(script.text)
                        self._rpr(r, cp)
                        has_content[0] = True
        if not has_content[0] and not cur.text and placeholder and not cur.runs:
            return cur          # 표 뒤 자리 문단 → 다음 문단이 이어 씀
        self._fix_line(cur, pp, max_size[0] or self._para_default_size(p))
        return None

    def _para_default_size(self, p):
        for run in kids(p, "run"):
            cp = self.head.char.get(run.get("charPrIDRef"))
            if cp:
                return cp["size"]
        return 10

    def _ppr(self, para, pp):
        pf = para.paragraph_format
        from docx.shared import Twips
        pPr = para._p.get_or_add_pPr()
        if pp.get("align"):
            for old in pPr.findall(_w("jc")):
                pPr.remove(old)
            pPr.append(_el("jc", val=ALIGN.get(pp["align"], "both")))
        if pp.get("left"):
            pf.left_indent = Twips(pp["left"] / 5)
        if pp.get("right"):
            pf.right_indent = Twips(pp["right"] / 5)
        if pp.get("indent"):
            pf.first_line_indent = Twips(pp["indent"] / 5)
        pf.space_before = Twips(pp.get("prev", 0) / 5)
        pf.space_after = Twips(pp.get("next", 0) / 5)
        if pp.get("keep_next"):
            pf.keep_with_next = True
        if pp.get("page_break"):
            pf.page_break_before = True
        # 한글-영문/숫자 사이 자동 간격, 줄 바꿈 단위, 문서 격자: 한글 설정 그대로
        pPr.append(_el("snapToGrid", val=0))
        if pp.get("break_word"):
            pPr.append(_el("wordWrap", val=0))
        pPr.append(_el("autoSpaceDE", val=1 if pp.get("auto_eng") else 0))
        pPr.append(_el("autoSpaceDN", val=1 if pp.get("auto_num") else 0))
        bf = self.head.border.get(pp.get("border")) if pp.get("border") else None
        if bf:
            visible = [s for s in ("top", "left", "bottom", "right") if s in bf and bf[s][0] != "NONE"]
            if visible:
                bdr = _el("pBdr")
                for s in ("top", "left", "bottom", "right"):
                    if s in bf:
                        bdr.append(_border_xml(s, bf[s]))
                pPr.append(bdr)
            if bf.get("fill") and _hex(bf["fill"]):
                pPr.append(_el("shd", val="clear", color="auto", fill=_hex(bf["fill"])))

    def _fix_line(self, para, pp, size):
        """줄 간격: 한글 '글자 크기의 %' → 워드 '정확히 n pt' (쪽 배치가 가장 비슷)"""
        from docx.enum.text import WD_LINE_SPACING
        from docx.shared import Pt
        pf = para.paragraph_format
        t, v = pp.get("ls_type", "PERCENT"), pp.get("ls_value", 160)
        size = size or 10
        if t == "PERCENT":
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(max(size * v / 100, size * 1.05))
        elif t == "FIXED":
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(v / 100)
        elif t == "AT_LEAST":
            pf.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
            pf.line_spacing = Pt(v / 100)
        elif t == "BETWEEN_LINES":
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            pf.line_spacing = Pt(size * 1.2 + v / 100)

    # ---------------------------------------------------------- 글자
    def _text(self, para, t, cp):
        buf = [t.text or ""]

        def flush():
            s = "".join(buf)
            buf.clear()
            if s:
                self._rpr(para.add_run(s), cp)
        for c in t:
            n = L(c)
            if n == "tab":
                flush()
                r = para.add_run()
                r.add_tab()
                self._rpr(r, cp)
            elif n == "lineBreak":
                flush()
                r = para.add_run()
                r.add_break()
            elif n in ("nbSpace", "fwSpace"):
                buf.append(" " if n == "nbSpace" else "　")
            elif n == "hyphen":
                buf.append("-")
            if c.tail:
                buf.append(c.tail)
        flush()

    def _rpr(self, run, cp):
        if not cp:
            return
        from docx.shared import Pt, RGBColor
        f = run.font
        f.size = Pt(cp["size"])
        if cp["bold"]:
            f.bold = True
        if cp["italic"]:
            f.italic = True
        if cp["underline"]:
            f.underline = True
        if cp["strike"]:
            f.strike = True
        if cp["sup"]:
            f.superscript = True
        elif cp["sub"]:
            f.subscript = True
        col = _hex(cp["color"])
        if col and col != "000000":
            f.color.rgb = RGBColor.from_string(col)
        rPr = run._r.get_or_add_rPr()
        han = self.font_map.get(cp["hangul"], cp["hangul"])
        lat = self.font_map.get(cp["latin"], cp["latin"]) or han
        if han or lat:
            rf = rPr.find(_w("rFonts"))
            if rf is None:
                rf = _el("rFonts")
                rPr.insert(0, rf)
            if lat:
                rf.set(_w("ascii"), lat)
                rf.set(_w("hAnsi"), lat)
            if han:
                rf.set(_w("eastAsia"), han)
        if cp["ratio"] and cp["ratio"] != 100:
            rPr.append(_el("w", val=max(1, min(600, cp["ratio"]))))
        if cp["spacing"]:
            rPr.append(_el("spacing", val=round(cp["size"] * 20 * cp["spacing"] / 100)))
        sh = cp.get("shade")
        if sh and sh.lower() not in ("none", "#ffffff") and _hex(sh):
            rPr.append(_el("shd", val="clear", color="auto", fill=_hex(sh)))

    # ---------------------------------------------------------- 구역·용지
    def _section(self, sec):
        from docx.enum.section import WD_ORIENT
        from docx.shared import Twips
        s = self.doc.sections[-1]
        pg = kid(sec, "pagePr")
        if pg is not None:
            w, h = ival(pg, "width", 59528), ival(pg, "height", 84188)
            if pg.get("landscape") == "NARROWLY" and w < h:
                w, h = h, w
            s.page_width, s.page_height = Twips(w / 5), Twips(h / 5)
            self.page = {"w": w, "h": h}
            s.orientation = WD_ORIENT.LANDSCAPE if w > h else WD_ORIENT.PORTRAIT
            m = kid(pg, "margin")
            if m is not None:
                hd, ft = ival(m, "header"), ival(m, "footer")
                s.left_margin = Twips((ival(m, "left") + ival(m, "gutter")) / 5)
                s.right_margin = Twips(ival(m, "right") / 5)
                s.top_margin = Twips((ival(m, "top") + hd) / 5)       # 한글은 머리말 영역 아래부터 본문
                s.bottom_margin = Twips((ival(m, "bottom") + ft) / 5)
                s.header_distance = Twips(ival(m, "top") / 5)
                self.page.update(left=ival(m, "left") + ival(m, "gutter"), right=ival(m, "right"),
                                 top=ival(m, "top") + hd, bottom=ival(m, "bottom") + ft)
                s.footer_distance = Twips(ival(m, "bottom") / 5)

    def _ctrl(self, ctrl, para, cp):
        for c in ctrl:
            n = L(c)
            if n == "colPr" and ival(c, "colCount", 1) > 1:
                sectPr = self.doc.sections[-1]._sectPr
                for old in sectPr.findall(_w("cols")):
                    sectPr.remove(old)
                sectPr.append(_el("cols", num=ival(c, "colCount", 1), space=max(0, ival(c, "sameGap", 1134) // 5)))
            elif n in ("header", "footer"):
                sub = kid(c, "subList")
                if sub is None:
                    continue
                sec = self.doc.sections[-1]
                hf = sec.header if n == "header" else sec.footer
                hf.is_linked_to_previous = False
                self.block(sub, hf)
            elif n == "pageNum":
                self._page_number(c)
            elif n in ("footNote", "endNote"):
                sub = kid(c, "subList")
                text = " ".join("".join(t.text or "" for t in s.iter() if L(t) == "t") for s in kids(sub, "p")) \
                    if sub is not None else ""
                self.footnotes.append(text.strip())
                r = para.add_run(str(len(self.footnotes)) + ")")
                self._rpr(r, cp)
                r.font.superscript = True

    def _page_number(self, c):
        pos = c.get("pos", "BOTTOM_CENTER")
        if pos == "NONE":
            return
        sec = self.doc.sections[-1]
        hf = sec.header if pos.startswith("TOP") else sec.footer
        hf.is_linked_to_previous = False
        p = hf.add_paragraph()
        p.alignment = {"LEFT": 0, "CENTER": 1, "RIGHT": 2}.get(pos.split("_")[-1], 1)
        side = c.get("sideChar", "")
        if side:
            p.add_run(side + " ")
        r = p.add_run()
        for el in (_el("fldChar", fldCharType="begin"),):
            r._r.append(el)
        r2 = p.add_run()
        it = _el("instrText")
        it.text = " PAGE "
        r2._r.append(it)
        r3 = p.add_run()
        r3._r.append(_el("fldChar", fldCharType="end"))
        if side:
            p.add_run(" " + side)

    # ---------------------------------------------------------- 표
    def _table(self, tbl, container, pp):
        from docx.shared import Twips
        nr, nc = ival(tbl, "rowCnt", 1), ival(tbl, "colCnt", 1)
        cells = []
        for tr in kids(tbl, "tr"):
            for tc in kids(tr, "tc"):
                a, s, sz = kid(tc, "cellAddr"), kid(tc, "cellSpan"), kid(tc, "cellSz")
                cells.append({"r": ival(a, "rowAddr"), "c": ival(a, "colAddr"),
                              "rs": max(1, ival(s, "rowSpan", 1)), "cs": max(1, ival(s, "colSpan", 1)),
                              "w": ival(sz, "width"), "h": ival(sz, "height"), "tc": tc})
        if not cells:
            return
        nr = max(nr, max(c["r"] + c["rs"] for c in cells))
        nc = max(nc, max(c["c"] + c["cs"] for c in cells))
        widths = self._col_widths(cells, nc, ival(kid(tbl, "sz"), "width", 0) if kid(tbl, "sz") is not None else 0)
        try:
            t = container.add_table(nr, nc)
        except TypeError:           # 머리말·꼬리말은 너비가 필요
            from docx.shared import Twips
            t = container.add_table(nr, nc, Twips(sum(widths) / 5))
        t.autofit = False
        tblPr = t._tbl.tblPr
        for old in tblPr.findall(_w("tblW")):
            tblPr.remove(old)
        tblPr.append(_el("tblW", w=round(sum(widths) / 5), type="dxa"))
        tblPr.append(_el("tblLayout", type="fixed"))
        if pp.get("align") in ("CENTER", "RIGHT"):
            tblPr.append(_el("jc", val="center" if pp["align"] == "CENTER" else "right"))
        self._float(tbl, tblPr, sum(widths), container)
        im = kid(tbl, "inMargin")
        default_mar = {k: ival(im, k, 141) if im is not None else 141 for k in ("left", "right", "top", "bottom")}
        grid = t._tbl.tblGrid
        for gc, wv in zip(grid.findall(_w("gridCol")), widths):
            gc.set(_w("w"), str(round(wv / 5)))
        # 행 높이
        row_h = {}
        for c in cells:
            if c["rs"] == 1:
                row_h[c["r"]] = max(row_h.get(c["r"], 0), c["h"])
        for r, row in enumerate(t.rows):
            if row_h.get(r):
                trPr = row._tr.get_or_add_trPr()
                trPr.append(_el("trHeight", val=round(row_h[r] / 5), hRule="atLeast"))
        for c in cells:
            if c["r"] >= nr or c["c"] >= nc:
                continue
            cell = t.cell(c["r"], c["c"])
            if c["rs"] > 1 or c["cs"] > 1:
                cell = cell.merge(t.cell(min(nr - 1, c["r"] + c["rs"] - 1), min(nc - 1, c["c"] + c["cs"] - 1)))
            tc = c["tc"]
            tcPr = cell._tc.get_or_add_tcPr()
            for old in tcPr.findall(_w("tcW")):
                tcPr.remove(old)
            tcPr.insert(0, _el("tcW", w=round(sum(widths[c["c"]:c["c"] + c["cs"]]) / 5), type="dxa"))
            bf = self.head.border.get(tc.get("borderFillIDRef"))
            if bf:
                b = _el("tcBorders")
                for side in ("top", "left", "bottom", "right"):
                    if side in bf:
                        b.append(_border_xml(side, bf[side]))
                tcPr.append(b)
                if bf.get("fill") and _hex(bf["fill"]):
                    tcPr.append(_el("shd", val="clear", color="auto", fill=_hex(bf["fill"])))
            cm = kid(tc, "cellMargin") if tc.get("hasMargin") == "1" else None
            mar = {k: ival(cm, k, default_mar[k]) for k in default_mar} if cm is not None else default_mar
            m = _el("tcMar")
            for side in ("top", "left", "bottom", "right"):
                m.append(_el(side, w=round(mar[side] / 5), type="dxa"))
            tcPr.append(m)
            sub = kid(tc, "subList")
            if sub is not None:
                va = {"TOP": "top", "CENTER": "center", "BOTTOM": "bottom"}.get(sub.get("vertAlign", "TOP"), "top")
                tcPr.append(_el("vAlign", val=va))
                # 합쳐진 칸의 빈 문단 정리
                for extra in cell.paragraphs[1:]:
                    extra._p.getparent().remove(extra._p)
                self.block(sub, cell)
        return t

    def _float(self, obj, tblPr, width, container=None):
        """글자처럼 취급하지 않는(위치가 정해진) 표·글상자 → 워드 '위치 고정 표'
        (본문에 바로 있는 것만 — 표 칸·글상자 안에서는 글 흐름이 깨지므로 그대로 둠)"""
        if container is not None and container is not self.doc:
            return
        pos = kid(obj, "pos")
        if pos is None or pos.get("treatAsChar", "1") == "1":
            return
        anchor = {"PAPER": "page", "PAGE": "margin", "COLUMN": "margin", "PARA": "text"}
        ha = anchor.get(pos.get("horzRelTo", "PARA"), "text")
        va = anchor.get(pos.get("vertRelTo", "PARA"), "text")
        hx, vy = ival(pos, "horzOffset"), ival(pos, "vertOffset")
        attrs = {"horzAnchor": ha, "vertAnchor": va}
        al = pos.get("horzAlign", "LEFT")
        pg = self.page
        if al in ("RIGHT", "OUTSIDE"):
            span = pg["w"] if ha == "page" else pg["w"] - pg["left"] - pg["right"]
            attrs["tblpX"] = max(0, round((span - width - hx) / 5))
        elif al == "CENTER" and not hx:
            attrs["tblpXSpec"] = "center"
        else:
            attrs["tblpX"] = round(hx / 5)
        val = pos.get("vertAlign", "TOP")
        if val == "BOTTOM" and not vy:
            attrs["tblpYSpec"] = "bottom"
        elif val == "CENTER" and not vy:
            attrs["tblpYSpec"] = "center"
        else:
            attrs["tblpY"] = round(vy / 5)
        om = kid(obj, "outMargin")
        if om is not None:
            for k, side in (("leftFromText", "left"), ("rightFromText", "right"), ("topFromText", "top"),
                            ("bottomFromText", "bottom")):
                attrs[k] = round(ival(om, side) / 5)
        el = _el("tblpPr", **attrs)
        tblPr.insert(0, el)
        tblPr.append(_el("tblOverlap", val="never"))

    @staticmethod
    def _col_widths(cells, nc, total):
        w = [None] * nc
        for c in cells:
            if c["cs"] == 1 and c["c"] < nc and c["w"]:
                w[c["c"]] = c["w"] if w[c["c"]] is None else min(w[c["c"]], c["w"])
        for _ in range(3):
            for c in cells:
                if c["cs"] > 1 and c["w"]:
                    span = range(c["c"], min(nc, c["c"] + c["cs"]))
                    unknown = [i for i in span if w[i] is None]
                    if unknown:
                        rest = c["w"] - sum(w[i] for i in span if w[i] is not None)
                        for i in unknown:
                            w[i] = max(300, rest / len(unknown))
        known = [x for x in w if x]
        fill = (total - sum(known)) / max(1, w.count(None)) if total and w.count(None) else (sum(known) / len(known) if known else 5000)
        return [x if x else max(300, fill) for x in w]

    # ---------------------------------------------------------- 그림·글상자
    def _picture(self, pic, para):
        from docx.shared import Emu
        img = next((c for c in pic.iter() if L(c) == "img"), None)
        if img is None:
            return
        ref = img.get("binaryItemIDRef")
        name = self.bin.get(ref)
        if not name:
            return
        try:
            data = self.z.read(name)
        except KeyError:
            return
        sz = kid(pic, "curSz") or kid(pic, "sz")
        w, h = (ival(sz, "width"), ival(sz, "height")) if sz is not None else (0, 0)
        if not w or not h:
            org = kid(pic, "orgSz")
            w, h = (ival(org, "width"), ival(org, "height")) if org is not None else (0, 0)
        data = _to_supported(data, name)
        if data is None:
            return
        r = para.add_run()
        try:
            if w and h:
                r.add_picture(io.BytesIO(data), width=Emu(w * 127), height=Emu(h * 127))
            else:
                r.add_picture(io.BytesIO(data))
        except Exception:
            pass

    def _textbox(self, shape, container, cp):
        """글상자(글이 든 도형) → 테두리 있는 한 칸 표 (위치가 정해진 상자는 위치 고정)"""
        dts = [dt for dt in shape.iter() if L(dt) == "drawText" and kid(dt, "subList") is not None]
        if not dts:
            for c in shape.iter():
                if L(c) == "pic" and c is not shape:
                    self._picture(c, container.add_paragraph())
            return
        sz = kid(shape, "sz") or kid(shape, "curSz")
        width = ival(sz, "width", 20000) if sz is not None else 20000
        try:
            t = container.add_table(1, 1)
        except TypeError:
            from docx.shared import Twips
            t = container.add_table(1, 1, Twips(width / 5))
        t.autofit = False
        tblPr = t._tbl.tblPr
        tblPr.append(_el("tblW", w=round(width / 5), type="dxa"))
        tblPr.append(_el("tblLayout", type="fixed"))
        t._tbl.tblGrid.findall(_w("gridCol"))[0].set(_w("w"), str(round(width / 5)))
        self._float(shape, tblPr, width, container)
        cell = t.cell(0, 0)
        tcPr = cell._tc.get_or_add_tcPr()
        tcPr.append(_el("tcW", w=round(width / 5), type="dxa"))
        ln = kid(shape, "lineShape")
        style = (ln.get("style", "SOLID") if ln is not None else "SOLID").upper()
        mm = ival(ln, "width", 33) / 7200 * 25.4 if ln is not None else 0.12
        spec = ("NONE" if style == "NONE" else style, f"{mm:.2f} mm", ln.get("color", "#000000") if ln is not None else "#000000")
        b = _el("tcBorders")
        for side in ("top", "left", "bottom", "right"):
            b.append(_border_xml(side, spec))
        tcPr.append(b)
        fill = next((c.get("faceColor") for c in shape.iter() if L(c) == "winBrush"), None)
        if fill and _hex(fill) and fill.upper() != "#FFFFFF":
            tcPr.append(_el("shd", val="clear", color="auto", fill=_hex(fill)))
        h = ival(sz, "height", 0) if sz is not None else 0
        if h:
            t.rows[0]._tr.get_or_add_trPr().append(_el("trHeight", val=round(h / 5), hRule="atLeast"))
        for dt in dts:
            sub = kid(dt, "subList")
            va = {"TOP": "top", "CENTER": "center", "BOTTOM": "bottom"}.get(sub.get("vertAlign", "TOP"), "top")
            tcPr.append(_el("vAlign", val=va))
            tm = kid(dt, "textMargin")
            if tm is not None:
                m = _el("tcMar")
                for side in ("top", "left", "bottom", "right"):
                    m.append(_el(side, w=round(ival(tm, side, 283) / 5), type="dxa"))
                tcPr.append(m)
            self.block(sub, cell)


def _to_supported(data, name):
    """워드가 못 넣는 그림(BMP 일부·WMF 등)은 PNG 로"""
    ext = os.path.splitext(name)[1].lower()
    if ext in (".png", ".jpg", ".jpeg", ".gif"):
        return data
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(data))
        buf = io.BytesIO()
        im.save(buf, "PNG")
        return buf.getvalue()
    except Exception:
        return None


def convert_file(src, dst, workdir, font_map=None):
    """HWPX/HWP → DOCX (서식 변환)"""
    ext = os.path.splitext(src)[1].lower()
    if ext == ".hwp":
        from . import engine
        tmp = os.path.join(workdir, "for_docx.hwpx")
        engine.to_hwpx(src, tmp)
        src = tmp
    return Converter(src, font_map).convert(dst)
