"""형식별 열기·저장 (원본 서식 유지)

- HWP·HWPX : kordoc 서식 보존 Markdown → patch
- DOCX     : python-docx (문단·표 칸 글만 바꾸고 글자 서식 조각(run)은 최대한 유지)
- PPTX     : python-pptx (슬라이드 글상자·표·발표자 노트)
- XLSX     : 셀 값만 XML 에서 직접 고침 → 차트·그림·서식·조건부 서식 그대로
"""
import copy
import os
import re
import shutil
import tempfile
import zipfile

from . import engine
from .model import Block, Cell, blocks_to_md, md_to_blocks, rewrite_runs

HWP_EXT = {".hwp", ".hwpx"}
DOCX_EXT = {".docx", ".docm"}
PPTX_EXT = {".pptx", ".pptm"}
XLSX_EXT = {".xlsx", ".xlsm"}
PDF_EXT = {".pdf"}
VIEW_ONLY_EXT = {".hml", ".hwpml", ".odt", ".xls", ".doc", ".ppt"}
ALL_EXT = HWP_EXT | DOCX_EXT | PPTX_EXT | XLSX_EXT | PDF_EXT | VIEW_ONLY_EXT


def ext_of(p):
    return os.path.splitext(p)[1].lower()


def safe_write(dst, writer):
    """임시 파일에 쓰고 바꿔치기 (중간에 꺼져도 원본 보존)"""
    tmp = dst + ".tmp" + ext_of(dst)
    writer(tmp)
    os.replace(tmp, dst)
    return dst


# ====================================================================== HWP · HWPX
class HwpDoc:
    kind = "hwp"

    def __init__(self, path, password=None):
        self.path = path
        self.work = tempfile.mkdtemp(prefix="docufix_")
        self.password = password
        self.md = engine.extract_edit_md(path, self.work, password)
        self.blocks = md_to_blocks(self.md)
        self.img_dir = os.path.join(self.work, "newimg")

    def save(self, dst):
        """→ (실제 저장 경로, 안내 메시지 목록)"""
        md_path = os.path.join(self.work, "edited.md")
        with open(md_path, "w", encoding="utf-8") as f:
            f.write(blocks_to_md(self.blocks))
        same = os.path.abspath(dst) == os.path.abspath(self.path)
        out = os.path.join(self.work, "out" + ext_of(dst)) if same or ext_of(dst) != ext_of(self.path) else dst
        if ext_of(dst) != ext_of(self.path):
            # HWP → HWPX 로 저장: 먼저 서식 그대로 HWPX 로 바꾼 뒤 그 위에 반영
            base = os.path.join(self.work, "base.hwpx")
            engine.to_hwpx(self.path, base)
            src = base
        else:
            src = self.path
        res = engine.patch(src, md_path, out, self.img_dir if os.path.isdir(self.img_dir) else None)
        notes = []
        skipped = res.get("skipped") or []
        if skipped:
            notes.append(f"{len(skipped)}곳은 원래 서식으로 반영할 수 없어 건너뛰었습니다:")
            for s in skipped[:12]:
                notes.append("  · " + (s.get("reason") or s.get("message") or str(s))[:160] if isinstance(s, dict) else "  · " + str(s)[:160])
        final = out
        if res.get("rewrite"):
            notes.append("문단 추가·삭제를 모두 반영한 HWPX 대체본도 함께 저장했습니다.")
            rw_dst = os.path.splitext(dst)[0] + "_전체반영.hwpx"
            shutil.copyfile(res["rewrite"], rw_dst)
            notes.append("  → " + rw_dst)
        if out != dst:
            shutil.copyfile(out, dst + ".tmp")
            os.replace(dst + ".tmp", dst)
            final = dst
        return final, notes, res.get("applied", 0)

    def replace_image(self, block, new_file):
        os.makedirs(self.img_dir, exist_ok=True)
        name = f"new_{len(os.listdir(self.img_dir)) + 1}{os.path.splitext(new_file)[1].lower()}"
        shutil.copyfile(new_file, os.path.join(self.img_dir, name))
        block.image_path = name
        block.note = "그림 바꿈: " + os.path.basename(new_file)

    def close(self):
        shutil.rmtree(self.work, ignore_errors=True)


# ====================================================================== DOCX
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _w_texts(el):
    """요소 안의 글 조각(w:t) 목록 — 하이퍼링크 안 글도 포함, 그림·필드 결과는 그대로"""
    return [t for t in el.iter(W + "t")]


def _set_texts(t_nodes, new_text):
    parts = rewrite_runs([t.text or "" for t in t_nodes], new_text)
    for t, s in zip(t_nodes, parts):
        t.text = s
        if s != s.strip():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _para_text(p_el):
    return "".join(t.text or "" for t in _w_texts(p_el))


def _set_para(p_el, text):
    ts = _w_texts(p_el)
    if ts:
        _set_texts(ts, text)
    elif text:
        r = p_el.makeelement(W + "r", {})
        t = r.makeelement(W + "t", {})
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r.append(t)
        p_el.append(r)


def _set_cell_text(tc, text):
    paras = [p for p in tc if p.tag == W + "p"]
    lines = text.split("\n")
    while len(paras) < len(lines):          # 줄이 늘면 마지막 문단을 본떠 추가
        clone = copy.deepcopy(paras[-1])
        paras[-1].addnext(clone)
        paras.append(clone)
    for p, ln in zip(paras, lines):
        _set_para(p, ln)
    for p in paras[len(lines):]:            # 줄이 줄면 남는 문단 삭제
        tc.remove(p)


def _cell_text(tc):
    return "\n".join(_para_text(p) for p in tc if p.tag == W + "p")


def _docx_grid(tbl):
    """w:tbl → 병합을 펼친 격자 [[Cell]] (cell.ref = w:tc)"""
    grid, vmerge_owner = [], {}
    for tr in tbl.iter(W + "tr"):
        if tr.getparent() is not tbl:
            continue
        row, c = [], 0
        for tc in tr:
            if tc.tag != W + "tc":
                continue
            pr = tc.find(W + "tcPr")
            span = 1
            vm = None
            if pr is not None:
                gs = pr.find(W + "gridSpan")
                if gs is not None:
                    span = int(gs.get(W + "val", 1))
                v = pr.find(W + "vMerge")
                if v is not None:
                    vm = v.get(W + "val", "continue")
            if vm == "continue" and c in vmerge_owner:
                owner = vmerge_owner[c]
                owner.rs += 1
                row.append(Cell(covered=True))
            else:
                cell = Cell(_cell_text(tc), 1, span, ref=tc)
                row.append(cell)
                if vm == "restart":
                    vmerge_owner[c] = cell
                else:
                    vmerge_owner.pop(c, None)
            for _ in range(span - 1):
                row.append(Cell(covered=True))
            c += span
        grid.append(row)
    w = max((len(r) for r in grid), default=0)
    for r in grid:
        r += [Cell(covered=True) for _ in range(w - len(r))]
    return grid


class DocxDoc:
    kind = "docx"

    def __init__(self, path):
        import docx
        self.path = path
        self.doc = docx.Document(path)
        self.blocks = []
        body = self.doc.element.body
        for el in body:
            if el.tag == W + "p":
                has_pic = any(True for _ in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
                text = _para_text(el)
                style = el.find(f"{W}pPr/{W}pStyle")
                sname = style.get(W + "val") if style is not None else ""
                lvl = re.search(r"(?:Heading|제목)\s*(\d)", sname or "", re.I)
                if has_pic and not text.strip():
                    b = Block("image", text="(그림)", ref=el, editable=False)
                    b.image_path_abs = self._extract_pic(el)
                    self.blocks.append(b)
                    continue
                b = Block("heading" if lvl else "para", text=text, level=int(lvl.group(1)) if lvl else 0, ref=el)
                self.blocks.append(b)
            elif el.tag == W + "tbl":
                self.blocks.append(Block("table", rows=_docx_grid(el), ref=el))
            elif el.tag == W + "sdt":
                self.blocks.append(Block("label", text="(내용 컨트롤 — 그대로 둠)", ref=el, editable=False))
        for b in self.blocks:
            b.snapshot()

    def _extract_pic(self, el):
        try:
            blip = next(el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"))
            rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
            part = self.doc.part.related_parts[rid]
            if not hasattr(self, "_tmp"):
                self._tmp = tempfile.mkdtemp(prefix="docufix_img_")
            p = os.path.join(self._tmp, f"{rid}{os.path.splitext(part.partname)[1]}")
            with open(p, "wb") as f:
                f.write(part.blob)
            return p
        except Exception:
            return None

    def save(self, dst):
        for i, b in enumerate(self.blocks):
            if b.new and not b.deleted:
                src = b.clone_of.ref if b.clone_of is not None else None
                if src is None or src.tag != W + "p":
                    continue
                el = copy.deepcopy(src)
                for d in list(el.iter(W + "drawing")):
                    d.getparent().remove(d)
                ts = _w_texts(el)
                if ts:      # 새 문단은 견본 문단 첫 글자 서식 하나로
                    ts[0].text = b.text
                    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    for t in ts[1:]:
                        t.text = ""
                else:
                    _set_para(el, b.text)
                prev = next((x.ref for x in reversed(self.blocks[:i]) if x.ref is not None and not x.new), None)
                (prev.addnext(el) if prev is not None else self.doc.element.body.insert(0, el))
                b.ref = el
                b.new = False
            elif b.deleted and b.ref is not None and not b.new:
                b.ref.getparent().remove(b.ref)
                b.ref = None
            elif b.changed() and b.ref is not None:
                if b.kind in ("para", "heading"):
                    _set_para(b.ref, b.text)
                elif b.kind == "table":
                    self._save_table(b)
        safe_write(dst, self.doc.save)
        for b in self.blocks:
            b.snapshot()
        self.blocks = [b for b in self.blocks if not b.deleted]
        return dst, [], None

    def _save_table(self, b):
        tbl = b.ref
        trs = [tr for tr in tbl if tr.tag == W + "tr"]
        while len(b.rows) > len(trs):        # 행 추가: 마지막 행 복제
            clone = copy.deepcopy(trs[-1])
            trs[-1].addnext(clone)
            trs.append(clone)
            grid_row = _docx_grid_row(clone)
            target = b.rows[len(trs) - 1]
            for cell, tc in zip([c for c in target if not c.covered], grid_row):
                cell.ref = tc
        for row in b.rows:
            for cell in row:
                if not cell.covered and cell.ref is not None and _cell_text(cell.ref) != cell.text:
                    _set_cell_text(cell.ref, cell.text)


def _docx_grid_row(tr):
    return [tc for tc in tr if tc.tag == W + "tc"]


# ====================================================================== PPTX
class PptxDoc:
    kind = "pptx"

    def __init__(self, path):
        import pptx
        self.path = path
        self.prs = pptx.Presentation(path)
        self.blocks = []
        for n, slide in enumerate(self.prs.slides, 1):
            title = ""
            try:
                if slide.shapes.title is not None:
                    title = slide.shapes.title.text_frame.text
            except Exception:
                pass
            self.blocks.append(Block("label", text=f"슬라이드 {n}" + (f" — {title}" if title else ""),
                                     editable=False, level=1))
            for sh in self._shapes(slide.shapes):
                if sh.has_text_frame:
                    paras = sh.text_frame.paragraphs
                    text = "\n".join("".join(r.text for r in p.runs) for p in paras)
                    if text.strip() or len(paras) > 1:
                        self.blocks.append(Block("para", text=text, ref=("tf", sh.text_frame)))
                elif getattr(sh, "has_table", False) and sh.has_table:
                    self.blocks.append(Block("table", rows=self._grid(sh.table), ref=("table", sh.table)))
            if slide.has_notes_slide:
                tf = slide.notes_slide.notes_text_frame
                if tf is not None and tf.text.strip():
                    self.blocks.append(Block("para", text=tf.text, ref=("tf", tf), note="발표자 노트"))
        for b in self.blocks:
            b.snapshot()

    def _shapes(self, shapes):
        items = []
        for sh in shapes:
            if sh.shape_type == 6:      # 그룹
                items += self._shapes(sh.shapes)
            else:
                items.append(sh)
        return sorted(items, key=lambda s: ((s.top or 0) // 20000, s.left or 0))

    @staticmethod
    def _grid(table):
        grid = []
        for r, row in enumerate(table.rows):
            line = []
            for c, cell in enumerate(row.cells):
                if cell.is_spanned:
                    line.append(Cell(covered=True))
                else:
                    line.append(Cell(cell.text_frame.text, cell.span_height if cell.is_merge_origin else 1,
                                     cell.span_width if cell.is_merge_origin else 1, ref=cell))
            grid.append(line)
        return grid

    @staticmethod
    def _set_tf(tf, text):
        paras = list(tf.paragraphs)
        lines = text.split("\n")
        while len(paras) < len(lines):
            el = copy.deepcopy(paras[-1]._p)
            paras[-1]._p.addnext(el)
            paras = list(tf.paragraphs)
        for p, ln in zip(paras, lines):
            runs = p.runs
            if runs:
                parts = rewrite_runs([r.text for r in runs], ln)
                for r, s in zip(runs, parts):
                    r.text = s
            elif ln:
                p.add_run().text = ln
        for p in paras[len(lines):]:
            p._p.getparent().remove(p._p)

    def save(self, dst):
        for b in self.blocks:
            if not b.changed() or b.ref is None:
                continue
            kind, obj = b.ref
            if kind == "tf":
                self._set_tf(obj, b.text)
            elif kind == "table":
                for row in b.rows:
                    for cell in row:
                        if not cell.covered and cell.ref is not None and cell.ref.text_frame.text != cell.text:
                            self._set_tf(cell.ref.text_frame, cell.text)
        safe_write(dst, self.prs.save)
        for b in self.blocks:
            b.snapshot()
        return dst, [], None


# ====================================================================== XLSX (셀 값만 XML 에서 고침)
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"


def col_letter(c):
    s = ""
    c += 1
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def _ref_rc(ref):
    m = re.match(r"([A-Z]+)(\d+)", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return int(m.group(2)) - 1, col - 1


_NUM = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$")


class XlsxDoc:
    kind = "xlsx"
    MAX_ROWS, MAX_COLS = 20000, 300

    def __init__(self, path):
        import openpyxl
        self.path = path
        wb_f = openpyxl.load_workbook(path, data_only=False)
        wb_v = openpyxl.load_workbook(path, data_only=True)
        self.sheets = []        # [{name, cells:{(r,c):(표시값, 원문)}, merges:[(r0,c0,r1,c1)], rows, cols, truncated}]
        for ws in wb_f.worksheets:
            wv = wb_v[ws.title]
            rows = min(ws.max_row, self.MAX_ROWS)
            cols = min(ws.max_column, self.MAX_COLS)
            cells = {}
            for row in ws.iter_rows(min_row=1, max_row=rows, max_col=cols):
                for c in row:
                    if c.value is None:
                        continue
                    raw = c.value
                    shown = wv.cell(c.row, c.column).value
                    if isinstance(raw, str) and raw.startswith("="):
                        disp = "" if shown is None else _fmt(shown)
                        cells[(c.row - 1, c.column - 1)] = (disp or raw, raw)
                    else:
                        cells[(c.row - 1, c.column - 1)] = (_fmt(raw), _fmt(raw))
            merges = [(m.min_row - 1, m.min_col - 1, m.max_row - 1, m.max_col - 1) for m in ws.merged_cells.ranges]
            self.sheets.append({"name": ws.title, "cells": cells, "merges": merges, "rows": max(rows, 1),
                                "cols": max(cols, 1), "truncated": ws.max_row > rows or ws.max_column > cols})
        self.edits = {}         # (시트 이름, r, c) -> 새 값(문자열; '=' 로 시작하면 수식)

    def set(self, sheet, r, c, value):
        cur = self.sheets_by_name()[sheet]["cells"].get((r, c), ("", ""))[1]
        if value == cur:
            self.edits.pop((sheet, r, c), None)
        else:
            self.edits[(sheet, r, c)] = value

    def sheets_by_name(self):
        return {s["name"]: s for s in self.sheets}

    def save(self, dst):
        from lxml import etree
        if not self.edits:
            if os.path.abspath(dst) != os.path.abspath(self.path):
                shutil.copyfile(self.path, dst)
            return dst, [], None
        zin = zipfile.ZipFile(self.path)
        wb = etree.fromstring(zin.read("xl/workbook.xml"))
        rels = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_target = {r.get("Id"): r.get("Target") for r in rels}
        name_part = {}
        for s in wb.iter(f"{{{NS_MAIN}}}sheet"):
            t = rid_target[s.get(f"{{{NS_R}}}id")].lstrip("/")
            name_part[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
        by_part = {}
        for (sheet, r, c), v in self.edits.items():
            by_part.setdefault(name_part[sheet], {})[(r, c)] = v
        any_formula = any(str(v).startswith("=") for v in self.edits.values())
        notes = []
        out_parts = {}
        for part, edits in by_part.items():
            root = etree.fromstring(zin.read(part))
            sd = root.find(f"{{{NS_MAIN}}}sheetData")
            for (r, c), v in edits.items():
                skip = self._set_cell(sd, r, c, v)
                if skip:
                    notes.append(skip)
            out_parts[part] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if any_formula:
            calc = wb.find(f"{{{NS_MAIN}}}calcPr")
            if calc is None:
                calc = etree.SubElement(wb, f"{{{NS_MAIN}}}calcPr")
            calc.set("fullCalcOnLoad", "1")      # 엑셀이 열 때 수식 다시 계산
            out_parts["xl/workbook.xml"] = etree.tostring(wb, xml_declaration=True, encoding="UTF-8", standalone=True)
        drop = {"xl/calcChain.xml"} if any_formula else set()

        def write(tmp):
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    if info.filename in drop:
                        continue
                    data = out_parts.get(info.filename)
                    if data is None:
                        data = zin.read(info.filename)
                        if drop and info.filename == "[Content_Types].xml":
                            data = re.sub(rb'<Override[^>]*PartName="/xl/calcChain.xml"[^>]*/>', b"", data)
                        if drop and info.filename == "xl/_rels/workbook.xml.rels":
                            data = re.sub(rb'<Relationship[^>]*Target="[^"]*calcChain.xml"[^>]*/>', b"", data)
                    zout.writestr(info, data)
        safe_write(dst, write)
        zin.close()
        # 저장된 값으로 표시 갱신
        for (sheet, r, c), v in self.edits.items():
            self.sheets_by_name()[sheet]["cells"][(r, c)] = (v, v)
        self.edits.clear()
        if any_formula:
            notes.append("수식을 고쳐서, 엑셀로 열면 결과가 다시 계산됩니다.")
        return dst, notes, None

    @staticmethod
    def _set_cell(sd, r, c, v):
        from lxml import etree
        M = f"{{{NS_MAIN}}}"
        ref = f"{col_letter(c)}{r + 1}"
        row = None
        for rw in sd.findall(M + "row"):
            n = int(rw.get("r"))
            if n == r + 1:
                row = rw
                break
            if n > r + 1:
                row = etree.Element(M + "row", r=str(r + 1))
                rw.addprevious(row)
                break
        if row is None:
            row = etree.SubElement(sd, M + "row", r=str(r + 1))
        cell = None
        for ce in row.findall(M + "c"):
            rr, cc = _ref_rc(ce.get("r"))
            if cc == c:
                cell = ce
                break
            if cc > c:
                cell = etree.Element(M + "c", r=ref)
                ce.addprevious(cell)
                break
        if cell is None:
            cell = etree.SubElement(row, M + "c", r=ref)
        f = cell.find(M + "f")
        if f is not None and f.get("t") == "shared" and f.get("ref"):
            return f"{ref}: 여러 칸이 함께 쓰는 수식의 기준 칸이라 바꾸지 않았습니다"
        for ch in list(cell):
            if ch.tag in (M + "f", M + "v", M + "is"):
                cell.remove(ch)
        cell.attrib.pop("t", None)
        v = "" if v is None else str(v)
        if v.startswith("="):
            fe = etree.SubElement(cell, M + "f")
            fe.text = v[1:]
        elif v == "":
            pass
        elif _NUM.match(v.replace(",", "")) and not (v.startswith("0") and len(v) > 1 and not v.startswith("0.")):
            etree.SubElement(cell, M + "v").text = v.replace(",", "")
        else:
            cell.set("t", "inlineStr")
            is_ = etree.SubElement(cell, M + "is")
            t = etree.SubElement(is_, M + "t")
            t.text = v
            if v != v.strip():
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        return None


def _fmt(v):
    import datetime
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d %H:%M" if (v.hour or v.minute) else "%Y-%m-%d")
    if isinstance(v, datetime.date):
        return v.strftime("%Y-%m-%d")
    return str(v)


# ====================================================================== 열기
def open_doc(path, password=None):
    e = ext_of(path)
    if e in HWP_EXT:
        return HwpDoc(path, password)
    if e in DOCX_EXT:
        return DocxDoc(path)
    if e in PPTX_EXT:
        return PptxDoc(path)
    if e in XLSX_EXT:
        return XlsxDoc(path)
    return None
