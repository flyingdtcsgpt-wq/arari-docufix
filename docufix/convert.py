"""변환

- 워드(A): kordoc 이 읽은 구조(제목·문단·표·그림)로 DOCX 를 새로 만든다 — 내용 중심
- PDF    : HWP·HWPX 는 렌더 SVG 를 벡터 PDF 로 (글자 선택 가능). 그 밖은 내용 HTML 을 PDF 로
- HWPX   : HWP → 서식 그대로 (kordoc), 그 밖 → 읽은 내용으로
- 설치된 프로그램 이용 (Windows): 한/글(HWP·HWPX → DOCX·PDF), MS 오피스(DOCX·XLSX·PPTX → PDF, PDF → DOCX)
"""
import base64
import io
import os
import sys
import tempfile

from . import engine


# ====================================================================== 워드 (A: 내용 변환)
def blocks_to_docx(parsed: dict, dst, title=None):
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.0)
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    normal = d.styles["Normal"]
    normal.font.name = "맑은 고딕"
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
    for lv in range(1, 7):
        try:
            st = d.styles[f"Heading {lv}"]
            st.font.name = "맑은 고딕"
            st.element.rPr.rFonts.set(qn("w:eastAsia"), "맑은 고딕")
            st.font.color.rgb = RGBColor(0, 0, 0)
        except KeyError:
            pass
    images = {im.get("filename"): im for im in parsed.get("images") or []}
    usable = sec.page_width - sec.left_margin - sec.right_margin

    def add_text(p, text, style=None):
        r = p.add_run(text)
        st = style or {}
        if st.get("bold"):
            r.bold = True
        if st.get("italic"):
            r.italic = True
        if st.get("fontSize"):
            try:
                r.font.size = Pt(float(st["fontSize"]))
            except Exception:
                pass
        return r

    def add_image(name, container=None):
        im = images.get(name)
        if not im or not im.get("data"):
            return False
        try:
            data = base64.b64decode(im["data"])
            from PIL import Image
            pil = Image.open(io.BytesIO(data))
            w_px = pil.width
            buf = io.BytesIO()
            (pil.convert("RGBA") if pil.mode in ("P", "LA") else pil).save(buf, "PNG")
            buf.seek(0)
            width = min(usable, Cm(w_px / 96 * 2.54)) if w_px else usable
            (container or d).add_picture(buf, width=width) if container is None else \
                container.add_run().add_picture(buf, width=width)
            return True
        except Exception:
            return False

    def add_table(tb):
        cells = tb.get("cells") or []
        nr, nc = tb.get("rows") or len(cells), tb.get("cols") or max((sum(c.get("colSpan", 1) for c in r) for r in cells), default=0)
        if not nr or not nc:
            return
        t = d.add_table(rows=nr, cols=nc)
        t.style = "Table Grid"
        occupied = set()
        full_grid = all(len(r) == nc for r in cells)   # kordoc: 가려진 칸도 빈 칸으로 들어 있는 격자
        for r, row in enumerate(cells):
            c = 0
            for k, cell in enumerate(row):
                if full_grid:
                    c = k
                    if (r, c) in occupied:
                        continue
                else:
                    while (r, c) in occupied:
                        c += 1
                if c >= nc or r >= nr:
                    break
                rs, cs = max(1, cell.get("rowSpan", 1)), max(1, cell.get("colSpan", 1))
                r2, c2 = min(nr - 1, r + rs - 1), min(nc - 1, c + cs - 1)
                target = t.cell(r, c)
                if (r2, c2) != (r, c):
                    target = target.merge(t.cell(r2, c2))
                for rr in range(r, r2 + 1):
                    for cc in range(c, c2 + 1):
                        occupied.add((rr, cc))
                lines = (cell.get("text") or "").split("\n")
                target.paragraphs[0].text = ""
                for k, ln in enumerate(lines):
                    p = target.paragraphs[0] if k == 0 else target.add_paragraph()
                    run = p.add_run(ln)
                    if cell.get("isHeader"):
                        run.bold = True
                if cell.get("isHeader"):
                    _shade(target, "E7ECF5")
                c = c2 + 1
                if full_grid:
                    continue
        d.add_paragraph()

    for b in parsed.get("blocks") or []:
        t = b.get("type")
        text = b.get("text") or ""
        if t == "heading":
            d.add_heading(text, min(max(1, int(b.get("level") or 1)), 6))
        elif t == "paragraph":
            p = d.add_paragraph()
            add_text(p, text, b.get("style"))
            if b.get("indent"):
                try:
                    p.paragraph_format.left_indent = Pt(float(b["indent"]) / 100)
                except Exception:
                    pass
            if (b.get("style") or {}).get("align") == "center":
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif t == "table" and b.get("table"):
            add_table(b["table"])
        elif t == "image":
            if not add_image(text):
                d.add_paragraph(f"[그림: {text}]")
        elif t == "list":
            for it in b.get("items") or []:
                d.add_paragraph(it.get("text", "") if isinstance(it, dict) else str(it), style="List Bullet")
        elif t in ("separator", "page_break", "pageBreak"):
            d.add_page_break()
        elif text:
            d.add_paragraph(text)
    if title:
        d.core_properties.title = title
    tmp = dst + ".tmp.docx"
    d.save(tmp)
    os.replace(tmp, dst)
    return dst


def _shade(cell, hex_fill):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hex_fill)
    tcPr.append(sh)


def to_docx(src, dst, workdir):
    parsed = engine.parse_json(src, workdir)
    if not parsed.get("success", True):
        raise RuntimeError(parsed.get("error") or "읽을 수 없습니다")
    return blocks_to_docx(parsed, dst, os.path.splitext(os.path.basename(src))[0])


# ====================================================================== PDF
def svgs_to_pdf(svg_files, dst):
    """kordoc 렌더 SVG → 벡터 PDF (글꼴은 시스템 글꼴로)"""
    from PySide6.QtCore import QByteArray, QMarginsF, QRectF, QSizeF
    from PySide6.QtGui import QPageLayout, QPageSize, QPainter, QPdfWriter
    from PySide6.QtSvg import QSvgRenderer
    tmp = dst + ".tmp.pdf"
    writer = QPdfWriter(tmp)
    writer.setResolution(72)
    painter = None
    for i, f in enumerate(svg_files):
        with open(f, "rb") as fh:
            r = QSvgRenderer(QByteArray(fh.read()))
        vb = r.viewBoxF()
        size = QPageSize(QSizeF(vb.width(), vb.height()), QPageSize.Point, "", QPageSize.ExactMatch)
        writer.setPageLayout(QPageLayout(size, QPageLayout.Portrait, QMarginsF(0, 0, 0, 0)))
        if painter is None:
            painter = QPainter(writer)
        elif not writer.newPage():
            break
        r.render(painter, QRectF(0, 0, vb.width(), vb.height()))
    if painter:
        painter.end()
    os.replace(tmp, dst)
    return dst


def html_to_pdf(html, dst):
    from PySide6.QtCore import QMarginsF
    from PySide6.QtGui import QPageLayout, QPageSize, QPdfWriter, QTextDocument
    writer = QPdfWriter(dst)
    writer.setPageLayout(QPageLayout(QPageSize(QPageSize.A4), QPageLayout.Portrait, QMarginsF(18, 18, 18, 18)))
    doc = QTextDocument()
    doc.setHtml(html)
    doc.print_(writer)
    return dst


def md_to_html(md):
    import markdown
    body = markdown.markdown(md, extensions=["tables", "sane_lists"])
    return ("<html><head><meta charset='utf-8'><style>"
            "body{font-family:'Malgun Gothic','Pretendard','Noto Sans KR',sans-serif;font-size:11pt;line-height:1.6}"
            "table{border-collapse:collapse;margin:8px 0} td,th{border:1px solid #888;padding:4px 8px}"
            "th{background:#e7ecf5} h1{font-size:18pt} h2{font-size:15pt} h3{font-size:13pt} img{max-width:100%}"
            "</style></head><body>" + body + "</body></html>")


def to_pdf(src, dst, workdir):
    ext = os.path.splitext(src)[1].lower()
    if ext in (".hwp", ".hwpx"):
        svgs = engine.render_svg(src, os.path.join(workdir, "pdf_svg"))
        if svgs:
            return svgs_to_pdf(svgs, dst)
    md = engine.to_markdown(src, workdir)
    return html_to_pdf(md_to_html(md), dst)


# ====================================================================== 설치된 프로그램 이용 (Windows)
def has_hancom():
    if sys.platform != "win32":
        return False
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"HWPFrame.HwpObject")
        return True
    except Exception:
        return False


def has_office(app):
    if sys.platform != "win32":
        return False
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, {"word": "Word.Application", "excel": "Excel.Application",
                                                  "powerpoint": "PowerPoint.Application"}[app])
        return True
    except Exception:
        return False


def hancom_convert(src, dst, fmt):
    """한/글로 열어 다른 형식으로 저장. fmt: DOCX | PDF | HWPX | HWP
    (한/글 보안 창이 뜨면 '모두 허용'을 누르세요)"""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    hwp = None
    try:
        hwp = win32com.client.DispatchEx("HWPFrame.HwpObject")
        try:
            hwp.XHwpWindows.Item(0).Visible = False
        except Exception:
            pass
        try:
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
        except Exception:
            pass
        if not hwp.Open(os.path.abspath(src), "", "forceopen:true"):
            raise RuntimeError("한/글에서 열지 못했습니다")
        names = {"DOCX": ["OOXML", "MSWORD"], "PDF": ["PDF"], "HWPX": ["HWPX"], "HWP": ["HWP"]}[fmt]
        ok = False
        for n in names:
            try:
                if hwp.SaveAs(os.path.abspath(dst), n, ""):
                    ok = True
                    break
            except Exception:
                continue
        if not ok or not os.path.exists(dst):
            raise RuntimeError("한/글에서 저장하지 못했습니다")
        return dst
    finally:
        if hwp is not None:
            try:
                hwp.Clear(1)
                hwp.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def office_convert(src, dst, fmt):
    """MS 오피스로 변환. fmt: PDF | DOCX"""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    ext = os.path.splitext(src)[1].lower()
    src, dst = os.path.abspath(src), os.path.abspath(dst)
    try:
        if ext in (".docx", ".doc", ".docm", ".rtf", ".odt", ".pdf"):
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            try:
                doc = app.Documents.Open(src, ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
                doc.SaveAs2(dst, FileFormat=17 if fmt == "PDF" else 16)
                doc.Close(False)
            finally:
                app.Quit()
        elif ext in (".xlsx", ".xls", ".xlsm"):
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            try:
                wb = app.Workbooks.Open(src, ReadOnly=True)
                wb.ExportAsFixedFormat(0, dst)
                wb.Close(False)
            finally:
                app.Quit()
        elif ext in (".pptx", ".ppt", ".pptm"):
            app = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                pres = app.Presentations.Open(src, ReadOnly=True, WithWindow=False)
                pres.SaveAs(dst, 32)
                pres.Close()
            finally:
                app.Quit()
        else:
            raise RuntimeError("MS 오피스로 바꿀 수 없는 형식입니다")
        return dst
    finally:
        pythoncom.CoUninitialize()


def convert(src, dst, workdir=None, use_installed=True, content_only=False):
    """src → dst (확장자로 형식 결정). → (경로, 쓴 방법 설명)
    content_only: 워드로 바꿀 때 서식 대신 내용 중심(A) — 편집하기 쉬운 단순한 문서"""
    workdir = workdir or tempfile.mkdtemp(prefix="docufix_cv_")
    se = os.path.splitext(src)[1].lower()
    de = os.path.splitext(dst)[1].lower()
    fmt = {".docx": "DOCX", ".pdf": "PDF", ".hwpx": "HWPX", ".hwp": "HWP"}.get(de)
    if content_only and fmt == "DOCX":
        return to_docx(src, dst, workdir), "내용 중심 변환 (A): 글·제목·표·그림, 워드 기본 서식"
    if use_installed and se in (".hwp", ".hwpx") and fmt in ("DOCX", "PDF") and has_hancom():
        try:
            return hancom_convert(src, dst, fmt), "한/글로 변환 (원본 모양 그대로)"
        except Exception as e:
            fallback = f"한/글 변환 실패({e}) → 내장 변환 사용"
        else:
            fallback = ""
    else:
        fallback = ""
    if use_installed and fmt == "PDF" and se in (".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt") \
            and has_office({".docx": "word", ".doc": "word", ".xlsx": "excel", ".xls": "excel"}.get(se, "powerpoint")):
        try:
            return office_convert(src, dst, "PDF"), "MS 오피스로 변환 (원본 모양 그대로)"
        except Exception as e:
            fallback = f"MS 오피스 변환 실패({e}) → 내장 변환 사용"
    if use_installed and se == ".pdf" and fmt == "DOCX" and has_office("word"):
        try:
            return office_convert(src, dst, "DOCX"), "MS 워드로 변환"
        except Exception as e:
            fallback = f"MS 워드 변환 실패({e}) → 내장 변환 사용"
    if fmt == "DOCX":
        if se in (".hwp", ".hwpx"):
            try:
                from .hwpx2docx import convert_file
                return convert_file(src, dst, workdir), (fallback + " / " if fallback else "") + \
                    "내장 변환: 서식까지 옮김 (B)"
            except ImportError:
                pass
        return to_docx(src, dst, workdir), (fallback + " / " if fallback else "") + \
            "내장 변환: 내용 중심 (글꼴·줄 간격은 워드 기본값)"
    if fmt == "PDF":
        return to_pdf(src, dst, workdir), (fallback + " / " if fallback else "") + "내장 변환"
    if fmt == "HWPX":
        if se == ".hwp":
            return engine.to_hwpx(src, dst), "HWP → HWPX (서식 그대로)"
        return engine.any_to_hwpx(src, dst, workdir), "읽은 내용으로 HWPX 만들기"
    if de in (".md", ".txt", ".html", ".htm"):
        md = engine.to_markdown(src, workdir, html_tables=de != ".md")
        if de in (".html", ".htm"):
            data = md_to_html(md)
        elif de == ".txt":
            import re
            data = re.sub(r"<[^>]+>", " ", md)
        else:
            data = md
        with open(dst, "w", encoding="utf-8") as f:
            f.write(data)
        return dst, "내용 추출"
    raise RuntimeError("지원하지 않는 변환입니다")
