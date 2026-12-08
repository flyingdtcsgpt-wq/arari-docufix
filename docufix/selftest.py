"""자체 점검 - 빌드된 실행 파일이 실제로 동작하는지 (CI)"""
import os
import shutil
import sys
import tempfile
import time
import traceback


def run(report):
    lines, fails = [], []

    def log(s):
        lines.append(s)
        print(s, flush=True)

    def check(name, fn, critical=True):
        t = time.time()
        try:
            r = fn()
            log(f"[OK]   {name} ({time.time() - t:.2f}s) {r if r is not None else ''}")
        except Exception as e:
            log(f"[{'FAIL' if critical else 'WARN'}] {name}: {type(e).__name__}: {e}")
            if critical:
                fails.append(name)
                log(traceback.format_exc())

    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication(sys.argv[:1])  # noqa: F841
    from . import backends as B
    from . import convert as C
    from . import engine as E
    from .model import Block, add_table_row
    log(f"Arari DocuFix selftest  {sys.platform}  frozen={getattr(sys, 'frozen', False)}")
    d = tempfile.mkdtemp(prefix="docufix_st_")
    check("엔진 (Node + kordoc)", lambda: (E.node_exe(), E.cli_js(), E.run(["--version"])[1].strip()))

    def make_hwpx():
        md = os.path.join(d, "s.md")
        with open(md, "w", encoding="utf-8") as f:
            f.write("# 업무 계획\n\n□ 추진 배경\n\nㅇ 민원 서비스 개선\n\n| 구분 | 내용 |\n|---|---|\n| 1단계 | 분석 |\n\n※ 끝\n")
        E.generate(md, os.path.join(d, "s.hwpx"), "보고서")
        return os.path.getsize(os.path.join(d, "s.hwpx"))
    check("HWPX 만들기", make_hwpx)

    def hwpx_edit():
        h = B.open_doc(os.path.join(d, "s.hwpx"))
        h.blocks[2].text = "ㅇ 민원 서비스 개선 (수정)"
        t = [b for b in h.blocks if b.kind == "table"][0]
        t.rows[1][1].text = "분석·설계"
        add_table_row(t.rows)
        t.rows[-1][0].text = "2단계"
        h.blocks.insert(3, Block("para", text="ㅇ 새 문단", new=True))
        out, notes, applied = h.save(os.path.join(d, "s_edit.hwpx"))
        text = E.to_markdown(out, d)
        assert "(수정)" in text and "분석·설계" in text and "새 문단" in text and "2단계" in text, text
        return f"{applied}곳 반영, 건너뜀 {len(notes)}"
    check("HWPX 고치고 저장 (서식 보존)", hwpx_edit)

    def render():
        from .preview import render_svg_file
        svgs = E.render_svg(os.path.join(d, "s_edit.hwpx"), os.path.join(d, "r"))
        img, vb, regs = render_svg_file(svgs[0], 800)
        assert regs, "영역 없음"
        return f"{len(svgs)}쪽, 영역 {len(regs)}"
    check("미리보기 (렌더)", render)

    def office():
        import docx
        import openpyxl
        import pptx
        p = docx.Document()
        p.add_heading("제목", 1)
        para = p.add_paragraph("굵은 ")
        para.add_run("글자").bold = True
        t = p.add_table(rows=2, cols=2)
        t.cell(0, 0).text = "가"
        p.save(os.path.join(d, "a.docx"))
        dd = B.open_doc(os.path.join(d, "a.docx"))
        dd.blocks[1].text = "굵은 큰글자"
        dd.blocks[2].rows[0][0].text = "가나"
        dd.save(os.path.join(d, "a2.docx"))
        r = docx.Document(os.path.join(d, "a2.docx"))
        assert r.paragraphs[1].text == "굵은 큰글자" and r.tables[0].cell(0, 0).text == "가나"
        wb = openpyxl.Workbook()
        wb.active.append(["항목", 1])
        wb.save(os.path.join(d, "a.xlsx"))
        x = B.open_doc(os.path.join(d, "a.xlsx"))
        x.set(x.sheets[0]["name"], 0, 1, "=1+1")
        x.save(os.path.join(d, "a2.xlsx"))
        assert openpyxl.load_workbook(os.path.join(d, "a2.xlsx")).active["B1"].value == "=1+1"
        pr = pptx.Presentation()
        s = pr.slides.add_slide(pr.slide_layouts[1])
        s.shapes.title.text = "발표"
        pr.save(os.path.join(d, "a.pptx"))
        pp = B.open_doc(os.path.join(d, "a.pptx"))
        pp.blocks[1].text = "발표 수정"
        pp.save(os.path.join(d, "a2.pptx"))
        return "DOCX·XLSX·PPTX"
    check("워드·엑셀·파워포인트 고치고 저장", office)

    for src, ext in (("s_edit.hwpx", ".docx"), ("s_edit.hwpx", ".pdf"), ("a2.docx", ".pdf"), ("a2.docx", ".hwpx"),
                     ("a2.xlsx", ".docx"), ("s_edit.hwpx", ".txt")):
        check(f"변환 {src} → {ext}", lambda src=src, ext=ext: C.convert(
            os.path.join(d, src), os.path.join(d, "cv_" + src.replace(".", "_") + ext), tempfile.mkdtemp(dir=d),
            use_installed=False)[1])
    def hwpx_docx_b():
        from .hwpx2docx import convert_file
        import docx
        out = os.path.join(d, "b.docx")
        convert_file(os.path.join(d, "s_edit.hwpx"), out, d)
        doc = docx.Document(out)
        text = "\n".join(p.text for p in doc.paragraphs) + "".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
        assert "새 문단" in text and "분석·설계" in text, text[:200]
        bold = any(r.bold for p in doc.paragraphs for r in p.runs)
        sec = doc.sections[0]
        return f"표 {len(doc.tables)}개, 굵게={bold}, 용지 {sec.page_width.mm:.0f}×{sec.page_height.mm:.0f}mm"
    check("한글 → 워드 서식 변환 (B)", hwpx_docx_b)
    check("문서 비교", lambda: E.compare(os.path.join(d, "s.hwpx"), os.path.join(d, "s_edit.hwpx")).get("stats"))
    check("한/글·MS 오피스 감지", lambda: f"한글={C.has_hancom()} 워드={C.has_office('word')}", critical=False)

    def ui():
        from .ui import MainWindow
        w = MainWindow()
        w.show()
        w.open_path(os.path.join(d, "s_edit.hwpx"))
        end = time.time() + 60
        while time.time() < end and (w.busy or w.doc is None):
            app.processEvents()
            time.sleep(0.02)
        n = len(w.editor.widgets)
        w.dirty = False
        w.close()
        assert n > 3, n
        return f"블록 {n}개"
    check("화면", ui)
    log(f"\n결과: 실패 {len(fails)}")
    with open(report, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    shutil.rmtree(d, ignore_errors=True)
    return 1 if fails else 0
