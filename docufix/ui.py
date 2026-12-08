"""Arari DocuFix - 메인 창"""
import os
import shutil
import tempfile
import threading
import time

from PySide6.QtCore import QObject, QSettings, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import (QApplication, QCheckBox, QDialog, QDialogButtonBox, QFileDialog, QHBoxLayout, QLabel,
                               QLineEdit, QMainWindow, QMenu, QMessageBox, QPlainTextEdit, QProgressBar, QPushButton,
                               QSplitter, QStackedWidget, QTextBrowser, QToolBar, QToolButton, QVBoxLayout, QWidget)

from . import backends as BK
from . import convert as CV
from . import engine
from .editor import BlockEditor, SheetEditor
from .model import Block, add_table_row, find_all, replace_all
from .preview import Preview, norm, render_svg_file

APP = "Arari DocuFix"


class Task(QObject):
    done = Signal(object)
    failed = Signal(str)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn

    def start(self):
        def run():
            try:
                self.done.emit(self.fn())
            except Exception as e:
                self.failed.emit(f"{type(e).__name__}: {e}")
        threading.Thread(target=run, daemon=True).start()


OPEN_FILTER = ("문서 (*.hwp *.hwpx *.docx *.xlsx *.pptx *.pdf *.hml *.odt *.xls *.docm *.xlsm *.pptm);;"
               "한글 (*.hwp *.hwpx);;워드 (*.docx);;엑셀 (*.xlsx *.xls);;파워포인트 (*.pptx);;PDF (*.pdf);;모든 파일 (*)")

HELP = """■ 열기: 한글(HWP·HWPX)·워드·엑셀·파워포인트·PDF 를 끌어다 놓거나 Ctrl+O
■ 고치기
  · 오른쪽에서 문단·표 칸을 바로 고칩니다 (고친 곳은 왼쪽에 노란 줄, 새 문단은 초록 줄)
  · 한글 문서는 왼쪽 미리보기를 누르면 그 문단으로 갑니다
  · ＋ : 아래에 문단 넣기(같은 서식)   ✕ : 문단 삭제   ＋행 : 표에 행 넣기   그림 바꾸기 (한글)
  · 엑셀: 칸을 두 번 누르거나 위쪽 ƒx 칸에서 고침 (= 로 시작하면 수식)
■ 저장
  · Ctrl+S : 원래 파일에 저장 (저장 전 원본은 자동 백업)   Ctrl+Shift+S : 다른 이름으로
  · 고친 곳만 바꾸고 글꼴·표 모양·그림은 원본 그대로 둡니다
■ 찾기·바꾸기: Ctrl+F (모두 바꾸기 가능)
■ 변환: 워드(DOCX)·PDF·한글(HWPX)·텍스트·HTML
  · 한/글 또는 MS 오피스가 설치돼 있으면 그 프로그램으로 바꿔 모양이 그대로입니다
■ 문서 비교: 두 문서의 바뀐 곳(신구대조)"""


class FindBar(QWidget):
    def __init__(self, win):
        super().__init__()
        self.win = win
        h = QHBoxLayout(self)
        h.setContentsMargins(6, 4, 6, 4)
        self.q = QLineEdit()
        self.q.setPlaceholderText("찾을 글")
        self.r = QLineEdit()
        self.r.setPlaceholderText("바꿀 글")
        self.count = QLabel()
        b1 = QPushButton("다음")
        b2 = QPushButton("모두 바꾸기")
        bx = QToolButton()
        bx.setText("✕")
        bx.setAutoRaise(True)
        for w in (QLabel("찾기"), self.q, b1, QLabel("바꾸기"), self.r, b2, self.count):
            h.addWidget(w)
        h.addStretch()
        h.addWidget(bx)
        self.q.returnPressed.connect(win.find_next)
        self.q.textChanged.connect(win.count_hits)
        b1.clicked.connect(win.find_next)
        b2.clicked.connect(win.replace_everything)
        bx.clicked.connect(self.hide)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.st = QSettings("ArariDocuFix", "ArariDocuFix")
        self.resize(1400, 900)
        if self.st.value("geometry"):
            self.restoreGeometry(self.st.value("geometry"))
        self.doc = None
        self.path = None
        self.dirty = False
        self.busy = False
        self.work = tempfile.mkdtemp(prefix="docufix_ui_")
        self._find_pos = (-1, -1)
        self._map_cache = {}

        self.preview = Preview()
        self.preview.clicked.connect(self._preview_clicked)
        self.editor = BlockEditor()
        self.editor.changed.connect(self._changed)
        self.editor.action.connect(self._block_action)
        self.right = QStackedWidget()
        self.right.addWidget(self.editor)
        self.empty = QLabel("왼쪽은 문서 미리보기, 오른쪽은 고치는 곳입니다.\n\n문서를 끌어다 놓거나 Ctrl+O 로 여세요\n"
                            "(HWP·HWPX·DOCX·XLSX·PPTX·PDF)")
        self.empty.setAlignment(Qt.AlignCenter)
        self.empty.setStyleSheet("color:#777;font-size:15px")
        self.right.addWidget(self.empty)
        self.right.setCurrentWidget(self.empty)
        self.findbar = FindBar(self)
        self.findbar.hide()
        rw = QWidget()
        rv = QVBoxLayout(rw)
        rv.setContentsMargins(0, 0, 0, 0)
        rv.setSpacing(0)
        rv.addWidget(self.findbar)
        rv.addWidget(self.right, 1)
        self.split = QSplitter()
        self.split.addWidget(self.preview)
        self.split.addWidget(rw)
        self.split.setSizes([620, 780])
        self.setCentralWidget(self.split)
        self.setAcceptDrops(True)
        self.prog = QProgressBar()
        self.prog.setRange(0, 0)
        self.prog.setMaximumWidth(160)
        self.prog.hide()
        self.statusBar().addPermanentWidget(self.prog)
        self.preview.show_message("미리보기")
        self._build_menus()
        if not engine.available():
            self.statusBar().showMessage("문서 엔진(kordoc)을 찾지 못했습니다 — 한글 문서 편집이 제한됩니다")
        self._title()

    # ---------------------------------------------------------- 메뉴
    def _build_menus(self):
        mb = self.menuBar()
        tb = QToolBar()
        tb.setMovable(False)
        tb.setToolButtonStyle(Qt.ToolButtonTextOnly)
        self.addToolBar(tb)

        def act(menu, text, fn, key=None, tool=False):
            a = QAction(text, self)
            if key:
                a.setShortcut(QKeySequence(key))
            a.triggered.connect(fn)
            menu.addAction(a)
            if tool:
                tb.addAction(a)
            return a
        m = mb.addMenu("파일")
        act(m, "열기…", self.open_dialog, "Ctrl+O", True)
        self.recent_menu = m.addMenu("최근 문서")
        self._fill_recent()
        act(m, "저장", self.save, "Ctrl+S", True)
        act(m, "다른 이름으로 저장…", self.save_as, "Ctrl+Shift+S", True)
        m.addSeparator()
        act(m, "백업 폴더 열기", self.open_backups)
        act(m, "끝내기", self.close, "Ctrl+Q")
        tb.addSeparator()
        m = mb.addMenu("편집")
        act(m, "찾기·바꾸기", self.show_find, "Ctrl+F", True)
        act(m, "모든 변경 취소 (다시 열기)", self.revert)
        m = mb.addMenu("변환")
        cv = QToolButton()
        cv.setText("변환 ▾")
        cv.setPopupMode(QToolButton.InstantPopup)
        cmenu = QMenu(self)
        for label, ext in (("워드 (DOCX, 모양 그대로)", ".docx"), ("워드 (DOCX, 내용만 — 고치기 쉬운 형태)", "content.docx"),
                           ("PDF", ".pdf"), ("한글 (HWPX)", ".hwpx"),
                           ("텍스트 (TXT)", ".txt"), ("웹 문서 (HTML)", ".html"), ("마크다운 (MD)", ".md")):
            act(m, label + "로 저장…", lambda _=False, e=ext: self.convert_to(e))
            act(cmenu, label, lambda _=False, e=ext: self.convert_to(e))
        m.addSeparator()
        act(m, "여러 문서 한꺼번에 변환…", self.batch_convert)
        cv.setMenu(cmenu)
        tb.addWidget(cv)
        m = mb.addMenu("도구")
        act(m, "문서 비교 (신구대조)…", self.compare_dialog, None, True)
        act(m, "PDF 편집기…", self.open_pdf_editor, None, True)
        act(m, "미리보기 새로 고침", self.refresh_preview, "F5")
        m = mb.addMenu("도움말")
        act(m, "사용법", lambda: QMessageBox.information(self, "사용법", HELP), "F1")

    def _fill_recent(self):
        self.recent_menu.clear()
        for p in (self.st.value("recent", [], type=list) or [])[:12]:
            a = self.recent_menu.addAction(p)
            a.triggered.connect(lambda _=False, p=p: self.open_path(p))

    def _add_recent(self, p):
        r = [p] + [x for x in (self.st.value("recent", [], type=list) or []) if x != p]
        self.st.setValue("recent", r[:12])
        self._fill_recent()

    # ---------------------------------------------------------- 공통
    def run(self, msg, fn, done):
        if self.busy:
            return
        self.busy = True
        self.prog.show()
        self.statusBar().showMessage(msg)
        QApplication.setOverrideCursor(Qt.BusyCursor)
        t = Task(fn)
        self._task = t

        def fin():
            self.busy = False
            self.prog.hide()
            QApplication.restoreOverrideCursor()
            self.statusBar().clearMessage()

        def ok(r):
            fin()
            done(r)

        def bad(e):
            fin()
            QMessageBox.warning(self, APP, e)
        t.done.connect(ok)
        t.failed.connect(bad)
        t.start()

    def _title(self):
        name = os.path.basename(self.path) if self.path else ""
        self.setWindowTitle((("● " if self.dirty else "") + name + " - " if name else "") + APP)

    def _changed(self):
        if not self.dirty:
            self.dirty = True
            self._title()

    def maybe_save(self):
        if not self.dirty:
            return True
        r = QMessageBox.question(self, APP, "고친 내용을 저장할까요?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            self.save()
            return not self.dirty
        return r == QMessageBox.Discard

    # ---------------------------------------------------------- 열기
    def open_dialog(self):
        if not self.maybe_save():
            return
        p, _ = QFileDialog.getOpenFileName(self, "문서 열기", self.st.value("dir", ""), OPEN_FILTER)
        if p:
            self.open_path(p)

    def open_path(self, path, password=None):
        path = os.path.abspath(path)
        ext = BK.ext_of(path)
        if ext not in BK.ALL_EXT:
            QMessageBox.information(self, APP, "지원하지 않는 형식입니다.")
            return
        self.st.setValue("dir", os.path.dirname(path))
        if ext in BK.PDF_EXT:
            self._show_pdf(path)
            return

        def job():
            doc = BK.open_doc(path, password)
            return doc

        def done(doc):
            if self.doc is not None and hasattr(self.doc, "close"):
                self.doc.close()
            self.doc, self.path, self.dirty = doc, path, False
            self._add_recent(path)
            self._title()
            if doc is None:            # 보기만 되는 형식
                self.right.setCurrentWidget(self.empty)
                self.empty.setText("이 형식은 보기만 됩니다.\n\n[변환] 메뉴에서 한글(HWPX)이나 워드로 바꾼 뒤 고칠 수 있습니다.")
            elif doc.kind == "xlsx":
                self._show_sheet(doc)
            else:
                if doc.kind == "hwp":
                    for b in doc.blocks:
                        if b.kind == "image" and b.image_path and not os.path.isabs(b.image_path):
                            b.image_path_abs = os.path.join(doc.work, b.image_path)
                self.editor.load(doc.blocks, doc.kind)
                for w in self.editor.widgets:
                    if w.block.kind == "image" and getattr(w.block, "image_path_abs", None) \
                            and os.path.exists(w.block.image_path_abs):
                        from PySide6.QtGui import QPixmap
                        pm = QPixmap(w.block.image_path_abs)
                        if not pm.isNull():
                            w.img_label.setPixmap(pm.scaledToWidth(min(360, pm.width()), Qt.SmoothTransformation))
                self.right.setCurrentWidget(self.editor)
            self.refresh_preview()
            n = len(doc.blocks) if doc is not None and hasattr(doc, "blocks") else 0
            self.statusBar().showMessage(f"열었습니다: {os.path.basename(path)}" + (f"  ·  블록 {n}개" if n else ""), 6000)
        self.run("여는 중…", job, done)

    def _show_sheet(self, doc):
        old = getattr(self, "sheet_editor", None)
        if old is not None:
            self.right.removeWidget(old)
            old.deleteLater()
        self.sheet_editor = SheetEditor(doc)
        self.sheet_editor.changed.connect(self._changed)
        self.right.addWidget(self.sheet_editor)
        self.right.setCurrentWidget(self.sheet_editor)

    def _show_pdf(self, path):
        from .pdf_editor import PdfEditor
        try:
            w = PdfEditor(path, parent=self)
        except Exception as e:
            QMessageBox.warning(self, APP, f"PDF 를 열 수 없습니다\n{e}")
            return
        w.setWindowFlag(Qt.Window, True)
        w.show()
        self._add_recent(path)

    def open_pdf_editor(self):
        p, _ = QFileDialog.getOpenFileName(self, "PDF 열기", self.st.value("dir", ""), "PDF (*.pdf)")
        if p:
            self._show_pdf(p)

    def revert(self):
        if self.path and QMessageBox.question(self, APP, "고친 내용을 모두 버리고 다시 열까요?") == QMessageBox.Yes:
            self.dirty = False
            self.open_path(self.path)

    # ---------------------------------------------------------- 미리보기
    def refresh_preview(self):
        if not self.path:
            return
        self._pgen = getattr(self, "_pgen", 0) + 1
        gen = self._pgen

        def fresh(fn):          # 늦게 끝난 예전 미리보기 작업은 무시
            return lambda r: fn(r) if gen == self._pgen else None
        ext = BK.ext_of(self.path)
        src = self.path
        width = max(600, int(self.preview.width() * self.devicePixelRatioF()) - 60)
        if ext in BK.HWP_EXT and engine.available():
            out = os.path.join(self.work, f"render_{int(time.time() * 1000)}")

            def job():
                files = engine.render_svg(src, out)
                return [render_svg_file(f, width) for f in files]
            self.preview.show_message("미리보기 만드는 중…")
            t = Task(job)
            self._ptask = t
            t.done.connect(fresh(lambda pages: self.preview.show_pages(pages) if pages else
                                 self.preview.show_message("미리보기를 만들 수 없습니다")))
            t.failed.connect(fresh(lambda e: self.preview.show_message("미리보기를 만들 수 없습니다\n" + e[:300])))
            t.start()
        else:
            def job():
                return CV.md_to_html(engine.to_markdown(src, tempfile.mkdtemp(dir=self.work)))
            t = Task(job)
            self._ptask = t
            t.done.connect(fresh(self.preview.show_html))
            t.failed.connect(fresh(lambda e: self.preview.show_message("미리보기를 만들 수 없습니다\n" + e[:300])))
            t.start()

    def _preview_clicked(self, info):
        typ, text, kid = info
        if not self.doc or not hasattr(self.doc, "blocks"):
            return
        blocks = self.editor.widgets
        if typ == "table":
            # 미리보기의 표 번호 ↔ 편집기의 표 순서
            order = []
            for lab in self.preview.labels:
                for r in lab.regs:
                    if r[1] == "table" and r[3] not in order:
                        order.append(r[3])
            n = order.index(kid) if kid in order else -1
            tables = [i for i, w in enumerate(blocks) if w.block.kind == "table"]
            if 0 <= n < len(tables):
                self.editor.goto(tables[n])
            return
        key = norm(text)
        if not key:
            return
        best, best_score = None, 0
        for i, w in enumerate(blocks):
            b = w.block
            cand = norm(b.text) if b.kind in ("para", "heading") else ""
            if not cand:
                continue
            if cand == key:
                best = i
                break
            if key in cand or cand in key:
                score = min(len(cand), len(key)) / max(len(cand), len(key))
                if score > best_score:
                    best, best_score = i, score
        if best is None:        # 표 안 글이면 그 칸으로
            for i, w in enumerate(blocks):
                if w.block.kind == "table":
                    for r, row in enumerate(w.block.rows):
                        for c, cell in enumerate(row):
                            if not cell.covered and key and key in norm(cell.text):
                                self.editor.goto(i, cell=(r, c))
                                return
            return
        self.editor.goto(best)

    # ---------------------------------------------------------- 블록 동작
    def _block_action(self, act, bw):
        b = bw.block
        blocks = self.doc.blocks
        if act == "add_after":
            nb = Block("para", text="", new=True, clone_of=b if not b.new else b.clone_of)
            blocks.insert(blocks.index(b) + 1, nb)
            nb.orig = ""
            self.editor.insert_after(bw, nb)
        elif act == "delete":
            if b.new:
                blocks.remove(b)
                self.editor.remove(bw)
            else:
                b.deleted = not b.deleted
                bw.setEnabled(not b.deleted)
                bw.setStyleSheet("QFrame#blk{border-left:4px solid #d33;background:#fbeaea}" if b.deleted else "")
                if not b.deleted:
                    bw.refresh_style()
                    bw.setEnabled(True)
                for x in bw.btns:
                    x.setEnabled(True)
        elif act == "add_row":
            if not add_table_row(b.rows):
                QMessageBox.information(self, APP, "마지막 행에 병합된 칸이 있어 행을 넣을 수 없습니다.")
                return
            bw.reload_table()
            bw.refresh_style()
        elif act == "replace_image":
            p, _ = QFileDialog.getOpenFileName(self, "새 그림", self.st.value("dir", ""),
                                               "그림 (*.png *.jpg *.jpeg *.gif *.bmp)")
            if not p:
                return
            self.doc.replace_image(b, p)
            from PySide6.QtGui import QPixmap
            pm = QPixmap(p)
            if not pm.isNull():
                bw.img_label.setPixmap(pm.scaledToWidth(min(360, pm.width()), Qt.SmoothTransformation))
            bw.tag.setText("그림  ·  " + b.note)
            bw.refresh_style()
        self._changed()

    # ---------------------------------------------------------- 저장
    def backup_dir(self):
        from PySide6.QtCore import QStandardPaths
        d = os.path.join(QStandardPaths.writableLocation(QStandardPaths.AppLocalDataLocation), "backup")
        os.makedirs(d, exist_ok=True)
        return d

    def open_backups(self):
        from PySide6.QtCore import QUrl
        from PySide6.QtGui import QDesktopServices
        QDesktopServices.openUrl(QUrl.fromLocalFile(self.backup_dir()))

    def save(self):
        if not self.doc:
            return
        self._save_to(self.path, backup=True)

    def save_as(self):
        if not self.doc:
            return
        ext = BK.ext_of(self.path)
        filters = {".hwp": "한글 (*.hwp);;한글 HWPX (*.hwpx)", ".hwpx": "한글 HWPX (*.hwpx)"}.get(ext, f"*{ext}")
        base = os.path.splitext(self.path)[0] + "_수정" + ext
        p, flt = QFileDialog.getSaveFileName(self, "다른 이름으로 저장", base, filters)
        if not p:
            return
        if "HWPX" in flt and not p.lower().endswith(".hwpx"):
            p = os.path.splitext(p)[0] + ".hwpx"
        elif not os.path.splitext(p)[1]:
            p += ext
        self._save_to(p, backup=os.path.exists(p))

    def _save_to(self, dst, backup):
        doc = self.doc
        if backup and os.path.exists(dst):
            stamp = time.strftime("%Y%m%d_%H%M%S")
            name, e = os.path.splitext(os.path.basename(dst))
            shutil.copy2(dst, os.path.join(self.backup_dir(), f"{name}_{stamp}{e}"))

        def job():
            return doc.save(dst)

        def done(r):
            path, notes, applied = r
            self.dirty = False
            reopen = doc.kind == "hwp"
            if os.path.abspath(path) != os.path.abspath(self.path):
                self.path = path
                self._add_recent(path)
            self._title()
            msg = f"저장했습니다: {os.path.basename(path)}" + (f"  ({applied}곳 반영)" if applied else "")
            self.statusBar().showMessage(msg, 8000)
            if notes:
                QMessageBox.information(self, "저장", msg + "\n\n" + "\n".join(notes))
            if reopen:
                self.open_path(path)        # 저장본을 다시 읽어 편집 상태·미리보기를 맞춤
            else:
                self.editor.refresh_all() if doc.kind != "xlsx" else None
                self.refresh_preview()
        self.run("저장 중…", job, done)

    # ---------------------------------------------------------- 찾기·바꾸기
    def show_find(self):
        self.findbar.show()
        self.findbar.q.setFocus()
        self.findbar.q.selectAll()

    def count_hits(self):
        q = self.findbar.q.text()
        if not self.doc or not q:
            self.findbar.count.setText("")
            return
        if self.doc.kind == "xlsx":
            self.findbar.count.setText("")
            return
        hits = find_all(self.doc.blocks, q)
        self.findbar.count.setText(f"{sum(h[2] for h in hits)}곳")
        self._find_pos = (-1, -1)

    def find_next(self):
        q = self.findbar.q.text()
        if not self.doc or not q:
            return
        if self.doc.kind == "xlsx":
            if not self.sheet_editor.find(q):
                self.statusBar().showMessage("더 없습니다", 3000)
            return
        hits = find_all(self.doc.blocks, q)
        if not hits:
            self.statusBar().showMessage("찾는 글이 없습니다", 3000)
            return
        order = [(i, cell) for i, cell, _ in hits]
        k = 0
        for n, h in enumerate(order):
            if h[0] > self._find_pos[0] or (h[0] == self._find_pos[0] and (h[1] or (0, 0)) > (self._find_pos[1] or (0, 0))):
                k = n
                break
        i, cell = order[k]
        self._find_pos = (i, cell or (-1, -1))
        idx = self.editor.widgets.index(next(w for w in self.editor.widgets if w.block is self.doc.blocks[i]))
        self.editor.goto(idx, needle=q, cell=cell)
        self.findbar.count.setText(f"{k + 1} / {len(order)}")

    def replace_everything(self):
        q, r = self.findbar.q.text(), self.findbar.r.text()
        if not self.doc or not q:
            return
        if self.doc.kind == "xlsx":
            n = self.sheet_editor.replace_all(q, r)
        else:
            n = replace_all(self.doc.blocks, q, r)
            self.editor.refresh_all()
        if n:
            self._changed()
        self.statusBar().showMessage(f"{n}곳을 바꿨습니다", 5000)
        self.count_hits()

    # ---------------------------------------------------------- 변환
    def convert_to(self, ext):
        content_only = ext == "content.docx"
        if content_only:
            ext = ".docx"
        if not self.path:
            p, _ = QFileDialog.getOpenFileName(self, "변환할 문서", self.st.value("dir", ""), OPEN_FILTER)
            if not p:
                return
            src = p
        else:
            src = self.path
            if self.dirty:
                QMessageBox.information(self, "변환", "저장하지 않은 고친 내용은 변환에 들어가지 않습니다. 먼저 저장하세요.")
        dst, _ = QFileDialog.getSaveFileName(self, "변환해서 저장", os.path.splitext(src)[0] + ext, f"*{ext}")
        if not dst:
            return
        if not dst.lower().endswith(ext):
            dst += ext
        use_installed = self.st.value("use_installed", True, type=bool)

        def job():
            return CV.convert(src, dst, tempfile.mkdtemp(dir=self.work), use_installed and not content_only,
                              content_only)

        def done(r):
            p, how = r
            box = QMessageBox(self)
            box.setWindowTitle("변환")
            box.setText(f"저장했습니다\n{p}\n\n방법: {how}")
            openb = box.addButton("열기", QMessageBox.AcceptRole)
            box.addButton("닫기", QMessageBox.RejectRole)
            box.exec()
            if box.clickedButton() is openb:
                if BK.ext_of(p) in BK.ALL_EXT:
                    self.open_path(p)
                else:
                    from PySide6.QtCore import QUrl
                    from PySide6.QtGui import QDesktopServices
                    QDesktopServices.openUrl(QUrl.fromLocalFile(p))
        self.run("변환 중…", job, done)

    def batch_convert(self):
        files, _ = QFileDialog.getOpenFileNames(self, "변환할 문서들", self.st.value("dir", ""), OPEN_FILTER)
        if not files:
            return
        d = QDialog(self)
        d.setWindowTitle(f"{len(files)}개 문서 변환")
        v = QVBoxLayout(d)
        from PySide6.QtWidgets import QComboBox
        fmt = QComboBox()
        for label, e in (("워드 (DOCX)", ".docx"), ("PDF", ".pdf"), ("한글 (HWPX)", ".hwpx"), ("텍스트 (TXT)", ".txt")):
            fmt.addItem(label, e)
        v.addWidget(QLabel("바꿀 형식"))
        v.addWidget(fmt)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(d.accept)
        bb.rejected.connect(d.reject)
        v.addWidget(bb)
        if d.exec() != QDialog.Accepted:
            return
        ext = fmt.currentData()
        out_dir = QFileDialog.getExistingDirectory(self, "저장할 폴더", os.path.dirname(files[0]))
        if not out_dir:
            return
        use_installed = self.st.value("use_installed", True, type=bool)

        def job():
            ok, bad = [], []
            for f in files:
                dst = os.path.join(out_dir, os.path.splitext(os.path.basename(f))[0] + ext)
                if os.path.abspath(dst) == os.path.abspath(f):
                    continue
                try:
                    CV.convert(f, dst, tempfile.mkdtemp(dir=self.work), use_installed)
                    ok.append(dst)
                except Exception as e:
                    bad.append(f"{os.path.basename(f)}: {e}")
            return ok, bad

        def done(r):
            ok, bad = r
            QMessageBox.information(self, "변환", f"{len(ok)}개 완료" + (f", {len(bad)}개 실패\n\n" + "\n".join(bad[:10]) if bad else ""))
        self.run(f"{len(files)}개 변환 중…", job, done)

    # ---------------------------------------------------------- 비교
    def compare_dialog(self):
        a = self.path
        if not a:
            a, _ = QFileDialog.getOpenFileName(self, "비교할 문서 (원래 문서)", self.st.value("dir", ""), OPEN_FILTER)
            if not a:
                return
        b, _ = QFileDialog.getOpenFileName(self, f"'{os.path.basename(a)}' 과(와) 비교할 문서", os.path.dirname(a), OPEN_FILTER)
        if not b:
            return

        def done(res):
            st = res.get("stats", {})
            rows = []
            esc = lambda s: (s or "").replace("&", "&amp;").replace("<", "&lt;")
            for d in res.get("diffs", []):
                t = d.get("type")
                if t == "unchanged":
                    continue
                bt = esc((d.get("before") or {}).get("text") or ("[표]" if (d.get("before") or {}).get("type") == "table" else ""))
                at = esc((d.get("after") or {}).get("text") or ("[표]" if (d.get("after") or {}).get("type") == "table" else ""))
                color = {"added": "#e7f6ea", "removed": "#fbeaea", "modified": "#fff6d9"}.get(t, "white")
                label = {"added": "추가", "removed": "삭제", "modified": "변경"}.get(t, t)
                rows.append(f"<tr style='background:{color}'><td>{label}</td><td>{bt}</td><td>{at}</td></tr>")
            html = (f"<h3>문서 비교</h3><p>추가 {st.get('added', 0)} · 삭제 {st.get('removed', 0)} · 변경 {st.get('modified', 0)}"
                    f" · 같음 {st.get('unchanged', 0)}</p><table border=1 cellspacing=0 cellpadding=5 width=100%>"
                    f"<tr><th>구분</th><th>{esc(os.path.basename(a))} (전)</th><th>{esc(os.path.basename(b))} (후)</th></tr>"
                    + "".join(rows) + "</table>")
            dlg = QDialog(self)
            dlg.setWindowTitle("문서 비교 (신구대조)")
            dlg.resize(1000, 700)
            v = QVBoxLayout(dlg)
            tb = QTextBrowser()
            tb.setHtml(html)
            v.addWidget(tb)
            h = QHBoxLayout()
            sv = QPushButton("HTML 로 저장…")

            def save_html():
                p, _ = QFileDialog.getSaveFileName(dlg, "저장", "문서비교.html", "*.html")
                if p:
                    with open(p, "w", encoding="utf-8") as f:
                        f.write("<meta charset='utf-8'>" + html)
            sv.clicked.connect(save_html)
            h.addWidget(sv)
            h.addStretch()
            v.addLayout(h)
            dlg.exec()
        self.run("비교 중…", lambda: engine.compare(a, b), done)

    # ---------------------------------------------------------- 창
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        urls = e.mimeData().urls()
        if urls and self.maybe_save():
            self.open_path(urls[0].toLocalFile())

    def closeEvent(self, e):
        if not self.maybe_save():
            e.ignore()
            return
        self.st.setValue("geometry", self.saveGeometry())
        if self.doc is not None and hasattr(self.doc, "close"):
            self.doc.close()
        shutil.rmtree(self.work, ignore_errors=True)
        e.accept()
