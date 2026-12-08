"""블록 편집기 (오른쪽) + 엑셀 시트 편집기"""
import os

from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QPixmap, QTextCursor
from PySide6.QtWidgets import (QAbstractItemView, QFrame, QHBoxLayout, QHeaderView, QLabel, QLineEdit,
                               QPlainTextEdit, QPushButton, QScrollArea, QSizePolicy, QTableView,
                               QTableWidget, QTableWidgetItem, QTabWidget, QToolButton, QVBoxLayout, QWidget)

from .model import Block, add_table_row

CHANGED = "#f5b400"
NEW = "#2fa84f"


class AutoText(QPlainTextEdit):
    """내용 높이에 맞춰 늘어나는 글 상자"""
    edited = Signal()

    def __init__(self, text, font=None):
        super().__init__()
        self.setPlainText(text)
        if font:
            self.setFont(font)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        self.setTabChangesFocus(True)
        self.textChanged.connect(self._fit)
        self.textChanged.connect(self.edited)
        QTimer.singleShot(0, self._fit)

    def _fit(self):
        # QPlainTextEdit 의 문서 크기는 '줄 수' 단위라서, 블록별 실제 높이(px)를 더한다
        doc = self.document()
        lay = doc.documentLayout()
        h = 0.0
        blk = doc.begin()
        while blk.isValid():
            h += lay.blockBoundingRect(blk).height()
            blk = blk.next()
        h = max(h, self.fontMetrics().lineSpacing())
        m = self.contentsMargins()
        self.setFixedHeight(int(h + doc.documentMargin() * 2 + m.top() + m.bottom() + self.frameWidth() * 2 + 2))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._fit()


class BlockWidget(QFrame):
    changed = Signal()
    request = Signal(str, object)      # (동작, BlockWidget)

    def __init__(self, block: Block, doc_kind):
        super().__init__()
        self.block = block
        self.doc_kind = doc_kind
        self.setObjectName("blk")
        self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Maximum)
        v = QVBoxLayout(self)
        v.setContentsMargins(10, 4, 6, 6)
        v.setSpacing(2)
        top = QHBoxLayout()
        top.setSpacing(4)
        kind_name = {"heading": f"제목 {block.level}", "para": "문단", "table": "표", "image": "그림",
                     "label": ""}.get(block.kind, "")
        if block.note and block.kind != "image":
            kind_name += f"  ·  {block.note}"
        self.tag = QLabel(kind_name)
        self.tag.setStyleSheet("color:#8a8f99;font-size:11px")
        top.addWidget(self.tag)
        top.addStretch()
        self.btns = []

        def btn(text, tip, act):
            b = QToolButton()
            b.setText(text)
            b.setToolTip(tip)
            b.setAutoRaise(True)
            b.clicked.connect(lambda: self.request.emit(act, self))
            top.addWidget(b)
            self.btns.append(b)
        can_struct = doc_kind in ("hwp", "docx")
        if block.editable and block.kind in ("para", "heading") and can_struct:
            btn("＋", "아래에 문단 넣기 (이 문단 서식으로)", "add_after")
            btn("✕", "문단 삭제", "delete")
        if block.kind == "table" and block.editable:
            btn("＋행", "마지막 행 아래에 같은 모양의 행 넣기", "add_row")
        if block.kind == "image" and doc_kind == "hwp":
            btn("그림 바꾸기", "크기·위치는 그대로 두고 그림만 바꾸기", "replace_image")
        v.addLayout(top)

        if block.kind in ("para", "heading"):
            f = QFont()
            if block.kind == "heading":
                f.setPointSizeF(13 + max(0, 4 - block.level))
                f.setBold(True)
            self.edit = AutoText(block.text, f)
            self.edit.setReadOnly(not block.editable)
            self.edit.edited.connect(self._text_changed)
            v.addWidget(self.edit)
        elif block.kind == "table":
            self.table = self._make_table(block)
            v.addWidget(self.table)
        elif block.kind == "image":
            lab = QLabel()
            if block.image_path and os.path.exists(block.image_path):
                pm = QPixmap(block.image_path)
                if not pm.isNull():
                    lab.setPixmap(pm.scaledToWidth(min(360, pm.width()), Qt.SmoothTransformation))
            else:
                lab.setText(block.text if block.kind == "image" and not block.note else block.note or "(그림)")
            lab.setStyleSheet("color:#777")
            self.img_label = lab
            v.addWidget(lab)
        else:
            lab = QLabel(block.text)
            lab.setWordWrap(True)
            fnt = lab.font()
            fnt.setBold(True)
            fnt.setPointSizeF(fnt.pointSizeF() + 2)
            lab.setFont(fnt)
            lab.setStyleSheet("color:#2b5fa8;padding-top:8px")
            v.addWidget(lab)
        self.refresh_style()

    def _make_table(self, block):
        rows = block.rows
        nr, nc = len(rows), max((len(r) for r in rows), default=0)
        t = QTableWidget(nr, nc)
        t.horizontalHeader().hide()
        t.verticalHeader().hide()
        t.verticalHeader().setDefaultSectionSize(26)
        t.verticalHeader().setSectionResizeMode(QHeaderView.ResizeToContents)
        t.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch if nc <= 6 else QHeaderView.Interactive)
        t.setWordWrap(True)
        t.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed |
                          QAbstractItemView.AnyKeyPressed | QAbstractItemView.SelectedClicked)
        t.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._filling = True
        for r, row in enumerate(rows):
            for c, cell in enumerate(row):
                it = QTableWidgetItem("" if cell.covered else cell.text)
                if cell.covered or not block.editable:
                    it.setFlags(it.flags() & ~Qt.ItemIsEditable)
                    if cell.covered:
                        it.setBackground(QColor(235, 235, 235))
                if cell.header:
                    it.setBackground(QColor(231, 236, 245))
                    f = it.font()
                    f.setBold(True)
                    it.setFont(f)
                t.setItem(r, c, it)
                if not cell.covered and (cell.rs > 1 or cell.cs > 1):
                    t.setSpan(r, c, min(cell.rs, nr - r), min(cell.cs, nc - c))
        self._filling = False
        t.itemChanged.connect(self._cell_changed)
        QTimer.singleShot(0, lambda: self._fit_table(t))
        return t

    def _fit_table(self, t):
        try:
            t.resizeRowsToContents()
        except RuntimeError:        # 이미 닫힌 표
            return
        h = t.verticalHeader().length() + 4
        if t.horizontalScrollBar().isVisible():
            h += t.horizontalScrollBar().height()
        t.setFixedHeight(min(h, 900))

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if self.block.kind == "table":
            QTimer.singleShot(0, lambda: self._fit_table(self.table))

    def _cell_changed(self, it):
        if self._filling:
            return
        cell = self.block.rows[it.row()][it.column()]
        if not cell.covered:
            cell.text = it.text()
            self._fit_table(self.table)
            self.refresh_style()
            self.changed.emit()

    def _text_changed(self):
        self.block.text = self.edit.toPlainText()
        self.refresh_style()
        self.changed.emit()

    def reload_table(self):
        old = self.table
        self.table = self._make_table(self.block)
        self.layout().replaceWidget(old, self.table)
        old.deleteLater()

    def refresh_style(self):
        b = self.block
        color = NEW if b.new else CHANGED if b.changed() else "transparent"
        self.setStyleSheet(f"QFrame#blk{{border-left:4px solid {color};background:transparent}}")

    def focus_text(self, needle=None, cell=None):
        if self.block.kind in ("para", "heading"):
            self.edit.setFocus()
            if needle:
                doc = self.edit.document()
                cur = doc.find(needle, self.edit.textCursor())
                if cur.isNull():
                    cur = doc.find(needle)
                if not cur.isNull():
                    self.edit.setTextCursor(cur)
        elif self.block.kind == "table":
            self.table.setFocus()
            if cell:
                self.table.setCurrentCell(*cell)


class BlockEditor(QScrollArea):
    changed = Signal()
    action = Signal(str, object)

    def __init__(self):
        super().__init__()
        self.setWidgetResizable(True)
        self.host = QWidget()
        self.lay = QVBoxLayout(self.host)
        self.lay.setContentsMargins(8, 8, 8, 40)
        self.lay.setSpacing(4)
        self.lay.addStretch(1)            # 남는 공간은 맨 아래로
        self.setWidget(self.host)
        self.widgets = []
        self.doc_kind = ""

    def load(self, blocks, doc_kind):
        self.doc_kind = doc_kind
        for w in self.widgets:
            w.deleteLater()
        self.widgets = []
        for b in blocks:
            self._append(b)

    def _append(self, b, index=None):
        w = BlockWidget(b, self.doc_kind)
        w.changed.connect(self.changed)
        w.request.connect(lambda act, bw: self.action.emit(act, bw))
        pos = self.lay.count() - 1 if index is None else index
        self.lay.insertWidget(pos, w)
        if index is None:
            self.widgets.append(w)
        else:
            self.widgets.insert(index, w)
        return w

    def insert_after(self, bw, block):
        i = self.widgets.index(bw)
        w = self._append(block, i + 1)
        QTimer.singleShot(0, lambda: (self.ensureWidgetVisible(w), w.focus_text()))
        return w

    def remove(self, bw):
        self.widgets.remove(bw)
        bw.deleteLater()

    def goto(self, index, needle=None, cell=None):
        if 0 <= index < len(self.widgets):
            w = self.widgets[index]
            self.ensureWidgetVisible(w, 0, 80)
            QTimer.singleShot(0, lambda: self.verticalScrollBar().setValue(max(0, w.y() - 60)))
            w.focus_text(needle, cell)
            w.setStyleSheet(w.styleSheet() + "QFrame#blk{background:#eaf2ff}")
            QTimer.singleShot(1200, w.refresh_style)

    def refresh_all(self):
        for w in self.widgets:
            if w.block.kind in ("para", "heading") and w.edit.toPlainText() != w.block.text:
                w.edit.blockSignals(True)
                w.edit.setPlainText(w.block.text)
                w.edit.blockSignals(False)
                w.edit._fit()
            elif w.block.kind == "table":
                w.reload_table()
            w.refresh_style()


# ====================================================================== 엑셀
class SheetModel(QAbstractTableModel):
    def __init__(self, doc, sheet):
        super().__init__()
        self.doc, self.sheet = doc, sheet

    def rowCount(self, parent=QModelIndex()):
        return self.sheet["rows"] + 50

    def columnCount(self, parent=QModelIndex()):
        return min(self.sheet["cols"] + 10, 16384)

    def _val(self, r, c):
        e = self.doc.edits.get((self.sheet["name"], r, c))
        if e is not None:
            return e, e, True
        shown, raw = self.sheet["cells"].get((r, c), ("", ""))
        return shown, raw, False

    def data(self, idx, role=Qt.DisplayRole):
        if not idx.isValid():
            return None
        shown, raw, edited = self._val(idx.row(), idx.column())
        if role == Qt.DisplayRole:
            return shown
        if role == Qt.EditRole:
            return raw
        if role == Qt.BackgroundRole and edited:
            return QColor(255, 240, 180)
        if role == Qt.TextAlignmentRole:
            s = str(shown).replace(",", "")
            try:
                float(s)
                return int(Qt.AlignRight | Qt.AlignVCenter)
            except ValueError:
                return int(Qt.AlignLeft | Qt.AlignVCenter)
        return None

    def setData(self, idx, value, role=Qt.EditRole):
        if role != Qt.EditRole:
            return False
        self.doc.set(self.sheet["name"], idx.row(), idx.column(), str(value))
        self.dataChanged.emit(idx, idx)
        return True

    def flags(self, idx):
        return Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsEditable

    def headerData(self, s, orient, role=Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orient == Qt.Horizontal:
            from .backends import col_letter
            return col_letter(s)
        return str(s + 1)


class SheetEditor(QWidget):
    changed = Signal()

    def __init__(self, doc):
        super().__init__()
        self.doc = doc
        v = QVBoxLayout(self)
        v.setContentsMargins(0, 0, 0, 0)
        bar = QHBoxLayout()
        self.ref = QLabel("A1")
        self.ref.setMinimumWidth(60)
        self.fx = QLineEdit()
        self.fx.setPlaceholderText("칸 내용 또는 수식 (=SUM(A1:A3))")
        self.fx.returnPressed.connect(self._commit_fx)
        bar.addWidget(self.ref)
        bar.addWidget(QLabel("ƒx"))
        bar.addWidget(self.fx, 1)
        v.addLayout(bar)
        self.tabs = QTabWidget()
        self.tabs.setTabPosition(QTabWidget.South)
        v.addWidget(self.tabs, 1)
        self.views = []
        for sh in doc.sheets:
            view = QTableView()
            model = SheetModel(doc, sh)
            view.setModel(model)
            view.verticalHeader().setDefaultSectionSize(24)
            view.horizontalHeader().setDefaultSectionSize(96)
            for r0, c0, r1, c1 in sh["merges"]:
                if r1 - r0 + 1 > 1 or c1 - c0 + 1 > 1:
                    view.setSpan(r0, c0, r1 - r0 + 1, c1 - c0 + 1)
            view.selectionModel().currentChanged.connect(self._current)
            model.dataChanged.connect(lambda *_: self.changed.emit())
            title = sh["name"] + (" (일부)" if sh["truncated"] else "")
            self.tabs.addTab(view, title)
            self.views.append(view)
        if any(s["truncated"] for s in doc.sheets):
            note = QLabel("아주 큰 시트는 앞부분(2만 행·300열)만 보여 줍니다. 나머지 칸은 그대로 저장됩니다.")
            note.setStyleSheet("color:#a60")
            v.addWidget(note)

    def _current(self, cur, _prev):
        from .backends import col_letter
        self.ref.setText(f"{col_letter(cur.column())}{cur.row() + 1}")
        self.fx.setText(str(cur.data(Qt.EditRole) or ""))

    def _commit_fx(self):
        view = self.views[self.tabs.currentIndex()]
        idx = view.currentIndex()
        if idx.isValid():
            view.model().setData(idx, self.fx.text())

    def find(self, needle):
        """다음 찾기 → 찾았으면 True"""
        if not needle:
            return False
        low = needle.lower()
        start_tab = self.tabs.currentIndex()
        for k in range(len(self.views)):
            t = (start_tab + k) % len(self.views)
            view = self.views[t]
            m = view.model()
            cur = view.currentIndex()
            cells = sorted(set(m.sheet["cells"]) | {(r, c) for (s, r, c) in self.doc.edits if s == m.sheet["name"]})
            after = [(r, c) for r, c in cells if k > 0 or (r, c) > (cur.row(), cur.column())]
            for r, c in after:
                shown, raw, _ = m._val(r, c)
                if low in str(shown).lower() or low in str(raw).lower():
                    self.tabs.setCurrentIndex(t)
                    view.setCurrentIndex(m.index(r, c))
                    view.scrollTo(m.index(r, c))
                    return True
        return False

    def replace_all(self, needle, repl):
        n = 0
        for view in self.views:
            m = view.model()
            for (r, c) in list(m.sheet["cells"]):
                shown, raw, _ = m._val(r, c)
                raw = str(raw)
                if needle and needle.lower() in raw.lower() and not raw.startswith("="):
                    import re
                    new = re.sub(re.escape(needle), lambda _m: repl, raw, flags=re.I)
                    m.setData(m.index(r, c), new)
                    n += 1
        return n
