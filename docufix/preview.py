"""미리보기: HWP·HWPX 는 kordoc 렌더(SVG) 쪽 그림, 그 밖은 내용 HTML"""
import re
import xml.etree.ElementTree as ET

from PySide6.QtCore import QByteArray, QObject, QRectF, Qt, Signal
from PySide6.QtGui import QColor, QImage, QPainter, QPen, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import QLabel, QScrollArea, QStackedWidget, QTextBrowser, QVBoxLayout, QWidget

SVG_NS = "{http://www.w3.org/2000/svg}"


def render_svg_file(path, width_px):
    """SVG → (QImage, viewBox 크기, 영역 목록[(QRectF(viewBox 좌표), 종류, 글, id)])"""
    with open(path, "rb") as f:
        data = f.read()
    r = QSvgRenderer(QByteArray(data))
    vb = r.viewBoxF()
    k = width_px / max(1.0, vb.width())
    img = QImage(int(vb.width() * k), int(vb.height() * k), QImage.Format_RGB32)
    img.fill(QColor("white"))
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing)
    p.setRenderHint(QPainter.TextAntialiasing)
    r.render(p)
    p.end()
    return img, (vb.width(), vb.height()), regions(data)


def regions(svg_bytes):
    """data-kordoc-id 가 붙은 문단·표 묶음의 대략적 영역"""
    try:
        root = ET.fromstring(svg_bytes)
    except ET.ParseError:
        return []
    out = []

    def walk(g, depth):
        kid = g.get("data-kordoc-id")
        typ = g.get("data-kordoc-type")
        if kid and typ in ("paragraph", "table"):
            xs, ys, texts = [], [], []
            for el in g.iter():
                tag = el.tag.replace(SVG_NS, "")
                try:
                    if tag == "text":
                        x, y = float(el.get("x", 0)), float(el.get("y", 0))
                        fs = float(el.get("font-size", 10))
                        w = float(el.get("textLength") or fs * 0.9 * len(el.text or ""))
                        xs += [x, x + w]
                        ys += [y - fs, y + fs * 0.3]
                        texts.append(el.text or "")
                    elif tag == "line":
                        xs += [float(el.get("x1")), float(el.get("x2"))]
                        ys += [float(el.get("y1")), float(el.get("y2"))]
                    elif tag in ("rect", "image"):
                        x, y = float(el.get("x", 0)), float(el.get("y", 0))
                        xs += [x, x + float(el.get("width", 0))]
                        ys += [y, y + float(el.get("height", 0))]
                except (TypeError, ValueError):
                    pass
            if xs and ys:
                out.append((QRectF(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)), typ, "".join(texts), kid))
        for ch in g:
            if ch.tag.replace(SVG_NS, "") == "g":
                walk(ch, depth + 1)
    walk(root, 0)
    return out


class PageLabel(QLabel):
    clicked = Signal(object)        # (종류, 글, id)

    def __init__(self, img, vb_size, regs):
        super().__init__()
        self.setPixmap(QPixmap.fromImage(img))
        self.k = img.width() / max(1.0, vb_size[0])
        self.regs = regs
        self.hl = None
        self.setCursor(Qt.PointingHandCursor)

    def mousePressEvent(self, e):
        x, y = e.position().x() / self.k, e.position().y() / self.k
        hits = [r for r in self.regs if r[0].adjusted(-2, -2, 2, 2).contains(x, y)]
        if hits:
            # 문단을 먼저 (표 안 문단보다 표 자체를 원하면 표 테두리 근처를 누름)
            hits.sort(key=lambda r: (r[1] != "paragraph", r[0].width() * r[0].height()))
            self.hl = hits[0][0]
            self.update()
            self.clicked.emit(hits[0][1:])

    def paintEvent(self, e):
        super().paintEvent(e)
        if self.hl is not None:
            p = QPainter(self)
            p.setPen(QPen(QColor(40, 120, 255), 2))
            p.setBrush(QColor(40, 120, 255, 30))
            r = self.hl
            p.drawRect(QRectF(r.x() * self.k - 2, r.y() * self.k - 2, r.width() * self.k + 4, r.height() * self.k + 4))
            p.end()


class Preview(QStackedWidget):
    clicked = Signal(object)

    def __init__(self):
        super().__init__()
        self.pages_area = QScrollArea()
        self.pages_area.setWidgetResizable(True)
        self.pages_area.setStyleSheet("QScrollArea{background:#5a5f6a;border:none}")
        self.pages_host = QWidget()
        self.pages_host.setStyleSheet("background:#5a5f6a")
        self.pages_lay = QVBoxLayout(self.pages_host)
        self.pages_lay.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.pages_lay.setSpacing(14)
        self.pages_area.setWidget(self.pages_host)
        self.html = QTextBrowser()
        self.html.setOpenExternalLinks(False)
        self.msg = QLabel()
        self.msg.setAlignment(Qt.AlignCenter)
        self.msg.setWordWrap(True)
        self.msg.setStyleSheet("color:#777;font-size:14px;padding:30px")
        for w in (self.pages_area, self.html, self.msg):
            self.addWidget(w)
        self.labels = []

    def show_message(self, text):
        self.msg.setText(text)
        self.setCurrentWidget(self.msg)

    def show_html(self, html):
        sb = self.html.verticalScrollBar().value()
        self.html.setHtml(html)
        self.html.verticalScrollBar().setValue(sb)
        self.setCurrentWidget(self.html)

    def show_pages(self, pages):
        """pages: [(QImage, vb, regions)]"""
        sb = self.pages_area.verticalScrollBar().value()
        while self.pages_lay.count():
            w = self.pages_lay.takeAt(0).widget()
            if w:
                w.deleteLater()
        self.labels = []
        for img, vb, regs in pages:
            lab = PageLabel(img, vb, regs)
            lab.setStyleSheet("border:1px solid #333")
            lab.clicked.connect(self.clicked)
            self.pages_lay.addWidget(lab)
            self.labels.append(lab)
        self.setCurrentWidget(self.pages_area)
        self.pages_area.verticalScrollBar().setValue(sb)


def norm(s):
    return re.sub(r"[\s□■ㅇ○●◦\-–·※*#|<>/]+", "", s or "")
