"""Arari DocuFix - 한글·워드·엑셀·파워포인트·PDF 보면서 고치기

  python arari_docufix.py [문서]
  python arari_docufix.py --selftest 보고서.txt
"""
import os
import sys


def resource(*p):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, "assets", *p)


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("-psn_")]
    if args and args[0] == "--selftest":
        from docufix.selftest import run
        sys.exit(run(args[1] if len(args) > 1 else "selftest.txt"))
    from PySide6.QtCore import QTimer
    from PySide6.QtGui import QFont, QFontDatabase, QIcon
    from PySide6.QtWidgets import QApplication
    app = QApplication(sys.argv)
    app.setApplicationName("ArariDocuFix")
    app.setOrganizationName("ArariDocuFix")
    fid = QFontDatabase.addApplicationFont(resource("fonts", "Pretendard-Regular.otf"))
    QFontDatabase.addApplicationFont(resource("fonts", "Pretendard-Bold.otf"))
    fams = QFontDatabase.applicationFontFamilies(fid) if fid >= 0 else []
    if fams:
        f = QFont(fams[0])
        f.setPointSizeF(app.font().pointSizeF())
        app.setFont(f)
    if os.path.exists(resource("icon.png")):
        app.setWindowIcon(QIcon(resource("icon.png")))
    from docufix.ui import MainWindow
    w = MainWindow()
    w.show()
    if args:
        QTimer.singleShot(0, lambda: w.open_path(args[0]))
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
