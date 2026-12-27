"""
desktop_app.py
==============
Punto de entrada del cliente de escritorio PySide6 (Fase 4).

Uso:
    pip install -r requirements-desktop.txt
    python desktop_app.py
"""

from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))


def main() -> int:
    try:
        from PySide6.QtWidgets import QApplication
    except ImportError:
        print(
            "[ERROR] PySide6 no está instalado en este entorno.\n"
            "Instálalo con:\n"
            "    pip install -r requirements-desktop.txt\n",
            file=sys.stderr,
        )
        return 1

    from src.ui_qt.main_window import APP_QSS, MainWindow

    app = QApplication(sys.argv)
    app.setApplicationName("Presupuestador PONTEM")
    app.setStyle("Fusion")
    app.setStyleSheet(APP_QSS)
    win = MainWindow()
    win.showMaximized()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
