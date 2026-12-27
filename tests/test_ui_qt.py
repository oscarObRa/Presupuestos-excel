"""
test_ui_qt.py
=============
Pruebas estructurales (siempre) y smoke test offscreen (si PySide6 está instalado)
del cliente de escritorio `src/ui_qt/` (Fase 4).

Ejecutar:  python tests\\test_ui_qt.py
"""

import ast
import gc
import importlib.util
import os
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ))

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def _importa_promover_canonico(tree: ast.AST) -> bool:
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom) and (node.module or "").endswith("apu_headless_client"):
            for alias in node.names:
                if alias.name == "promover":
                    return True
        if isinstance(node, ast.Call):
            if isinstance(node.func, ast.Attribute) and node.func.attr == "promover":
                return True
    return False


def test_estructura_y_desacoplamiento():
    print("\n1. Estructura AST y desacoplamiento de Streamlit")
    archivos = [
        RAIZ / "desktop_app.py",
        RAIZ / "src" / "ui_qt" / "__init__.py",
        RAIZ / "src" / "ui_qt" / "models.py",
        RAIZ / "src" / "ui_qt" / "workers.py",
        RAIZ / "src" / "ui_qt" / "dialogs.py",
        RAIZ / "src" / "ui_qt" / "main_window.py",
    ]
    for ruta in archivos:
        check(ruta.exists(), f"existe {ruta.name}")
        src = ruta.read_text(encoding="utf-8")
        tree = ast.parse(src, filename=str(ruta))
        imports = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for a in node.names:
                    imports.add(a.name.split(".")[0])
            elif isinstance(node, ast.ImportFrom) and node.module:
                imports.add(node.module.split(".")[0])
        check("streamlit" not in imports, f"{ruta.name} no importa streamlit")
        check(not _importa_promover_canonico(tree),
              f"{ruta.name} no importa ni invoca apu_headless_client.promover")
        check("QSlider" not in src, f"{ruta.name} no expone slider de umbral (B-23)")

    mw_src = (RAIZ / "src" / "ui_qt" / "main_window.py").read_text(encoding="utf-8")
    check("sesion_service" in mw_src, "main_window consume sesion_service")
    dlg_src = (RAIZ / "src" / "ui_qt" / "dialogs.py").read_text(encoding="utf-8")
    check("promover_borrador_a_staging" in dlg_src, "dialogs usa sesion_service.promover_borrador_a_staging")


def test_offscreen_si_pyside6():
    print("\n2. Smoke test Qt offscreen (si PySide6 está instalado)")
    if importlib.util.find_spec("PySide6") is None:
        print("  [SKIP] PySide6 no instalado en este venv (pip install -r requirements-desktop.txt)")
        return
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication, QPushButton, QSlider
    from src.ui_qt.main_window import MainWindow

    app = QApplication.instance() or QApplication([])
    win = MainWindow()
    check(win.tabs.count() == 5, f"MainWindow tiene 5 pestañas guiadas ({win.tabs.count()})")
    check(len(win.findChildren(QSlider)) == 0, "B-23: MainWindow no contiene ningún QSlider")
    etiquetas_btn = [b.text().strip() for b in win.findChildren(QPushButton) if b.text().strip()]
    duplicados = sorted({t for t in etiquetas_btn if etiquetas_btn.count(t) > 1})
    check(not duplicados, f"sin botones repetidos en MainWindow (duplicados={duplicados})")
    win.close()
    win.deleteLater()
    app.processEvents()
    app.quit()
    del win
    gc.collect()


def main():
    print("=== PRUEBAS DE UI ESCRITORIO PySide6 (Fase 4) ===")
    test_estructura_y_desacoplamiento()
    test_offscreen_si_pyside6()
    print("\n" + "=" * 50)
    if FALLOS:
        print(f"FALLARON {len(FALLOS)} pruebas:")
        for f in FALLOS:
            print(" -", f)
        return 1
    print("TODAS LAS PRUEBAS PASARON")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
