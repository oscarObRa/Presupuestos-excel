"""
test_ui_qt_pytest.py
====================
Pruebas interactivas con `pytest-qt` (`qtbot`) sobre el cliente de escritorio
PySide6 (`src/ui_qt/`). Autocontenidas: no dependen de la BD viva ni de PU_LAB.

Ejecutar:
    QT_QPA_PLATFORM=offscreen pytest tests/test_ui_qt_pytest.py -q
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

RAIZ = Path(__file__).resolve().parents[1]
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))

PySide6 = pytest.importorskip("PySide6")

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QPushButton, QSlider

from src.matcher import Matcher
from src.staging_client import listar_propuestas_staging
from src.ui_qt.dialogs import ApuConceptoDialog, ApuLabDialog, CatalogoDialog, LocalDataDialog
from src.ui_qt.main_window import MainWindow
from src.workbench import tokens_resultados
from tests.fixtures import APUFake, ClienteFake, ENTRADA, PROYECTO


def _sesion_fake():
    cliente = ClienteFake()
    apu_prov = APUFake()
    entrada = list(ENTRADA) + [
        {
            "id": "EXT-01",
            "partida": "EXTRAS",
            "concepto": "Concepto inexistente de prueba xyz",
            "unidad": "PZA",
            "cantidad": 5,
        }
    ]
    matcher = Matcher(cliente=cliente)
    resultados = matcher.emparejar(entrada)
    return {
        "conceptos": entrada,
        "resultados": resultados,
        "tokens": tokens_resultados(resultados),
        "correcciones": {},
        "cost_client": cliente,
        "apu_provider": apu_prov,
        "matcher": matcher,
        "ia_stats": None,
    }


def test_mainwindow_flujo_5_pasos_sin_botones_repetidos_y_b23(qtbot):
    win = MainWindow()
    qtbot.addWidget(win)
    nombres = [win.tabs.tabText(i) for i in range(win.tabs.count())]
    assert nombres == [
        "1. Proyecto",
        "2. Revisión",
        "3. Presupuesto",
        "4. Libro y Validación",
        "5. Entregar",
    ]
    assert len(win.findChildren(QSlider)) == 0  # B-23: sin sliders de umbral

    # Regla UX: ningún botón se repite en la ventana
    etiquetas = [b.text().strip() for b in win.findChildren(QPushButton) if b.text().strip()]
    duplicados = [t for t in set(etiquetas) if etiquetas.count(t) > 1]
    assert not duplicados, f"Botones duplicados detectados: {duplicados}"

    win.cargar_sesion_analizada(_sesion_fake(), "ejemplo.xlsx")
    assert win.cmb_segmento.currentText() == "Pendientes"
    assert win.model_rev.rowCount() == 1
    assert win.model_rev.token_en_fila(0) == "EXT-01"

    # Confirmar fila seleccionada la saca de Pendientes (B-16)
    win.tbl_rev.selectRow(0)
    win._accion_fila_rev(estado="manual", pu_manual=150.0)
    assert win.model_rev.rowCount() == 0

    win.cmb_segmento.setCurrentText("Resueltos")
    assert win.model_rev.rowCount() == 4


def test_mainwindow_ajuste_pu_masivo_en_presupuesto_b19(qtbot):
    win = MainWindow()
    qtbot.addWidget(win)
    win.cargar_sesion_analizada(_sesion_fake(), "ejemplo.xlsx")

    subtotal_inicial = win.estado_derivado["totales"]["sin_iva"]
    df_pres = win.model_pres.dataframe()
    col_pu_loc = list(df_pres.columns).index("PU local")
    idx = win.model_pres.index(0, col_pu_loc)
    assert win.model_pres.setData(idx, "999.0", Qt.EditRole)

    subtotal_editado = win.estado_derivado["totales"]["sin_iva"]
    assert subtotal_editado != subtotal_inicial
    assert win.correcciones["CIM-01"]["pu_manual"] == 999.0

    # Vaciar PU local restaura el PU original
    idx2 = win.model_pres.index(0, col_pu_loc)
    assert win.model_pres.setData(idx2, "", Qt.EditRole)
    assert "CIM-01" not in win.correcciones
    assert abs(win.estado_derivado["totales"]["sin_iva"] - subtotal_inicial) < 0.01


def test_mainwindow_vista_previa_y_validacion_unificada(qtbot):
    win = MainWindow()
    qtbot.addWidget(win)
    win.cargar_sesion_analizada(_sesion_fake(), "ejemplo.xlsx")

    win._accion_generar_y_validar()
    assert win.vista_path is not None and win.vista_path.exists()
    assert "Presupuesto" in win.vista_hojas
    assert "Portada" in win.vista_hojas
    assert "Al día" in win.lbl_estado_vista.text()
    assert "0 errores" in win.lbl_val_resumen.text()
    assert win.model_val.rowCount() >= 8


def test_mainwindow_guardar_y_retomar_sesion_proyecto(qtbot, tmp_path):
    ses = _sesion_fake()
    win1 = MainWindow()
    qtbot.addWidget(win1)
    win1.inp_proyecto.setText("NAVE INDUSTRIAL NORTE")
    win1.inp_cliente.setText("CONSTRUCTORA NORTE")
    win1.cargar_sesion_analizada(ses, "nave.xlsx")
    win1._accion_fila_rev  # asegurar presencia
    win1.correcciones["CIM-01"] = {"pu_manual": 615.5}
    win1._refrescar_vistas()
    total_orig = win1.estado_derivado["totales"]["gran_total"]

    ruta_ses = win1.guardar_a_archivo_sesion(tmp_path / "nave")
    assert ruta_ses.exists() and str(ruta_ses).endswith(".pontem.json")

    win2 = MainWindow()
    qtbot.addWidget(win2)
    ok = win2.cargar_archivo_sesion(
        ruta_ses,
        cost_client=ses["cost_client"],
        apu_provider=ses["apu_provider"],
        reconectar_bd=False,
    )
    assert ok
    assert win2.inp_proyecto.text() == "NAVE INDUSTRIAL NORTE"
    assert win2.inp_cliente.text() == "CONSTRUCTORA NORTE"
    assert win2.correcciones["CIM-01"]["pu_manual"] == 615.5
    assert abs(win2.estado_derivado["totales"]["gran_total"] - total_orig) < 0.01


def test_dialogo_apu_concepto_b21(qtbot):
    ses = _sesion_fake()
    win = MainWindow()
    qtbot.addWidget(win)
    win.cargar_sesion_analizada(ses, "ejemplo.xlsx")

    tok = "CIM-02"
    res = win._resultado_por_token(tok)
    dlg = ApuConceptoDialog(
        token=tok,
        resultado=res,
        apu_actual=win.estado_derivado["apus"][tok],
        apu_original=win.estado_derivado["apus_originales"][tok],
        proyecto=PROYECTO,
        pu_efectivo_actual=350.0,
    )
    qtbot.addWidget(dlg)
    assert dlg.model_apu.rowCount() == 3

    col_costo = list(dlg.model_apu.dataframe().columns).index("Costo unit.")
    assert dlg.model_apu.setData(dlg.model_apu.index(0, col_costo), "25.5", Qt.EditRole)
    dlg.chk_pu.setChecked(True)
    dlg.sp_pu.setValue(410.0)
    dlg._aceptar()

    assert "0" in dlg.lineas_resultado
    assert dlg.lineas_resultado["0"]["costo"] == 25.5
    assert dlg.usar_pu_resultado is True
    assert dlg.pu_resultado == 410.0


def test_dialogo_catalogo_y_locales(qtbot):
    ses = _sesion_fake()
    dlg_cat = CatalogoDialog(
        resultado=ses["resultados"][-1],
        cost_client=ses["cost_client"],
        proyecto=PROYECTO,
    )
    qtbot.addWidget(dlg_cat)
    dlg_cat.inp_q.setText("Muro de block")
    dlg_cat.chk_misma_uni.setChecked(False)
    dlg_cat._buscar_catalogo()
    assert dlg_cat.model_cand.rowCount() >= 1
    dlg_cat.tbl_cand.selectRow(0)
    dlg_cat._aplicar_seleccionado()
    assert dlg_cat.clave_elegida == "CAT-002"

    dlg_loc = LocalDataDialog()
    qtbot.addWidget(dlg_loc)
    dlg_loc.close()


def test_dialogo_apu_lab_guardrails_staging(qtbot, tmp_path):
    db_staging = tmp_path / "costos_staging.db"
    res = {"id_entrada": "EXT-01", "concepto_entrada": "Muro prueba", "unidad_entrada": "M2"}

    dlg_rev = ApuLabDialog(
        token="EXT-01",
        resultado=res,
        datos_borrador={
            "borrador_codigo": "BR-QT-1",
            "clave_concepto": "PRE-QT-1",
            "estado": "en_revision",
            "componentes": [],
        },
        staging_db=db_staging,
    )
    qtbot.addWidget(dlg_rev)
    assert not dlg_rev.btn_staging.isEnabled()

    dlg_ok = ApuLabDialog(
        token="EXT-01",
        resultado=res,
        datos_borrador={
            "borrador_codigo": "BR-QT-2",
            "clave_concepto": "PRE-QT-2",
            "estado": "aprobado",
            "componentes": [
                {"tipo": "material", "clave": "MAT-1", "descripcion": "Cemento", "unidad": "KG", "cantidad": 10.0}
            ],
        },
        staging_db=db_staging,
    )
    qtbot.addWidget(dlg_ok)
    assert dlg_ok.btn_staging.isEnabled()
    assert dlg_ok.model_comp.rowCount() == 1

    from src.sesion_service import promover_borrador_a_staging
    r_stg = promover_borrador_a_staging(
        dlg_ok.datos_borrador,
        aprobado_por="Ing. Qt",
        staging_db=db_staging,
        usar_cli_apu=False,
    )
    assert r_stg["ok"] and r_stg["estado_staging"] == "en_staging"
    assert len(listar_propuestas_staging(db_staging)) == 1
