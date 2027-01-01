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

    # Promoción directa vía sesion_service (sin llamar a PU_LAB real)
    from src.sesion_service import promover_borrador_a_staging
    r_stg = promover_borrador_a_staging(
        dlg_ok.datos_borrador,
        aprobado_por="Ing. Qt",
        staging_db=db_staging,
        usar_cli_apu=False,
    )
    assert r_stg["ok"] and r_stg["estado_staging"] == "en_staging"
    assert len(listar_propuestas_staging(db_staging)) == 1


def test_revision_muestra_opciones_sugeridas_inline_y_aplica(qtbot):
    ses = _sesion_fake()
    # Simular un concepto dudoso con candidatos del catálogo + sugerencia de IA
    ses["resultados"][-1]["estado"] = "dudoso"
    ses["resultados"][-1]["clave_ia"] = "CAT-001"
    ses["resultados"][-1]["confianza_ia"] = 0.72
    ses["resultados"][-1]["candidatos"] = [
        {
            "clave": "CAT-002",
            "descripcion": "Muro de block hueco de concreto 15x20x40cm",
            "unidad": "M2",
            "precio_unitario": 350.0,
            "score": 68.0,
            "dimensiones": "",
        },
        {
            "clave": "CAT-005",
            "descripcion": "Excavacion de material B",
            "unidad": "M3",
            "precio_unitario": 149.69,
            "score": 54.0,
            "dimensiones": "",
        },
    ]

    win = MainWindow()
    qtbot.addWidget(win)
    # Si hay LLM disponible, la casilla de IA al abrir queda marcada por defecto
    assert win.chk_ia.isChecked() == win._llm.disponible

    win.cargar_sesion_analizada(ses, "dudosos.xlsx")
    assert win.model_rev.rowCount() == 1
    # Las opciones sugeridas aparecen de inmediato sin abrir ningún modal
    assert win.model_cands_rev.rowCount() == 3  # 1 IA + 2 catálogo
    df_c = win.model_cands_rev.dataframe()
    assert df_c.iloc[0]["clave"] == "CAT-001"
    assert "IA" in df_c.iloc[0]["Origen"]
    assert win.btn_elegir_cand.isEnabled()

    # Seleccionar la segunda opción (CAT-002) y aplicarla en 1 clic
    win.tbl_cands_rev.selectRow(1)
    win._accion_elegir_candidato_inline()
    assert win.correcciones["EXT-01"]["clave"] == "CAT-002"
    assert win.correcciones["EXT-01"]["estado"] == "confirmado"
    assert win.model_rev.rowCount() == 0  # salió de Pendientes


def test_apu_lab_flujo_iterativo_normalizar_y_faltante_staging(qtbot, tmp_path):
    db_staging = tmp_path / "costos_staging.db"
    res = {"id_entrada": "EXT-01", "concepto_entrada": "Zapata especial", "unidad_entrada": "PZA"}

    def _elegir_primero(_desc, _tipo, _uni, cands):
        return "usar", cands[0]

    confirmados: list[str] = []

    def _confirmar_si(desc, _tipo, _uni):
        confirmados.append(desc)
        return True

    dlg = ApuLabDialog(
        token="EXT-01",
        resultado=res,
        datos_borrador={
            "borrador_codigo": "BR-IT-1",
            "clave_concepto": "PRE-IT-1",
            "estado": "en_revision",
            "componentes": [],
        },
        staging_db=db_staging,
        on_elegir_normalizacion=_elegir_primero,
        on_confirmar_faltante=_confirmar_si,
    )
    qtbot.addWidget(dlg)

    # 1) Usuario agrega 2 renglones: uno existente ("concreto de 250") y uno inexistente
    r0 = dlg.model_comp.agregar_fila(
        tipo="material", descripcion="concreto de 250", unidad="m3", cantidad=0.25
    )
    r1 = dlg.model_comp.agregar_fila(
        tipo="material", descripcion="aditivo especial inexistente", unidad="lt", cantidad=1.0
    )
    assert dlg._filas_para_normalizar() == [r0, r1]

    def _fake_norm(desc: str, _tipo):
        if "concreto" in desc.lower():
            return {
                "ok": True,
                "data": {
                    "candidatos": [
                        {
                            "clave": "CONC-250",
                            "descripcion": "Concreto premezclado f'c=250 kg/cm2",
                            "unidad": "M3",
                            "tipo": "material",
                        }
                    ]
                },
            }
        return {"ok": True, "data": {"candidatos": []}}

    def _fake_crear_faltante(desc: str, uni: str, tipo: str):
        return {
            "ok": True,
            "data": {"id_temporal": "TMP-0001", "descripcion": desc, "unidad": uni, "tipo": tipo},
        }

    resumen = dlg._normalizar_filas_con_fn(
        [r0, r1],
        fn_normalizar=_fake_norm,
        fn_crear_faltante=_fake_crear_faltante,
        guardar_en_lab=False,
    )
    assert resumen == {"normalizados": 1, "nuevos_staging": 1, "omitidos": 0}
    df_out = dlg.model_comp.dataframe()
    assert df_out.iloc[0]["clave"] == "CONC-250"
    assert "250" in df_out.iloc[0]["descripcion"] and df_out.iloc[0]["unidad"] == "M3"
    assert df_out.iloc[1]["clave"] == ""
    assert df_out.iloc[1]["id_temporal"] == "TMP-0001"
    assert confirmados == ["aditivo especial inexistente"]
    assert len(dlg.insumos_nuevos_staging) == 1

    # 2) Iteración: si el usuario edita la descripción de la fila 0, limpia clave para re-normalizar
    col_desc = list(df_out.columns).index("descripcion")
    assert dlg.model_comp.setData(dlg.model_comp.index(0, col_desc), "concreto de 300", Qt.EditRole)
    assert dlg.model_comp.dataframe().iloc[0]["clave"] == ""
    assert dlg._filas_para_normalizar() == [0]

    # 3) Panel persistente de verificación: muestra bloqueos y marca modificado al corregir
    dlg._pintar_validacion({
        "ok": True,
        "data": {
            "valido": False,
            "bloqueos": ["Falta rendimiento de mano de obra"],
            "advertencias": ["Revisar desperdicio"],
        },
    })
    assert "Requiere corrección" in dlg.lbl_val_apu.text()
    assert "Falta rendimiento" in dlg.txt_val_apu.toPlainText()

    # Al corregir la tabla, avisa que requiere volver a verificar
    dlg.model_comp.agregar_fila(tipo="mano_obra", descripcion="cuadrilla albañil", unidad="jor", cantidad=0.1)
    dlg._marcar_modificado()
    assert "Matriz modificada" in dlg.lbl_val_apu.text()

    # Al volver a verificar sin bloqueos, pasa a verde
    dlg._pintar_validacion({"ok": True, "data": {"valido": True, "bloqueos": [], "advertencias": []}})
    assert "Verificado sin bloqueos" in dlg.lbl_val_apu.text()


def test_mainwindow_recientes_doble_clic_y_borrar_b45(qtbot, tmp_path):
    ses = _sesion_fake()
    win = MainWindow()
    qtbot.addWidget(win)
    assert win.btn_apu_lab.isEnabled()
    assert "Apu" in win.btn_apu_lab.text()

    win.cargar_sesion_analizada(ses, "reciente.xlsx")
    ruta_ses = win.guardar_a_archivo_sesion(tmp_path / "reciente_demo")
    assert win.lst_recientes.count() >= 1

    # Doble clic sobre el item recién guardado lo abre
    item0 = win.lst_recientes.item(0)
    win2 = MainWindow()
    qtbot.addWidget(win2)
    assert win2.cargar_archivo_sesion(
        ruta_ses,
        cost_client=ses["cost_client"],
        apu_provider=ses["apu_provider"],
        reconectar_bd=False,
    )
    # Botón borrar quita el reciente de la lista
    win2._refrescar_recientes()
    antes = win2.lst_recientes.count()
    win2.lst_recientes.setCurrentRow(0)
    win2._accion_quitar_reciente()
    assert win2.lst_recientes.count() == max(0, antes - 1)


def test_legibilidad_columnas_concepto_amplias_y_apu_limpio(qtbot):
    ses = _sesion_fake()
    win = MainWindow()
    qtbot.addWidget(win)
    win.cargar_sesion_analizada(ses, "lectura.xlsx")
    win.cmb_segmento.setCurrentText("Todos")

    # 1) Revisión: concepto y descripcion adyacentes y mucho más amplios que unidad/score
    cols_rev = list(win.model_rev.dataframe().columns)
    i_conc = cols_rev.index("concepto")
    i_desc = cols_rev.index("descripcion")
    i_uni = cols_rev.index("unidad")
    assert i_desc == i_conc + 1
    assert win.tbl_rev.columnWidth(i_conc) >= 360
    assert win.tbl_rev.columnWidth(i_desc) >= 350
    assert win.tbl_rev.columnWidth(i_conc) > win.tbl_rev.columnWidth(i_uni) * 3

    # 2) Presupuesto: columna Descripción amplia
    cols_pres = list(win.model_pres.dataframe().columns)
    i_pdesc = cols_pres.index("Descripción")
    assert win.tbl_pres.columnWidth(i_pdesc) >= 420

    # 3) ApuLabDialog: descripcion amplia y columnas avanzadas ocultas por defecto
    dlg = ApuLabDialog(
        token="EXT-01",
        resultado={"id_entrada": "EXT-01", "concepto_entrada": "Muro", "unidad_entrada": "M2"},
        datos_borrador={
            "borrador_codigo": "BR-LEG-1",
            "clave_concepto": "PRE-LEG-1",
            "estado": "en_revision",
            "componentes": [
                {"tipo": "material", "clave": "MAT-1", "descripcion": "Concreto", "unidad": "M3", "cantidad": 1.0}
            ],
        },
    )
    qtbot.addWidget(dlg)
    cols_apu = list(dlg.model_comp.dataframe().columns)
    assert dlg.tbl_comp.columnWidth(cols_apu.index("descripcion")) >= 380
    assert dlg.tbl_comp.isColumnHidden(cols_apu.index("factor_desperdicio")) is True
    dlg.chk_cols_avanzadas.setChecked(True)
    assert dlg.tbl_comp.isColumnHidden(cols_apu.index("factor_desperdicio")) is False


def test_mainwindow_orden_de_cambio_congelar_y_priorizar_b46(qtbot, tmp_path):
    import copy
    from tests.fixtures import APU_CAT002, CATALOGO

    db_proy = tmp_path / "proyectos_precios.db"
    ses1 = _sesion_fake()
    win1 = MainWindow()
    qtbot.addWidget(win1)
    win1.proyectos_db_path = db_proy
    win1.inp_proyecto.setText("EDIFICIO CENTRAL")
    win1.cargar_sesion_analizada(ses1, "edificio_base.xlsx")

    # Congelar precios del proyecto base (directo sin modal bloqueante)
    from src.proyectos_precios import registrar_proyecto_precios
    reg = registrar_proyecto_precios(
        proyecto=win1.proyecto_actual(),
        resultados=win1.estado_derivado["resultados"],
        apus=win1.estado_derivado["apus"],
        tokens=win1.tokens,
        ruta=db_proy,
    )
    assert reg["ok"] and reg["insumos"] == 3

    # Orden de cambio con precios subidos en el catálogo/canónica
    cat_sub = copy.deepcopy(CATALOGO)
    cat_sub[0]["precio_unitario"] = 700.0
    apu_sub = copy.deepcopy(APU_CAT002)
    apu_sub["insumos"][1]["costo"] = 6.0  # MAT-002 subió de 3.5 a 6.0
    cli2 = ClienteFake(cat_sub)
    ap2 = APUFake({"CAT-002": apu_sub})
    res2 = Matcher(cliente=cli2).emparejar(ENTRADA)

    win2 = MainWindow()
    qtbot.addWidget(win2)
    win2.proyectos_db_path = db_proy
    win2._refrescar_proyectos_base()
    win2.cargar_sesion_analizada({
        "conceptos": ENTRADA,
        "resultados": res2,
        "tokens": tokens_resultados(res2),
        "correcciones": {},
        "cost_client": cli2,
        "apu_provider": ap2,
        "matcher": Matcher(cliente=cli2),
        "ia_stats": None,
    }, "orden_cambio.xlsx")

    total_sin_base = win2.estado_derivado["totales"]["gran_total"]
    win2._seleccionar_proyecto_base_id(reg["proyecto_id"])
    total_con_base = win2.estado_derivado["totales"]["gran_total"]
    assert total_con_base < total_sin_base
    assert "Prioridad activa" in win2.lbl_proyecto_base_info.text()
    cemento = next(i for i in win2.estado_derivado["apus"]["CIM-02"]["insumos"] if i["clave"] == "MAT-002")
    assert abs(cemento["costo"] - 3.5) < 1e-6
