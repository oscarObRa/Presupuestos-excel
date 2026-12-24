"""
main_window.py
==============
Ventana principal PySide6 del Presupuestador PONTEM (Fase 4).

Consume únicamente la capa de servicios (`src/sesion_service.py`), el modelo de
sesión (`src/workbench.py`), el validador (`src/validador.py`) y los clientes
de `PU_LAB` / `staging_client.py`. No duplica reglas de negocio ni expone
umbrales configurables (política fija B-23: 75/65/35 y piso IA 60 %).
"""

from __future__ import annotations

import shutil
import tempfile
from datetime import date
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QTabWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from src.apu_headless_client import generar as apu_generar, mensaje_error as apu_error
from src.costeo_client import descubrir_repo_costeo
from src.llm import ClienteLLM, cargar_config_llm
from src.matcher import PISO_BUSQUEDA, UMBRAL_CONFIRMADO, UMBRAL_PREFERENTE
from src.sesion_service import (
    actualizar_correccion,
    calcular_estado_sesion,
    generar_borrador_propuesta,
    guardar_apu_en_correcciones,
    lineas_desde_tabla_apu,
    recomparar_sesion,
)
from src.staging_client import listar_propuestas_staging, ruta_staging_db
from src.ui_qt.models import ApuTableModel, DataFrameTableModel, RevisionTableModel
from src.ui_qt.workers import AnalisisWorker, ExportarWorker, FuncionWorker
from src.validador import formatear_reporte, validar_libro
from src.workbench import (
    ESTADOS_PENDIENTES,
    construir_vista_previa,
    tabla_desglose,
    tabla_revision,
)

RAIZ = Path(__file__).resolve().parents[2]


class MainWindow(QMainWindow):
    """Workbench de escritorio PySide6 sobre `sesion_service`."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Presupuestador PONTEM · Escritorio (PySide6)")
        self.resize(1320, 820)

        # Estado de sesión (análogo a session_state en app.py)
        self.archivo_path: Optional[Path] = None
        self.conceptos: list[dict] = []
        self.resultados_base: list[dict] = []
        self.tokens: list[str] = []
        self.correcciones: dict[str, dict] = {}
        self.cost_client = None
        self.apu_provider = None
        self.matcher = None
        self.estado_derivado: dict[str, Any] = {}
        self.vista_carpeta: Optional[Path] = None
        self.vista_path: Optional[Path] = None
        self.apu_borradores: dict[str, dict] = {}
        self._workers: list = []

        self._llm_cfg = cargar_config_llm(str(RAIZ / "config.yaml"))
        self._llm = ClienteLLM(self._llm_cfg)

        self._construir_ui()
        self._refrescar_staging()

    # ------------------------------------------------------------------
    # Construcción de la UI
    # ------------------------------------------------------------------
    def _construir_ui(self):
        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)

        # --- Barra superior de acciones ---
        top = QHBoxLayout()
        self.btn_abrir = QPushButton("Abrir .xlsx...")
        self.btn_abrir.clicked.connect(self._accion_abrir)
        self.btn_recomparar = QPushButton("Volver a comparar")
        self.btn_recomparar.setEnabled(False)
        self.btn_recomparar.clicked.connect(self._accion_recomparar)
        self.btn_validar = QPushButton("Validar vista previa")
        self.btn_validar.setEnabled(False)
        self.btn_validar.clicked.connect(self._accion_validar)
        self.btn_exportar = QPushButton("Exportar Excel + PDF")
        self.btn_exportar.setEnabled(False)
        self.btn_exportar.clicked.connect(self._accion_exportar)
        self.btn_propuesta = QPushButton("Borrador propuesta JSON")
        self.btn_propuesta.setEnabled(False)
        self.btn_propuesta.clicked.connect(self._accion_propuesta)

        self.chk_ia = QCheckBox("Usar IA (dudosos/sin coincidencia)")
        self.chk_ia.setEnabled(self._llm.disponible)
        self.chk_ia.setToolTip(self._llm.estado())
        self.chk_formulas_vivas = QCheckBox("PU fórmulas vivas")
        self.chk_formulas_vivas.setChecked(True)
        self.chk_formulas_vivas.toggled.connect(lambda _: self._refrescar_vistas())

        for w in (
            self.btn_abrir, self.btn_recomparar, self.btn_validar,
            self.btn_exportar, self.btn_propuesta,
            self.chk_ia, self.chk_formulas_vivas,
        ):
            top.addWidget(w)
        top.addStretch()
        root.addLayout(top)

        # --- Parámetros del proyecto (sin slider de umbral: política fija B-23) ---
        meta = QHBoxLayout()
        self.inp_proyecto = QLineEdit("PROYECTO DE CONSTRUCCIÓN")
        self.inp_cliente = QLineEdit("CLIENTE, S.A. DE C.V.")
        self.inp_repo = QLineEdit(str(descubrir_repo_costeo(RAIZ) or (RAIZ.parent / "costeo")))
        self.sp_ind_c = self._spin_pct(0.14)
        self.sp_ind_o = self._spin_pct(0.05)
        self.sp_fin = self._spin_pct(0.0135, decimales=4)
        self.sp_util = self._spin_pct(0.08)
        self.sp_iva = self._spin_pct(0.16)

        for lbl, widget in (
            ("Proyecto:", self.inp_proyecto),
            ("Cliente:", self.inp_cliente),
            ("Ind.C:", self.sp_ind_c),
            ("Ind.O:", self.sp_ind_o),
            ("Fin:", self.sp_fin),
            ("Util:", self.sp_util),
            ("IVA:", self.sp_iva),
        ):
            meta.addWidget(QLabel(lbl))
            meta.addWidget(widget)
        root.addLayout(meta)

        lbl_regla = QLabel(
            f"Regla fija (B-23): ≥{UMBRAL_CONFIRMADO}% confirmado · "
            f"{UMBRAL_PREFERENTE}–{UMBRAL_CONFIRMADO}% preferente · "
            f"{PISO_BUSQUEDA}% piso · IA mín. 60% · {self._llm.estado()}"
        )
        lbl_regla.setStyleSheet("color: #555; font-size: 11px;")
        root.addWidget(lbl_regla)

        # --- Pestañas principales ---
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        self._construir_tab_revision()
        self._construir_tab_presupuesto()
        self._construir_tab_apu()
        self._construir_tab_validacion()
        self._construir_tab_staging()

        # --- Barra de estado + progreso ---
        self.progress = QProgressBar()
        self.progress.setMaximumWidth(240)
        self.progress.setVisible(False)
        self.statusBar().addPermanentWidget(self.progress)
        self.statusBar().showMessage("Listo. Abre un archivo .xlsx para comenzar.")

    def _spin_pct(self, valor: float, decimales: int = 2) -> QDoubleSpinBox:
        sp = QDoubleSpinBox()
        sp.setRange(0.0, 1.0)
        sp.setDecimals(decimales)
        sp.setSingleStep(0.01 if decimales == 2 else 0.001)
        sp.setValue(valor)
        sp.setMaximumWidth(80)
        sp.valueChanged.connect(lambda _: self._refrescar_vistas())
        return sp

    def _construir_tab_revision(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        filtros = QHBoxLayout()
        self.cmb_segmento = QComboBox()
        self.cmb_segmento.addItems(["Pendientes", "Resueltos", "Todos"])
        self.cmb_segmento.currentTextChanged.connect(lambda _: self._refrescar_tabla_revision())
        self.inp_buscar = QLineEdit()
        self.inp_buscar.setPlaceholderText("Filtrar por id, concepto o clave...")
        self.inp_buscar.textChanged.connect(lambda _: self._refrescar_tabla_revision())
        self.lbl_kpis_rev = QLabel("Sin datos")
        filtros.addWidget(QLabel("Cola:"))
        filtros.addWidget(self.cmb_segmento)
        filtros.addWidget(self.inp_buscar, 1)
        filtros.addWidget(self.lbl_kpis_rev)
        lay.addLayout(filtros)

        self.model_rev = RevisionTableModel(parent=self)
        self.model_rev.celda_editada.connect(self._on_revision_editada)
        self.tbl_rev = QTableView()
        self.tbl_rev.setModel(self.model_rev)
        self.tbl_rev.setSelectionBehavior(QTableView.SelectRows)
        self.tbl_rev.setSelectionMode(QTableView.SingleSelection)
        self.tbl_rev.setAlternatingRowColors(True)
        lay.addWidget(self.tbl_rev, 1)

        acc = QHBoxLayout()
        btn_ok = QPushButton("Marcar confirmado")
        btn_ok.clicked.connect(lambda: self._accion_fila_rev(estado="confirmado"))
        btn_quitar = QPushButton("Quitar match ($0)")
        btn_quitar.clicked.connect(lambda: self._accion_fila_rev(clave="", pu_manual=None, estado="sin_match"))
        btn_reset = QPushButton("Restaurar automático")
        btn_reset.clicked.connect(self._accion_reset_fila)
        btn_apu = QPushButton("Completar con Apu (PU_LAB)")
        btn_apu.clicked.connect(self._accion_completar_apu)
        for b in (btn_ok, btn_quitar, btn_reset, btn_apu):
            acc.addWidget(b)
        acc.addStretch()
        lay.addLayout(acc)

        self.tabs.addTab(w, "Revisión")

    def _construir_tab_presupuesto(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        self.lbl_totales = QLabel("Subtotal: $0.00 · IVA: $0.00 · Gran Total: $0.00")
        self.lbl_totales.setStyleSheet("font-weight: bold; font-size: 13px;")
        lay.addWidget(self.lbl_totales)
        self.model_pres = DataFrameTableModel(parent=self)
        self.tbl_pres = QTableView()
        self.tbl_pres.setModel(self.model_pres)
        self.tbl_pres.setAlternatingRowColors(True)
        lay.addWidget(self.tbl_pres, 1)
        self.tabs.addTab(w, "Presupuesto")

    def _construir_tab_apu(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        bar = QHBoxLayout()
        self.cmb_apu = QComboBox()
        self.cmb_apu.currentIndexChanged.connect(lambda _: self._refrescar_tabla_apu())
        btn_rest = QPushButton("Restaurar desglose original")
        btn_rest.clicked.connect(self._accion_restaurar_apu)
        bar.addWidget(QLabel("Concepto con APU:"))
        bar.addWidget(self.cmb_apu, 1)
        bar.addWidget(btn_rest)
        lay.addLayout(bar)

        self.model_apu = ApuTableModel(parent=self)
        self.model_apu.celda_editada.connect(self._on_apu_editado)
        self.tbl_apu = QTableView()
        self.tbl_apu.setModel(self.model_apu)
        self.tbl_apu.setAlternatingRowColors(True)
        lay.addWidget(self.tbl_apu, 1)
        self.tabs.addTab(w, "APU")

    def _construir_tab_validacion(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        self.txt_validacion = QPlainTextEdit()
        self.txt_validacion.setReadOnly(True)
        lay.addWidget(self.txt_validacion, 1)
        self.tabs.addTab(w, "Validación")

    def _construir_tab_staging(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        bar = QHBoxLayout()
        self.lbl_staging = QLabel()
        btn_ref = QPushButton("Actualizar staging SQL")
        btn_ref.clicked.connect(self._refrescar_staging)
        bar.addWidget(self.lbl_staging, 1)
        bar.addWidget(btn_ref)
        lay.addLayout(bar)

        self.model_staging = DataFrameTableModel(parent=self)
        self.tbl_staging = QTableView()
        self.tbl_staging.setModel(self.model_staging)
        lay.addWidget(self.tbl_staging, 1)
        self.tabs.addTab(w, "Staging SQL")

    # ------------------------------------------------------------------
    # Datos del proyecto y helpers
    # ------------------------------------------------------------------
    def proyecto_actual(self) -> dict:
        return {
            "nombre": self.inp_proyecto.text().strip() or "PROYECTO",
            "clave": (self.archivo_path.stem if self.archivo_path else "PROYECTO"),
            "cliente": self.inp_cliente.text().strip(),
            "fecha": date.today().isoformat(),
            "cotizacion": "COT-001",
            "revision": "R01",
            "indirectos_campo": float(self.sp_ind_c.value()),
            "indirectos_oficina": float(self.sp_ind_o.value()),
            "financiamiento": float(self.sp_fin.value()),
            "utilidad": float(self.sp_util.value()),
            "iva": float(self.sp_iva.value()),
        }

    def _usar_pu_oficial(self) -> bool:
        return not self.chk_formulas_vivas.isChecked()

    def _token_seleccionado(self) -> Optional[str]:
        idx = self.tbl_rev.currentIndex()
        if not idx.isValid():
            return None
        tok = self.model_rev.token_en_fila(idx.row())
        return str(tok) if tok is not None else None

    # ------------------------------------------------------------------
    # Acciones
    # ------------------------------------------------------------------
    def _accion_abrir(self):
        ruta, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo de entrada (.xlsx)", "", "Excel (*.xlsx)"
        )
        if not ruta:
            return
        self.archivo_path = Path(ruta)
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self.btn_abrir.setEnabled(False)
        worker = AnalisisWorker(
            self.archivo_path,
            repo_path=self.inp_repo.text().strip() or None,
            usar_ia=self.chk_ia.isChecked(),
            llm_cliente=self._llm if self.chk_ia.isChecked() else None,
            llm_cfg=self._llm_cfg,
            parent=self,
        )
        worker.paso.connect(self.statusBar().showMessage)
        worker.progreso_ia.connect(self._on_progreso_ia)
        worker.completado.connect(self._on_analisis_ok)
        worker.error.connect(self._on_analisis_error)
        worker.finished.connect(lambda: self._liberar_worker(worker))
        self._workers.append(worker)
        worker.start()

    def _on_progreso_ia(self, etapa: str, actual: int, total: int):
        self.progress.setRange(0, max(1, total))
        self.progress.setValue(actual)
        self.statusBar().showMessage(f"IA ({etapa}): lote {actual}/{total}")

    def _on_analisis_ok(self, res: dict):
        self.progress.setVisible(False)
        self.btn_abrir.setEnabled(True)
        self.conceptos = res["conceptos"]
        self.resultados_base = res["resultados"]
        self.tokens = res["tokens"]
        self.correcciones = res["correcciones"]
        self.cost_client = res["cost_client"]
        self.apu_provider = res["apu_provider"]
        self.matcher = res["matcher"]
        for b in (self.btn_recomparar, self.btn_validar, self.btn_exportar, self.btn_propuesta):
            b.setEnabled(True)
        self._refrescar_vistas()
        self.statusBar().showMessage(
            f"Cargado: {self.archivo_path.name if self.archivo_path else ''} "
            f"({len(self.conceptos)} conceptos)"
        )
        if res.get("ia_error"):
            QMessageBox.warning(self, "IA", str(res["ia_error"]))

    def _on_analisis_error(self, msg: str):
        self.progress.setVisible(False)
        self.btn_abrir.setEnabled(True)
        QMessageBox.critical(self, "Error en análisis", msg)
        self.statusBar().showMessage("Error en análisis.")

    def _accion_recomparar(self):
        if not self.conceptos or self.matcher is None:
            return
        recomp = recomparar_sesion(self.conceptos, self.matcher.cliente, self.correcciones)
        self.matcher = recomp["matcher"]
        self.resultados_base = recomp["resultados"]
        self.tokens = recomp["tokens"]
        self.correcciones = recomp["correcciones"]
        self._refrescar_vistas()
        self.statusBar().showMessage("Conceptos re-comparados con regla fija.")

    def _on_revision_editada(self, tok, columna: str, valor):
        self.correcciones = actualizar_correccion(self.correcciones, str(tok), **{columna: valor})
        self._refrescar_vistas()

    def _accion_fila_rev(self, **cambios):
        tok = self._token_seleccionado()
        if not tok:
            return
        self.correcciones = actualizar_correccion(self.correcciones, tok, **cambios)
        self._refrescar_vistas()

    def _accion_reset_fila(self):
        tok = self._token_seleccionado()
        if not tok:
            return
        corr = dict(self.correcciones)
        corr.pop(tok, None)
        self.correcciones = corr
        self._refrescar_vistas()

    def _accion_completar_apu(self):
        tok = self._token_seleccionado()
        if not tok or not self.estado_derivado:
            return
        res = next((r for r in self.estado_derivado["resultados"] if r.get("_token") == tok), None)
        if res is None:
            return
        concepto = str(res.get("concepto_entrada") or "")
        unidad = str(res.get("unidad_entrada") or "m2")
        self.statusBar().showMessage(f"Consultando Apu (PU_LAB) para {tok}...")
        worker = FuncionWorker(lambda: apu_generar(concepto, unidad), parent=self)

        def _ok(resp):
            if resp.get("ok"):
                data = resp.get("data") or {}
                self.apu_borradores[tok] = data
                QMessageBox.information(
                    self,
                    "Borrador Apu generado",
                    f"Borrador: {data.get('borrador_codigo')}\n"
                    f"Clave provisional: {data.get('clave_concepto')}\n"
                    f"Estado: {data.get('estado')}",
                )
            else:
                QMessageBox.warning(self, "Apu", apu_error(resp))
            self.statusBar().showMessage("Listo.")

        worker.completado.connect(_ok)
        worker.error.connect(lambda m: QMessageBox.critical(self, "Apu", m))
        worker.finished.connect(lambda: self._liberar_worker(worker))
        self._workers.append(worker)
        worker.start()

    def _on_apu_editado(self, _idx, _col: str, _val):
        tok = self.cmb_apu.currentData()
        if not tok or not self.estado_derivado:
            return
        apu_orig = self.estado_derivado["apus_originales"].get(tok)
        lineas = lineas_desde_tabla_apu(self.model_apu.dataframe(), apu_orig)
        pu_actual = (self.correcciones.get(tok) or {}).get("pu_manual")
        self.correcciones = guardar_apu_en_correcciones(
            self.correcciones, tok, lineas, pu_actual is not None, float(pu_actual or 0.0)
        )
        self._refrescar_vistas(mantener_apu=tok)

    def _accion_restaurar_apu(self):
        tok = self.cmb_apu.currentData()
        if not tok:
            return
        self.correcciones = actualizar_correccion(self.correcciones, tok, lineas=None)
        self._refrescar_vistas(mantener_apu=tok)

    def _accion_validar(self):
        if not self.estado_derivado:
            return
        if self.vista_carpeta:
            shutil.rmtree(self.vista_carpeta, ignore_errors=True)
        self.vista_carpeta = Path(tempfile.mkdtemp(prefix="pontem_qt_"))
        self.vista_path = construir_vista_previa(
            self.estado_derivado["resultados"],
            self.proyecto_actual(),
            ruta_plantilla=RAIZ / "plantillas" / "machote.xlsx",
            carpeta=self.vista_carpeta,
            apu_provider=self.apu_provider,
            correcciones=self.correcciones,
            tokens=self.tokens,
            usar_pu_oficial=self._usar_pu_oficial(),
        )
        rep = validar_libro(str(self.vista_path), recalcular=False)
        self.txt_validacion.setPlainText(formatear_reporte(rep))
        self.tabs.setCurrentIndex(3)

    def _accion_exportar(self):
        if not self.estado_derivado:
            return
        carpeta = QFileDialog.getExistingDirectory(self, "Carpeta de salida", str(RAIZ / "salidas"))
        if not carpeta:
            return
        self.statusBar().showMessage("Exportando Excel + PDF...")
        worker = ExportarWorker(
            {
                "ruta_plantilla": RAIZ / "plantillas" / "machote.xlsx",
                "proyecto": self.proyecto_actual(),
                "resultados": self.estado_derivado["resultados"],
                "correcciones": self.correcciones,
                "tokens": self.tokens,
                "carpeta_salida": carpeta,
                "apu_provider": self.apu_provider,
                "usar_pu_oficial": self._usar_pu_oficial(),
                "generar_pdf": True,
            },
            parent=self,
        )

        def _ok(res: dict):
            msg = f"Excel: {res['xlsx']}"
            if res.get("pdf"):
                msg += f"\nPDF: {res['pdf']}"
            elif res.get("pdf_error"):
                msg += f"\nAviso PDF: {res['pdf_error']}"
            QMessageBox.information(self, "Exportación completa", msg)
            self.statusBar().showMessage("Exportación completa.")

        worker.completado.connect(_ok)
        worker.error.connect(lambda m: QMessageBox.critical(self, "Error al exportar", m))
        worker.finished.connect(lambda: self._liberar_worker(worker))
        self._workers.append(worker)
        worker.start()

    def _accion_propuesta(self):
        if not self.estado_derivado:
            return
        res = generar_borrador_propuesta(
            resultados=self.estado_derivado["resultados"],
            resultados_base=self.resultados_base,
            tokens=self.tokens,
            correcciones=self.correcciones,
            apu_provider=self.apu_provider,
            proyecto=self.proyecto_actual(),
            presupuesto=self.archivo_path.name if self.archivo_path else "",
        )
        if res["ok"]:
            QMessageBox.information(self, "Propuesta local JSON", f"Guardada en:\n{res['ruta']}")
        else:
            QMessageBox.warning(self, "Propuesta inválida", " | ".join(res["errores"]))

    # ------------------------------------------------------------------
    # Refresco de vistas
    # ------------------------------------------------------------------
    def _refrescar_vistas(self, mantener_apu: Optional[str] = None):
        if not self.resultados_base:
            return
        self.estado_derivado = calcular_estado_sesion(
            self.resultados_base,
            self.correcciones,
            self.tokens,
            cost_client=self.cost_client,
            apu_provider=self.apu_provider,
            proyecto=self.proyecto_actual(),
            usar_pu_oficial=self._usar_pu_oficial(),
        )
        self._refrescar_tabla_revision()
        self.model_pres.actualizar(self.estado_derivado["df_pres"])
        tot = self.estado_derivado["totales"]
        self.lbl_totales.setText(
            f"Subtotal (sin IVA): ${tot['sin_iva']:,.2f}  ·  "
            f"IVA: ${tot['iva']:,.2f}  ·  "
            f"Gran Total (IVA incl.): ${tot['gran_total']:,.2f}"
        )

        # Poblar combo de APUs
        prev_tok = mantener_apu or self.cmb_apu.currentData()
        self.cmb_apu.blockSignals(True)
        self.cmb_apu.clear()
        for tok in self.estado_derivado["apus"]:
            res = next((r for r in self.estado_derivado["resultados"] if r.get("_token") == tok), {})
            self.cmb_apu.addItem(f"{res.get('id_entrada', tok)} · {res.get('clave_sugerida', '')}", tok)
        if prev_tok is not None:
            idx = self.cmb_apu.findData(prev_tok)
            if idx >= 0:
                self.cmb_apu.setCurrentIndex(idx)
        self.cmb_apu.blockSignals(False)
        self._refrescar_tabla_apu()

    def _refrescar_tabla_revision(self):
        if not self.estado_derivado:
            return
        df = tabla_revision(
            self.estado_derivado["resultados"],
            self.tokens,
            apus=self.estado_derivado["apus"],
            proyecto=self.proyecto_actual(),
            usar_pu_oficial=self._usar_pu_oficial(),
        )
        seg = self.cmb_segmento.currentText()
        if seg == "Pendientes":
            df = df[df["estado"].isin(ESTADOS_PENDIENTES)]
        elif seg == "Resueltos":
            df = df[~df["estado"].isin(ESTADOS_PENDIENTES)]
        q = self.inp_buscar.text().strip().lower()
        if q:
            mask = (
                df["id"].astype(str).str.lower().str.contains(q, na=False)
                | df["concepto"].astype(str).str.lower().str.contains(q, na=False)
                | df["clave"].astype(str).str.lower().str.contains(q, na=False)
            )
            df = df[mask]
        self.model_rev.actualizar(df)
        res = self.estado_derivado["resumen"]
        self.lbl_kpis_rev.setText(
            f"Pendientes: {res['pendientes']} · Resueltos: {res['resueltos']} · Total: {res['total']}"
        )

    def _refrescar_tabla_apu(self):
        tok = self.cmb_apu.currentData()
        if not tok or not self.estado_derivado:
            self.model_apu.actualizar(pd.DataFrame())
            return
        apu = self.estado_derivado["apus"].get(tok)
        if not apu:
            self.model_apu.actualizar(pd.DataFrame())
            return
        self.model_apu.actualizar(tabla_desglose(apu, self.proyecto_actual()))

    def _refrescar_staging(self):
        ruta = ruta_staging_db()
        if not ruta:
            self.lbl_staging.setText("Staging SQL: define PONTEM_STAGING_DB para consultar costos_staging.db.")
            self.model_staging.actualizar(pd.DataFrame())
            return
        filas = listar_propuestas_staging(ruta)
        self.lbl_staging.setText(f"Staging SQL: {ruta} ({len(filas)} propuesta(s))")
        self.model_staging.actualizar(pd.DataFrame(filas))

    def _liberar_worker(self, worker):
        if worker in self._workers:
            self._workers.remove(worker)
        worker.deleteLater()

    def closeEvent(self, event):
        if self.vista_carpeta:
            shutil.rmtree(self.vista_carpeta, ignore_errors=True)
        if self.apu_provider is not None and hasattr(self.apu_provider, "canonico"):
            try:
                self.apu_provider.canonico.cerrar()
            except Exception:
                pass
        super().closeEvent(event)
