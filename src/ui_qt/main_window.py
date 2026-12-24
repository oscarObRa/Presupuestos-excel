"""
main_window.py
==============
Ventana principal PySide6 del Presupuestador PONTEM (Fase 4).

Consume únicamente la capa de servicios (`src/sesion_service.py`), el modelo de
sesión (`src/workbench.py`), el validador (`src/validador.py`) y los clientes
de `PU_LAB` / `staging_client.py`. No duplica reglas de negocio ni expone
umbrales configurables (política fija B-23: 75/65/35 y piso IA 60 %).

Pestañas:
  1. Revisión (cola Pendientes/Resueltos/Todos, filtro por partida y búsqueda,
     doble clic → modal APU B-21, candidatos/catálogo/alias B-18 y Apu PU_LAB).
  2. Presupuesto (totales en vivo B-28 y ajuste rápido de `PU local` B-19).
  3. APU (desglose editable + desglose CD/Ind/Fin/Util/PU de venta).
  4. Hojas del libro (vista previa real del .xlsx hoja por hoja con estado
     al día / desactualizado por firma de sesión).
  5. Validación (reporte estructurado de `src/validador.py`).
  6. Staging SQL (bandeja `costos_staging.db`, filtro por estado).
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
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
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

from src.costeo_client import descubrir_repo_costeo
from src.llm import CONFIANZA_MIN_IA, ClienteLLM, aplicar_sugerencias, cargar_config_llm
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
from src.ui_qt.dialogs import (
    ApuConceptoDialog,
    ApuLabDialog,
    CatalogoDialog,
    LocalDataDialog,
)
from src.ui_qt.models import (
    ApuTableModel,
    DataFrameTableModel,
    PresupuestoTableModel,
    RevisionTableModel,
)
from src.ui_qt.workers import AnalisisWorker, ExportarWorker, FuncionWorker
from src.validador import formatear_reporte, validar_libro
from src.workbench import (
    ESTADOS_PENDIENTES,
    calcular_cd_apu,
    calcular_pu_apu,
    construir_vista_previa,
    leer_hojas,
    tabla_desglose,
    tabla_revision,
)

RAIZ = Path(__file__).resolve().parents[2]

APP_QSS = """
QMainWindow { background: #F7F9FC; }
QGroupBox {
    font-weight: bold;
    border: 1px solid #D5DCE4;
    border-radius: 5px;
    margin-top: 8px;
    padding-top: 6px;
    background: #FFFFFF;
}
QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; color: #243B53; }
QPushButton {
    padding: 5px 10px;
    border: 1px solid #BCCCDC;
    border-radius: 4px;
    background: #FFFFFF;
    color: #102A43;
}
QPushButton:hover { background: #EBF4FF; border-color: #627D98; }
QPushButton:disabled { color: #9FB3C8; background: #F0F4F8; }
QTableView {
    background: #FFFFFF;
    gridline-color: #E4E7EB;
    selection-background-color: #D6E4FF;
    selection-color: #102A43;
}
QHeaderView::section {
    background: #EEF2F7;
    padding: 4px 6px;
    border: 1px solid #D5DCE4;
    font-weight: bold;
    color: #243B53;
}
"""


class MainWindow(QMainWindow):
    """Workbench de escritorio PySide6 sobre `sesion_service`."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Presupuestador PONTEM · Escritorio (PySide6)")
        self.resize(1380, 860)

        # Estado de sesión (análogo a session_state en app.py)
        self.archivo_path: Optional[Path] = None
        self.conceptos: list[dict] = []
        self.resultados_base: list[dict] = []
        self.tokens: list[str] = []
        self.correcciones: dict[str, dict] = {}
        self.cost_client = None
        self.apu_provider = None
        self.matcher = None
        self.ia_stats: Optional[dict] = None
        self.estado_derivado: dict[str, Any] = {}

        # Vista previa real (.xlsx)
        self.vista_carpeta: Optional[Path] = None
        self.vista_path: Optional[Path] = None
        self.vista_firma: Optional[str] = None
        self.vista_hojas: dict[str, pd.DataFrame] = {}

        # Cache de borradores de Apu por token (B-34)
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
        root.setSpacing(6)

        # --- Barra superior de acciones ---
        top = QHBoxLayout()
        self.btn_abrir = QPushButton("Abrir .xlsx...")
        self.btn_abrir.clicked.connect(self._accion_abrir)
        self.btn_recomparar = QPushButton("Volver a comparar")
        self.btn_recomparar.setEnabled(False)
        self.btn_recomparar.clicked.connect(self._accion_recomparar)
        self.btn_correr_ia = QPushButton("Consultar IA (pendientes)")
        self.btn_correr_ia.setEnabled(False)
        self.btn_correr_ia.clicked.connect(self._accion_correr_ia)
        self.btn_actualizar_vista = QPushButton("Actualizar vista previa")
        self.btn_actualizar_vista.setEnabled(False)
        self.btn_actualizar_vista.clicked.connect(self._accion_actualizar_vista)
        self.btn_validar = QPushButton("Validar libro")
        self.btn_validar.setEnabled(False)
        self.btn_validar.clicked.connect(self._accion_validar)
        self.btn_exportar = QPushButton("Exportar Excel + PDF")
        self.btn_exportar.setEnabled(False)
        self.btn_exportar.clicked.connect(self._accion_exportar)
        self.btn_propuesta = QPushButton("Propuesta JSON")
        self.btn_propuesta.setEnabled(False)
        self.btn_propuesta.clicked.connect(self._accion_propuesta)
        self.btn_locales = QPushButton("Aprendizaje local")
        self.btn_locales.clicked.connect(self._accion_admin_locales)

        self.chk_ia = QCheckBox("IA al abrir")
        self.chk_ia.setEnabled(self._llm.disponible)
        self.chk_ia.setToolTip(self._llm.estado())
        self.chk_formulas_vivas = QCheckBox("PU fórmulas vivas")
        self.chk_formulas_vivas.setChecked(True)
        self.chk_formulas_vivas.toggled.connect(lambda _: self._refrescar_vistas())

        for w in (
            self.btn_abrir, self.btn_recomparar, self.btn_correr_ia,
            self.btn_actualizar_vista, self.btn_validar, self.btn_exportar,
            self.btn_propuesta, self.btn_locales,
            self.chk_ia, self.chk_formulas_vivas,
        ):
            top.addWidget(w)
        top.addStretch()
        root.addLayout(top)

        # --- Parámetros del proyecto (sin slider de umbral: política fija B-23) ---
        meta = QHBoxLayout()
        self.inp_proyecto = QLineEdit("PROYECTO DE CONSTRUCCIÓN")
        self.inp_cliente = QLineEdit("CLIENTE, S.A. DE C.V.")
        self.inp_cotizacion = QLineEdit("COT-001")
        self.inp_cotizacion.setMaximumWidth(95)
        self.inp_revision = QLineEdit("R01")
        self.inp_revision.setMaximumWidth(55)
        self.inp_repo = QLineEdit(str(descubrir_repo_costeo(RAIZ) or (RAIZ.parent / "costeo")))
        self.sp_ind_c = self._spin_pct(0.14)
        self.sp_ind_o = self._spin_pct(0.05)
        self.sp_fin = self._spin_pct(0.0135, decimales=4)
        self.sp_util = self._spin_pct(0.08)
        self.sp_iva = self._spin_pct(0.16)

        for lbl, widget in (
            ("Proyecto:", self.inp_proyecto),
            ("Cliente:", self.inp_cliente),
            ("Cot.:", self.inp_cotizacion),
            ("Rev.:", self.inp_revision),
            ("Ind.C:", self.sp_ind_c),
            ("Ind.O:", self.sp_ind_o),
            ("Fin:", self.sp_fin),
            ("Util:", self.sp_util),
            ("IVA:", self.sp_iva),
        ):
            meta.addWidget(QLabel(lbl))
            meta.addWidget(widget)
        root.addLayout(meta)

        sub = QHBoxLayout()
        self.lbl_regla = QLabel(
            f"Regla fija (B-23): ≥{UMBRAL_CONFIRMADO}% confirmado · "
            f"{UMBRAL_PREFERENTE}–{UMBRAL_CONFIRMADO}% preferente · "
            f"{PISO_BUSQUEDA}% piso · IA mín. 60% · {self._llm.estado()}"
        )
        self.lbl_regla.setStyleSheet("color: #486581; font-size: 11px;")
        self.lbl_fuente = QLabel("Fuente de costos: sin cargar")
        self.lbl_fuente.setStyleSheet("color: #243B53; font-size: 11px; font-weight: bold;")
        sub.addWidget(self.lbl_regla, 1)
        sub.addWidget(self.lbl_fuente)
        root.addLayout(sub)

        # --- Pestañas principales (6 pestañas con paridad total respecto a Streamlit) ---
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        self._construir_tab_revision()
        self._construir_tab_presupuesto()
        self._construir_tab_apu()
        self._construir_tab_hojas()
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
        sp.setMaximumWidth(76)
        sp.valueChanged.connect(lambda _: self._refrescar_vistas())
        return sp

    def _construir_tab_revision(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        filtros = QHBoxLayout()
        self.cmb_segmento = QComboBox()
        self.cmb_segmento.addItems(["Pendientes", "Resueltos", "Todos"])
        self.cmb_segmento.currentTextChanged.connect(lambda _: self._refrescar_tabla_revision())

        self.cmb_partida = QComboBox()
        self.cmb_partida.addItem("Todas las partidas")
        self.cmb_partida.currentTextChanged.connect(lambda _: self._refrescar_tabla_revision())

        self.inp_buscar = QLineEdit()
        self.inp_buscar.setPlaceholderText("Filtrar por id, concepto o clave...")
        self.inp_buscar.textChanged.connect(lambda _: self._refrescar_tabla_revision())

        self.lbl_kpis_rev = QLabel("Sin datos")
        self.lbl_kpis_rev.setStyleSheet("font-weight: bold; color: #102A43;")

        filtros.addWidget(QLabel("Cola:"))
        filtros.addWidget(self.cmb_segmento)
        filtros.addWidget(QLabel("Partida:"))
        filtros.addWidget(self.cmb_partida)
        filtros.addWidget(self.inp_buscar, 1)
        filtros.addWidget(self.lbl_kpis_rev)
        lay.addLayout(filtros)

        self.lbl_ia_stats = QLabel("")
        self.lbl_ia_stats.setStyleSheet("color: #334E68; font-size: 11px;")
        self.lbl_ia_stats.setVisible(False)
        lay.addWidget(self.lbl_ia_stats)

        self.model_rev = RevisionTableModel(parent=self)
        self.model_rev.celda_editada.connect(self._on_revision_editada)
        self.tbl_rev = QTableView()
        self.tbl_rev.setModel(self.model_rev)
        self.tbl_rev.setSelectionBehavior(QTableView.SelectRows)
        self.tbl_rev.setSelectionMode(QTableView.SingleSelection)
        self.tbl_rev.setAlternatingRowColors(True)
        self.tbl_rev.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.tbl_rev.doubleClicked.connect(self._on_doble_clic_revision)
        self.tbl_rev.selectionModel().currentRowChanged.connect(
            lambda cur, _prev: self._actualizar_detalle_fila(cur.row() if cur.isValid() else -1)
        )
        lay.addWidget(self.tbl_rev, 1)

        # Panel de detalle de la fila seleccionada
        self.lbl_detalle_rev = QLabel(
            "Doble clic en una fila para abrir su APU (B-21) o selecciona un concepto para ver detalle."
        )
        self.lbl_detalle_rev.setWordWrap(True)
        self.lbl_detalle_rev.setStyleSheet(
            "background:#F4F6F9; border:1px solid #D5DCE4; padding:6px; border-radius:4px;"
        )
        lay.addWidget(self.lbl_detalle_rev)

        acc = QHBoxLayout()
        self.btn_abrir_apu_modal = QPushButton("Abrir APU (doble clic)")
        self.btn_abrir_apu_modal.clicked.connect(self._accion_abrir_apu_modal)
        self.btn_catalogo = QPushButton("Candidatos / Catálogo / Alias")
        self.btn_catalogo.clicked.connect(self._accion_catalogo_dialog)
        self.btn_ok = QPushButton("Marcar confirmado")
        self.btn_ok.clicked.connect(lambda: self._accion_fila_rev(estado="confirmado"))
        self.btn_pend = QPushButton("Volver a pendientes")
        self.btn_pend.clicked.connect(lambda: self._accion_fila_rev(estado="dudoso"))
        self.btn_quitar = QPushButton("Quitar match ($0)")
        self.btn_quitar.clicked.connect(
            lambda: self._accion_fila_rev(clave="", pu_manual=None, estado="sin_match")
        )
        self.btn_reset = QPushButton("Restaurar automático")
        self.btn_reset.clicked.connect(self._accion_reset_fila)
        self.btn_apu_lab = QPushButton("Completar con Apu (PU_LAB)")
        self.btn_apu_lab.clicked.connect(self._accion_completar_apu)

        for b in (
            self.btn_abrir_apu_modal, self.btn_catalogo, self.btn_ok,
            self.btn_pend, self.btn_quitar, self.btn_reset, self.btn_apu_lab,
        ):
            acc.addWidget(b)
        acc.addStretch()
        lay.addLayout(acc)

        self.tabs.addTab(w, "Revisión")

    def _construir_tab_presupuesto(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        top = QHBoxLayout()
        self.lbl_totales = QLabel("Subtotal (sin IVA): $0.00 · IVA: $0.00 · Gran Total: $0.00")
        self.lbl_totales.setStyleSheet("font-weight: bold; font-size: 13px; color: #102A43;")
        lbl_tip = QLabel("Tip (B-19): edita la columna 'PU local' en cualquier fila; vacíala para restaurar catálogo/APU.")
        lbl_tip.setStyleSheet("color: #486581; font-size: 11px;")
        top.addWidget(self.lbl_totales)
        top.addStretch()
        top.addWidget(lbl_tip)
        lay.addLayout(top)

        self.model_pres = PresupuestoTableModel(parent=self)
        self.model_pres.celda_editada.connect(self._on_presupuesto_pu_editado)
        self.tbl_pres = QTableView()
        self.tbl_pres.setModel(self.model_pres)
        self.tbl_pres.setAlternatingRowColors(True)
        self.tbl_pres.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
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

        self.lbl_resumen_apu = QLabel("Selecciona un concepto con desglose APU.")
        self.lbl_resumen_apu.setStyleSheet(
            "background:#F4F6F9; border:1px solid #D5DCE4; padding:6px; border-radius:4px;"
        )
        lay.addWidget(self.lbl_resumen_apu)

        self.model_apu = ApuTableModel(parent=self)
        self.model_apu.celda_editada.connect(self._on_apu_editado)
        self.tbl_apu = QTableView()
        self.tbl_apu.setModel(self.model_apu)
        self.tbl_apu.setAlternatingRowColors(True)
        self.tbl_apu.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        lay.addWidget(self.tbl_apu, 1)
        self.tabs.addTab(w, "APU")

    def _construir_tab_hojas(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        bar = QHBoxLayout()
        self.cmb_hoja = QComboBox()
        self.cmb_hoja.currentTextChanged.connect(self._mostrar_hoja_libro)
        self.lbl_estado_vista = QLabel("Vista previa no generada todavía.")
        btn_gen = QPushButton("Generar / actualizar vista previa")
        btn_gen.clicked.connect(self._accion_actualizar_vista)
        bar.addWidget(QLabel("Hoja del libro:"))
        bar.addWidget(self.cmb_hoja)
        bar.addWidget(self.lbl_estado_vista, 1)
        bar.addWidget(btn_gen)
        lay.addLayout(bar)

        self.model_hoja = DataFrameTableModel(parent=self)
        self.tbl_hoja = QTableView()
        self.tbl_hoja.setModel(self.model_hoja)
        self.tbl_hoja.setAlternatingRowColors(True)
        lay.addWidget(self.tbl_hoja, 1)
        self.tabs.addTab(w, "Hojas del libro")

    def _construir_tab_validacion(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        bar = QHBoxLayout()
        self.lbl_val_resumen = QLabel("Ejecuta 'Validar libro' para revisar integridad de fórmulas y referencias.")
        btn_val = QPushButton("Ejecutar validación")
        btn_val.clicked.connect(self._accion_validar)
        bar.addWidget(self.lbl_val_resumen, 1)
        bar.addWidget(btn_val)
        lay.addLayout(bar)

        self.model_val = DataFrameTableModel(parent=self)
        self.tbl_val = QTableView()
        self.tbl_val.setModel(self.model_val)
        self.tbl_val.setMaximumHeight(240)
        lay.addWidget(self.tbl_val)

        self.txt_validacion = QPlainTextEdit()
        self.txt_validacion.setReadOnly(True)
        lay.addWidget(self.txt_validacion, 1)
        self.tabs.addTab(w, "Validación")

    def _construir_tab_staging(self):
        w = QWidget()
        lay = QVBoxLayout(w)
        bar = QHBoxLayout()
        self.lbl_staging = QLabel()
        self.cmb_stg_estado = QComboBox()
        self.cmb_stg_estado.addItems(["Todos", "pendiente", "aprobada", "rechazada", "importada"])
        self.cmb_stg_estado.currentTextChanged.connect(lambda _: self._refrescar_staging())
        btn_ref = QPushButton("Actualizar staging SQL")
        btn_ref.clicked.connect(self._refrescar_staging)
        bar.addWidget(self.lbl_staging, 1)
        bar.addWidget(QLabel("Estado:"))
        bar.addWidget(self.cmb_stg_estado)
        bar.addWidget(btn_ref)
        lay.addLayout(bar)

        self.model_staging = DataFrameTableModel(parent=self)
        self.tbl_staging = QTableView()
        self.tbl_staging.setModel(self.model_staging)
        self.tbl_staging.setAlternatingRowColors(True)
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
            "cotizacion": self.inp_cotizacion.text().strip() or "COT-001",
            "revision": self.inp_revision.text().strip() or "R01",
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

    def _resultado_por_token(self, tok: str) -> Optional[dict]:
        if not self.estado_derivado:
            return None
        return next(
            (r for r in self.estado_derivado["resultados"] if r.get("_token") == tok),
            None,
        )

    def cargar_sesion_analizada(self, res: dict, nombre_archivo: str = "") -> None:
        """Inyecta una sesión ya analizada (usado tras AnalisisWorker y en pruebas)."""
        self.conceptos = res["conceptos"]
        self.resultados_base = res["resultados"]
        self.tokens = res["tokens"]
        self.correcciones = dict(res.get("correcciones") or {})
        self.cost_client = res.get("cost_client")
        self.apu_provider = res.get("apu_provider")
        self.matcher = res.get("matcher")
        self.ia_stats = res.get("ia_stats")
        self.vista_firma = None
        self.vista_hojas = {}

        if self.cost_client is not None and hasattr(self.cost_client, "descripcion_contrato"):
            self.lbl_fuente.setText(f"Fuente: {self.cost_client.descripcion_contrato()}")
        else:
            self.lbl_fuente.setText("Fuente: cliente en sesión")

        for b in (
            self.btn_recomparar, self.btn_actualizar_vista,
            self.btn_validar, self.btn_exportar, self.btn_propuesta,
        ):
            b.setEnabled(True)
        self.btn_correr_ia.setEnabled(self._llm.disponible)

        # Poblar combo de partidas
        partidas = sorted({str(r.get("partida") or "GENERAL") for r in self.resultados_base})
        self.cmb_partida.blockSignals(True)
        self.cmb_partida.clear()
        self.cmb_partida.addItem("Todas las partidas")
        for p in partidas:
            self.cmb_partida.addItem(p)
        self.cmb_partida.blockSignals(False)

        self._actualizar_banner_ia()
        self._refrescar_vistas()
        if nombre_archivo:
            self.statusBar().showMessage(f"Cargado: {nombre_archivo} ({len(self.conceptos)} conceptos)")

    def _actualizar_banner_ia(self):
        if not self.ia_stats:
            self.lbl_ia_stats.setVisible(False)
            return
        st = self.ia_stats
        tope_txt = " · ⚠ tope por corrida alcanzado" if st.get("tope_alcanzado") else ""
        self.lbl_ia_stats.setText(
            f"IA: {st.get('pendientes', 0)} pendientes → {st.get('enviados', 0)} enviados → "
            f"{st.get('sugerencias', 0)} sugerencias → {st.get('aplicadas', 0)} aplicadas → "
            f"quedan {st.get('quedan', 0)}{tope_txt}"
        )
        self.lbl_ia_stats.setVisible(True)

    # ------------------------------------------------------------------
    # Acciones principales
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
        self.cargar_sesion_analizada(res, self.archivo_path.name if self.archivo_path else "")
        if res.get("ia_error"):
            QMessageBox.warning(self, "IA", str(res["ia_error"]))

    def _on_analisis_error(self, msg: str):
        self.progress.setVisible(False)
        self.btn_abrir.setEnabled(True)
        QMessageBox.critical(self, "Error en análisis", msg)
        self.statusBar().showMessage("Error en análisis.")

    def _accion_correr_ia(self):
        if not self.resultados_base or not self._llm.disponible or self.matcher is None:
            return
        pend = sum(1 for r in self.resultados_base if r.get("estado") in ("dudoso", "sin_match"))
        if not pend:
            QMessageBox.information(self, "IA", "No hay conceptos pendientes para consultar con IA.")
            return
        self.btn_correr_ia.setEnabled(False)
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self.statusBar().showMessage(f"Consultando IA ({pend} pendientes)...")

        def _run():
            stats: dict[str, Any] = {}
            sugs = self._llm.resolver(
                self.resultados_base,
                buscar=self.matcher.candidatos_para_ia,
                stats=stats,
            )
            aplicadas = aplicar_sugerencias(
                self.resultados_base,
                self.cost_client,
                sugs,
                auto_aplicar=self._llm_cfg.get("auto_aplicar", True),
                confianza_minima=CONFIANZA_MIN_IA,
            )
            quedan = sum(1 for r in self.resultados_base if r.get("estado") in ("dudoso", "sin_match"))
            stats.update(
                sugerencias=len(sugs),
                aplicadas=int(aplicadas),
                no_aplicadas=max(0, len(sugs) - int(aplicadas)),
                quedan=quedan,
            )
            return stats

        worker = FuncionWorker(_run, parent=self)

        def _ok(stats: dict):
            self.progress.setVisible(False)
            self.btn_correr_ia.setEnabled(True)
            self.ia_stats = stats
            self._actualizar_banner_ia()
            self._refrescar_vistas()
            self.statusBar().showMessage(
                f"IA completa: {stats.get('aplicadas', 0)} aplicadas, quedan {stats.get('quedan', 0)}."
            )

        def _err(msg: str):
            self.progress.setVisible(False)
            self.btn_correr_ia.setEnabled(True)
            QMessageBox.warning(self, "IA", msg)
            self.statusBar().showMessage("Error al consultar IA.")

        worker.completado.connect(_ok)
        worker.error.connect(_err)
        worker.finished.connect(lambda: self._liberar_worker(worker))
        self._workers.append(worker)
        worker.start()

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

    def _accion_admin_locales(self):
        dlg = LocalDataDialog(parent=self)
        dlg.exec()
        if dlg.hubo_cambios and self.conceptos and self.matcher is not None:
            self._accion_recomparar()

    # ------------------------------------------------------------------
    # Edición en Revisión, Presupuesto y APU
    # ------------------------------------------------------------------
    def _on_revision_editada(self, tok, columna: str, valor):
        self.correcciones = actualizar_correccion(self.correcciones, str(tok), **{columna: valor})
        self._refrescar_vistas()

    def _on_presupuesto_pu_editado(self, tok, columna: str, valor):
        if columna != "PU local":
            return
        # B-19: fusionar_pu solo toca `pu_manual` sin alterar el estado del match
        self.correcciones = actualizar_correccion(
            self.correcciones, str(tok), pu_manual=valor
        )
        self._refrescar_vistas()

    def _on_doble_clic_revision(self, index):
        if not index.isValid():
            return
        # Solo abrir modal APU si la columna no es editable in-place (o si es id/concepto/clave)
        col = str(self.model_rev.dataframe().columns[index.column()])
        if col in {"estado", "cantidad", "descripcion", "pu_manual"}:
            return
        self._accion_abrir_apu_modal()

    def _accion_abrir_apu_modal(self):
        tok = self._token_seleccionado()
        if not tok or not self.estado_derivado:
            return
        res = self._resultado_por_token(tok)
        if res is None:
            return
        df_rev = self.model_rev.dataframe()
        pu_ef = float(df_rev.loc[tok, "pu_efectivo"]) if tok in df_rev.index else 0.0
        dlg = ApuConceptoDialog(
            token=tok,
            resultado=res,
            apu_actual=self.estado_derivado["apus"].get(tok),
            apu_original=self.estado_derivado["apus_originales"].get(tok),
            proyecto=self.proyecto_actual(),
            pu_efectivo_actual=pu_ef,
            presupuesto=self.archivo_path.name if self.archivo_path else "",
            on_proponer=self._accion_propuesta,
            parent=self,
        )
        if dlg.exec():
            self.correcciones = guardar_apu_en_correcciones(
                self.correcciones,
                tok,
                dlg.lineas_resultado,
                dlg.usar_pu_resultado,
                dlg.pu_resultado,
            )
            self._refrescar_vistas(mantener_apu=tok)

    def _accion_catalogo_dialog(self):
        tok = self._token_seleccionado()
        if not tok or not self.estado_derivado:
            return
        res = self._resultado_por_token(tok)
        if res is None:
            return
        dlg = CatalogoDialog(
            resultado=res,
            cost_client=self.cost_client,
            proyecto=self.proyecto_actual(),
            presupuesto=self.archivo_path.name if self.archivo_path else "",
            parent=self,
        )
        if dlg.exec():
            if dlg.correccion_manual:
                self.correcciones = actualizar_correccion(
                    self.correcciones, tok, **dlg.correccion_manual
                )
            elif dlg.clave_elegida:
                self.correcciones = actualizar_correccion(
                    self.correcciones, tok, clave=dlg.clave_elegida
                )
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
        res = self._resultado_por_token(tok)
        if res is None:
            return
        dlg = ApuLabDialog(
            token=tok,
            resultado=res,
            datos_borrador=self.apu_borradores.get(tok),
            parent=self,
        )
        dlg.exec()
        if dlg.datos_borrador:
            self.apu_borradores[tok] = dlg.datos_borrador
        self._refrescar_staging()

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

    # ------------------------------------------------------------------
    # Vista previa real, validación, exportación y propuesta
    # ------------------------------------------------------------------
    def _construir_o_refrescar_vista_previa(self) -> Path:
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
        self.vista_firma = self.estado_derivado.get("firma")
        self.vista_hojas = leer_hojas(self.vista_path)
        self.cmb_hoja.blockSignals(True)
        self.cmb_hoja.clear()
        for nombre in self.vista_hojas:
            self.cmb_hoja.addItem(nombre)
        self.cmb_hoja.blockSignals(False)
        if self.vista_hojas:
            primera = "Presupuesto" if "Presupuesto" in self.vista_hojas else next(iter(self.vista_hojas))
            self.cmb_hoja.setCurrentText(primera)
            self._mostrar_hoja_libro(primera)
        self._actualizar_estado_vista_label()
        return self.vista_path

    def _actualizar_estado_vista_label(self):
        firma_actual = self.estado_derivado.get("firma") if self.estado_derivado else None
        if not self.vista_path or not self.vista_firma:
            self.lbl_estado_vista.setText("Vista previa no generada todavía.")
            self.lbl_estado_vista.setStyleSheet("color: #627D98;")
        elif self.vista_firma == firma_actual:
            self.lbl_estado_vista.setText(f"✓ Al día ({len(self.vista_hojas)} hojas)")
            self.lbl_estado_vista.setStyleSheet("color: #2E7D32; font-weight: bold;")
        else:
            self.lbl_estado_vista.setText("⚠ Desactualizada (hubo cambios desde la última vista previa)")
            self.lbl_estado_vista.setStyleSheet("color: #B26A00; font-weight: bold;")

    def _mostrar_hoja_libro(self, nombre: str):
        df = self.vista_hojas.get(nombre)
        self.model_hoja.actualizar(df if df is not None else pd.DataFrame())

    def _accion_actualizar_vista(self):
        if not self.estado_derivado:
            return
        self._construir_o_refrescar_vista_previa()
        self.tabs.setCurrentIndex(3)
        self.statusBar().showMessage("Vista previa del libro actualizada.")

    def _accion_validar(self):
        if not self.estado_derivado:
            return
        if not self.vista_path or self.vista_firma != self.estado_derivado.get("firma"):
            self._construir_o_refrescar_vista_previa()
        rep = validar_libro(str(self.vista_path), recalcular=False)
        filas_chk = [
            {
                "Estado": "OK" if c["ok"] else "ERROR",
                "Verificación": c["nombre"],
                "Detalle": c.get("detalle", ""),
            }
            for c in rep.get("checks", [])
        ]
        self.model_val.actualizar(pd.DataFrame(filas_chk))
        self.txt_validacion.setPlainText(formatear_reporte(rep))
        if rep["ok"]:
            self.lbl_val_resumen.setText(
                f"✓ Libro íntegro: 0 errores, {len(rep['advertencias'])} advertencia(s)."
            )
            self.lbl_val_resumen.setStyleSheet("color: #2E7D32; font-weight: bold;")
        else:
            self.lbl_val_resumen.setText(
                f"✗ {len(rep['errores'])} error(es), {len(rep['advertencias'])} advertencia(s)."
            )
            self.lbl_val_resumen.setStyleSheet("color: #C62828; font-weight: bold;")
        self.tabs.setCurrentIndex(4)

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
        self._refrescar_tabla_presupuesto()

        # Poblar combo de APUs
        prev_tok = mantener_apu or self.cmb_apu.currentData()
        self.cmb_apu.blockSignals(True)
        self.cmb_apu.clear()
        for tok in self.estado_derivado["apus"]:
            res = self._resultado_por_token(tok) or {}
            self.cmb_apu.addItem(f"{res.get('id_entrada', tok)} · {res.get('clave_sugerida', '')}", tok)
        if prev_tok is not None:
            idx = self.cmb_apu.findData(prev_tok)
            if idx >= 0:
                self.cmb_apu.setCurrentIndex(idx)
        self.cmb_apu.blockSignals(False)
        self._refrescar_tabla_apu()
        self._actualizar_estado_vista_label()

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
        part = self.cmb_partida.currentText()
        if part and part != "Todas las partidas":
            df = df[df["partida"] == part]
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
        sin_p = self.estado_derivado["totales"].get("sin_precio", 0)
        self.lbl_kpis_rev.setText(
            f"Pendientes: {res['pendientes']} · Resueltos: {res['resueltos']} · "
            f"Sin precio ($0): {sin_p} · Total: {res['total']}"
        )

    def _actualizar_detalle_fila(self, fila: int):
        tok = self.model_rev.token_en_fila(fila) if fila >= 0 else None
        if not tok:
            self.lbl_detalle_rev.setText(
                "Doble clic en una fila para abrir su APU (B-21) o selecciona un concepto."
            )
            return
        res = self._resultado_por_token(str(tok)) or {}
        partes = [
            f"<b>{res.get('id_entrada', tok)}</b> ({res.get('estado', '')}) · "
            f"Clave: <b>{res.get('clave_sugerida') or '—'}</b> · "
            f"Score: {float(res.get('score') or 0):.1f}"
        ]
        if res.get("aviso"):
            partes.append(f"<b>Aviso:</b> {res['aviso']}")
        if res.get("motivo_ia"):
            partes.append(f"<b>IA ({float(res.get('confianza_ia') or 0):.0%}):</b> {res['motivo_ia']}")
        if str(tok) in self.apu_borradores:
            b = self.apu_borradores[str(tok)]
            partes.append(
                f"<b>Apu:</b> {b.get('borrador_codigo', '—')} ({b.get('estado', '—')})"
            )
        self.lbl_detalle_rev.setText(" · ".join(partes))

    def _refrescar_tabla_presupuesto(self):
        df = self.estado_derivado["df_pres"].copy()
        df.index = list(self.tokens)
        # B-19: exponer `PU catálogo` y `PU local` (editable) junto al PU efectivo
        pu_cat = [float(r.get("pu_sugerido") or 0) for r in self.estado_derivado["resultados"]]
        pu_loc = [
            (self.correcciones.get(tok) or {}).get("pu_manual")
            for tok in self.tokens
        ]
        if "PU" in df.columns:
            pos = list(df.columns).index("PU")
            df.insert(pos, "PU catálogo", pu_cat)
            df.insert(pos + 1, "PU local", pu_loc)
        self.model_pres.actualizar(df)

        tot = self.estado_derivado["totales"]
        self.lbl_totales.setText(
            f"Subtotal (sin IVA): ${tot['sin_iva']:,.2f}  ·  "
            f"IVA: ${tot['iva']:,.2f}  ·  "
            f"Gran Total (IVA incl.): ${tot['gran_total']:,.2f}  ·  "
            f"Sin precio: {tot.get('sin_precio', 0)}"
        )

    def _refrescar_tabla_apu(self):
        tok = self.cmb_apu.currentData()
        if not tok or not self.estado_derivado:
            self.model_apu.actualizar(pd.DataFrame())
            self.lbl_resumen_apu.setText("Sin concepto con APU seleccionado.")
            return
        apu = self.estado_derivado["apus"].get(tok)
        if not apu:
            self.model_apu.actualizar(pd.DataFrame())
            self.lbl_resumen_apu.setText("Sin desglose APU para este concepto.")
            return
        proy = self.proyecto_actual()
        cd = calcular_cd_apu(apu, proy)
        pu = calcular_pu_apu(apu, proy)
        pu_of = float(apu.get("pu_oficial") or 0)
        self.lbl_resumen_apu.setText(
            f"Clave: <b>{apu.get('clave', '')}</b> · Fuente: <b>{apu.get('fuente', '—')}</b> · "
            f"Costo Directo: <b>${cd:,.2f}</b> · PU de venta APU: <b>${pu:,.2f}</b> · "
            f"PU oficial catálogo: <b>${pu_of:,.2f}</b>"
        )
        self.model_apu.actualizar(tabla_desglose(apu, proy))

    def _refrescar_staging(self):
        ruta = ruta_staging_db()
        if not ruta:
            self.lbl_staging.setText("Staging SQL: define PONTEM_STAGING_DB para consultar costos_staging.db.")
            self.model_staging.actualizar(pd.DataFrame())
            return
        filtro = self.cmb_stg_estado.currentText()
        estado = None if filtro == "Todos" else filtro
        filas = listar_propuestas_staging(ruta, estado_costeo=estado)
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
