"""
main_window.py
==============
Ventana principal PySide6 del Presupuestador PONTEM (Fase 4).

Diseñada como un flujo guiado y limpio en 5 pasos para gestionar un proyecto
de principio a fin sin botones repetidos:

  Cabecera fija mínima:
    Proyecto activo · Progreso de revisión · Gran Total ·
    Abrir .xlsx (Ctrl+O) · Abrir sesión (Ctrl+Shift+O) · Guardar sesión (Ctrl+S)

  Pestañas (cada acción existe UNA sola vez):
    1. Proyecto           — datos de portada, sobrecostos, arrastrar/soltar,
                            proyectos recientes y aprendizaje local.
    2. Revisión           — cola Pendientes/Resueltos/Todos, filtros, IA,
                            doble clic → modal APU, catálogo/aliases y Apu PU_LAB.
    3. Presupuesto        — tarjetas de totales (B-28), ajuste masivo de `PU local`
                            (B-19) y doble clic → modal APU.
    4. Libro y Validación — un único botón para construir y validar la vista
                            previa real (.xlsx) + semáforo de checks y hojas.
    5. Entregar           — exportar Excel + PDF, abrir carpeta de salida,
                            propuesta JSON local y bandeja Staging SQL.

Invariantes respetadas:
- Consume únicamente `src/sesion_service.py`, `src/workbench.py`,
  `src/validador.py` y los clientes de `PU_LAB` / `staging_client.py`.
- Sin sliders de umbral (política fija B-23: 75/65/35 y piso IA 60 %).
- Nunca invoca `promover --confirmar` contra `costos_canonico.db`.
"""

from __future__ import annotations

import os
import shutil
import tempfile
from datetime import date
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTabWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from src.apu_db import ProveedorAPU
from src.apu_headless_client import ruta_headless as apu_ruta_headless
from src.costeo_client import ClienteCosteo, descubrir_repo_costeo
from src.llm import CONFIANZA_MIN_IA, ClienteLLM, aplicar_sugerencias, cargar_config_llm
from src.matcher import PISO_BUSQUEDA, UMBRAL_CONFIRMADO, UMBRAL_PREFERENTE
from src.proyectos_precios import (
    listar_proyectos_registrados,
    obtener_precios_proyecto,
    registrar_proyecto_precios,
    ruta_proyectos_db,
)
from src.sesion_service import (
    actualizar_correccion,
    calcular_estado_sesion,
    cargar_sesion_proyecto,
    crear_matcher_con_locales,
    eliminar_proyecto_reciente,
    generar_borrador_propuesta,
    guardar_apu_en_correcciones,
    guardar_sesion_proyecto,
    limpiar_proyectos_recientes,
    listar_proyectos_recientes,
    recomparar_sesion,
    registrar_proyecto_reciente,
)
from src.staging_client import listar_propuestas_staging, ruta_staging_db
from src.ui_qt.dialogs import (
    ApuConceptoDialog,
    ApuLabDialog,
    CatalogoDialog,
    LocalDataDialog,
)
from src.ui_qt.models import (
    DataFrameTableModel,
    PresupuestoTableModel,
    RevisionTableModel,
    ajustar_tamano_ventana,
    configurar_tabla_legible,
)
from src.ui_qt.workers import AnalisisWorker, ExportarWorker, FuncionWorker, IaWorker
from src.validador import formatear_reporte, validar_libro
from src.workbench import (
    ESTADOS_PENDIENTES,
    construir_vista_previa,
    leer_hojas,
    tabla_revision,
)

RAIZ = Path(__file__).resolve().parents[2]

APP_QSS = """
QWidget { font-size: 13px; }
QMainWindow { background: #F5F7FA; }
QFrame#HeaderBar {
    background: #FFFFFF;
    border-bottom: 1px solid #D5DCE4;
    padding: 6px 10px;
}
QFrame#KpiCard {
    background: #FFFFFF;
    border: 1px solid #D5DCE4;
    border-radius: 6px;
    padding: 8px 12px;
}
QFrame#CompareCard {
    background: #FFFFFF;
    border: 1px solid #D5DCE4;
    border-radius: 6px;
    padding: 6px 10px;
}
QGroupBox {
    font-weight: bold;
    border: 1px solid #D5DCE4;
    border-radius: 6px;
    margin-top: 10px;
    padding: 12px 10px 10px 10px;
    background: #FFFFFF;
}
QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 6px; color: #243B53; }
QPushButton {
    padding: 6px 12px;
    border: 1px solid #BCCCDC;
    border-radius: 5px;
    background: #FFFFFF;
    color: #102A43;
}
QPushButton:hover { background: #EBF4FF; border-color: #486581; }
QPushButton:disabled { color: #9FB3C8; background: #F0F4F8; border-color: #D9E2EC; }
QPushButton#PrimaryBtn {
    background: #1D4ED8;
    color: #FFFFFF;
    border-color: #1E40AF;
    font-weight: bold;
}
QPushButton#PrimaryBtn:hover { background: #1E40AF; }
QPushButton#PrimaryBtn:disabled { background: #93C5FD; border-color: #93C5FD; color: #FFFFFF; }
QPushButton#AccentBtn {
    background: #0F766E;
    color: #FFFFFF;
    border-color: #115E59;
    font-weight: bold;
}
QPushButton#AccentBtn:hover { background: #115E59; }
QPushButton#AccentBtn:disabled { background: #99F6E4; border-color: #99F6E4; color: #FFFFFF; }
QTabWidget::pane { border: 1px solid #D5DCE4; background: #F5F7FA; border-radius: 4px; }
QTabBar::tab {
    padding: 9px 18px;
    margin-right: 3px;
    background: #E4E7EB;
    color: #334E68;
    border-top-left-radius: 5px;
    border-top-right-radius: 5px;
}
QTabBar::tab:selected { background: #FFFFFF; color: #102A43; font-weight: bold; }
QTableView {
    background: #FFFFFF;
    gridline-color: #E4E7EB;
    selection-background-color: #D6E4FF;
    selection-color: #102A43;
    border: 1px solid #D5DCE4;
}
QTableView::item { padding: 4px 6px; }
QHeaderView::section {
    background: #EEF2F7;
    padding: 6px 8px;
    border: 1px solid #D5DCE4;
    font-weight: bold;
    color: #243B53;
}
"""


class MainWindow(QMainWindow):
    """Workbench de escritorio PySide6 con flujo guiado en 5 pasos."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Presupuestador PONTEM")
        ajustar_tamano_ventana(self, 1440, 900)
        self.setAcceptDrops(True)

        # Estado de sesión
        self.archivo_path: Optional[Path] = None
        self.sesion_path: Optional[Path] = None
        self.ultima_carpeta_salida: Optional[Path] = None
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
        # Base de precios de proyecto previo para Órdenes de Cambio (B-46)
        self.proyectos_db_path: Optional[Path] = None
        self.proyecto_base_id: Optional[int] = None
        self.precios_proyecto_base: Optional[dict] = None
        self._workers: list = []

        self._llm_cfg = cargar_config_llm(str(RAIZ / "config.yaml"))
        self._llm = ClienteLLM(self._llm_cfg)

        self._construir_ui()
        self._configurar_atajos()
        self._refrescar_recientes()
        self._refrescar_proyectos_base()
        self._refrescar_staging()

    # ------------------------------------------------------------------
    # Construcción de la UI (5 pasos, cero botones repetidos)
    # ------------------------------------------------------------------
    def _construir_ui(self):
        central = QWidget(self)
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(8, 6, 8, 6)
        root.setSpacing(8)

        # --- Cabecera mínima fija: contexto + acciones de archivo ---
        header = QFrame()
        header.setObjectName("HeaderBar")
        hl = QHBoxLayout(header)
        hl.setContentsMargins(8, 4, 8, 4)

        self.lbl_header_proy = QLabel("<b>Sin proyecto cargado</b> · Arrastra un .xlsx o .pontem.json aquí")
        self.lbl_header_proy.setStyleSheet("color: #102A43; font-size: 13px;")

        self.bar_avance = QProgressBar()
        self.bar_avance.setMaximumWidth(160)
        self.bar_avance.setFormat("Avance: %v/%m")
        self.bar_avance.setRange(0, 1)
        self.bar_avance.setValue(0)
        self.bar_avance.setVisible(False)

        self.lbl_header_total = QLabel("Total: $0.00")
        self.lbl_header_total.setStyleSheet("font-weight: bold; font-size: 13px; color: #1D4ED8;")

        self.btn_abrir = QPushButton("Abrir .xlsx")
        self.btn_abrir.setObjectName("PrimaryBtn")
        self.btn_abrir.setToolTip("Cargar catálogo de conceptos de entrada (Ctrl+O)")
        self.btn_abrir.clicked.connect(self._accion_abrir)

        self.btn_abrir_sesion = QPushButton("Abrir sesión")
        self.btn_abrir_sesion.setToolTip("Retomar proyecto guardado .pontem.json (Ctrl+Shift+O)")
        self.btn_abrir_sesion.clicked.connect(self._accion_abrir_sesion)

        self.btn_guardar_sesion = QPushButton("Guardar sesión")
        self.btn_guardar_sesion.setEnabled(False)
        self.btn_guardar_sesion.setToolTip("Guardar avance del proyecto como .pontem.json (Ctrl+S)")
        self.btn_guardar_sesion.clicked.connect(self._accion_guardar_sesion)

        hl.addWidget(self.lbl_header_proy, 1)
        hl.addWidget(self.bar_avance)
        hl.addWidget(self.lbl_header_total)
        hl.addSpacing(12)
        hl.addWidget(self.btn_abrir)
        hl.addWidget(self.btn_abrir_sesion)
        hl.addWidget(self.btn_guardar_sesion)
        root.addWidget(header)

        # --- Pestañas guiadas (5 pasos) ---
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)

        self._construir_tab_proyecto()
        self._construir_tab_revision()
        self._construir_tab_presupuesto()
        self._construir_tab_libro_validacion()
        self._construir_tab_entregar()

        # --- Barra de estado + progreso de tareas en segundo plano ---
        self.progress = QProgressBar()
        self.progress.setMaximumWidth(220)
        self.progress.setVisible(False)
        self.statusBar().addPermanentWidget(self.progress)
        self.statusBar().showMessage("Listo. Abre un .xlsx o arrástralo sobre la ventana para empezar.")

    def _configurar_atajos(self):
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self._accion_abrir)
        QShortcut(QKeySequence("Ctrl+Shift+O"), self, activated=self._accion_abrir_sesion)
        QShortcut(QKeySequence("Ctrl+S"), self, activated=self._accion_guardar_sesion)
        QShortcut(QKeySequence("Ctrl+F"), self, activated=self._enfocar_buscador)

    def _enfocar_buscador(self):
        self.tabs.setCurrentIndex(1)
        self.inp_buscar.setFocus()
        self.inp_buscar.selectAll()

    def _spin_pct(self, valor: float, decimales: int = 2) -> QDoubleSpinBox:
        sp = QDoubleSpinBox()
        sp.setRange(0.0, 1.0)
        sp.setDecimals(decimales)
        sp.setSingleStep(0.01 if decimales == 2 else 0.001)
        sp.setValue(valor)
        sp.setMaximumWidth(95)
        sp.valueChanged.connect(lambda _: self._refrescar_vistas())
        return sp

    # ---- Paso 1: Proyecto --------------------------------------------
    def _construir_tab_proyecto(self):
        w = QWidget()
        lay = QHBoxLayout(w)
        lay.setSpacing(12)

        # Columna izquierda envuelta en scroll suave para pantallas medianas
        w_izq = QWidget()
        col_izq = QVBoxLayout(w_izq)
        col_izq.setContentsMargins(0, 0, 6, 0)
        col_izq.setSpacing(8)

        g_meta = QGroupBox("Datos de portada del proyecto")
        fm = QFormLayout(g_meta)
        self.inp_proyecto = QLineEdit("PROYECTO DE CONSTRUCCIÓN")
        self.inp_proyecto.textChanged.connect(lambda _: self._actualizar_cabecera())
        self.inp_cliente = QLineEdit("CLIENTE, S.A. DE C.V.")
        self.inp_cotizacion = QLineEdit("COT-001")
        self.inp_revision = QLineEdit("R01")

        repo_row = QHBoxLayout()
        self.inp_repo = QLineEdit(str(descubrir_repo_costeo(RAIZ) or (RAIZ.parent / "costeo")))
        self.btn_elegir_repo = QPushButton("Elegir carpeta...")
        self.btn_elegir_repo.clicked.connect(self._accion_elegir_repo)
        repo_row.addWidget(self.inp_repo, 1)
        repo_row.addWidget(self.btn_elegir_repo)

        fm.addRow("Nombre del proyecto:", self.inp_proyecto)
        fm.addRow("Cliente / destinatario:", self.inp_cliente)
        fm.addRow("Cotización:", self.inp_cotizacion)
        fm.addRow("Revisión:", self.inp_revision)
        fm.addRow("Carpeta Costeo:", repo_row)
        col_izq.addWidget(g_meta)

        g_fin = QGroupBox("Sobrecostos, IVA y modo de cálculo (Variables)")
        gf = QGridLayout(g_fin)
        self.sp_ind_c = self._spin_pct(0.14)
        self.sp_ind_o = self._spin_pct(0.05)
        self.sp_fin = self._spin_pct(0.0135, decimales=4)
        self.sp_util = self._spin_pct(0.08)
        self.sp_iva = self._spin_pct(0.16)

        gf.addWidget(QLabel("Indirectos campo:"), 0, 0)
        gf.addWidget(self.sp_ind_c, 0, 1)
        gf.addWidget(QLabel("Indirectos oficina:"), 0, 2)
        gf.addWidget(self.sp_ind_o, 0, 3)
        gf.addWidget(QLabel("Financiamiento:"), 1, 0)
        gf.addWidget(self.sp_fin, 1, 1)
        gf.addWidget(QLabel("Utilidad:"), 1, 2)
        gf.addWidget(self.sp_util, 1, 3)
        gf.addWidget(QLabel("IVA:"), 2, 0)
        gf.addWidget(self.sp_iva, 2, 1)

        self.chk_formulas_vivas = QCheckBox("Cotizar con fórmulas vivas de APU (recomendado)")
        self.chk_formulas_vivas.setChecked(True)
        self.chk_formulas_vivas.toggled.connect(lambda _: self._refrescar_vistas())
        self.chk_ia = QCheckBox("Ejecutar IA automáticamente al abrir un .xlsx")
        self.chk_ia.setEnabled(self._llm.disponible)
        self.chk_ia.setChecked(self._llm.disponible)
        self.chk_ia.setToolTip(self._llm.estado())
        gf.addWidget(self.chk_formulas_vivas, 3, 0, 1, 4)
        gf.addWidget(self.chk_ia, 4, 0, 1, 4)
        col_izq.addWidget(g_fin)

        g_oc = QGroupBox("Orden de cambio — prioridad de precios de un proyecto previo (B-46)")
        loc = QVBoxLayout(g_oc)
        row_oc = QHBoxLayout()
        self.cmb_proyecto_base = QComboBox()
        self.cmb_proyecto_base.currentIndexChanged.connect(self._on_cambiar_proyecto_base)
        self.chk_heredar_sobrecostos = QCheckBox("Heredar sobrecostos del proyecto base")
        self.chk_heredar_sobrecostos.setChecked(True)
        row_oc.addWidget(QLabel("Proyecto base:"))
        row_oc.addWidget(self.cmb_proyecto_base, 1)
        loc.addLayout(row_oc)
        loc.addWidget(self.chk_heredar_sobrecostos)
        self.lbl_proyecto_base_info = QLabel(
            "Sin proyecto base: se usan los precios vigentes del catálogo."
        )
        self.lbl_proyecto_base_info.setWordWrap(True)
        self.lbl_proyecto_base_info.setStyleSheet("color: #486581; font-size: 11px;")
        loc.addWidget(self.lbl_proyecto_base_info)
        col_izq.addWidget(g_oc)

        g_info = QGroupBox("Política fija y aprendizaje local")
        li = QVBoxLayout(g_info)
        self.lbl_fuente = QLabel("Fuente de costos: pendiente de cargar archivo.")
        self.lbl_fuente.setWordWrap(True)
        self.lbl_fuente.setStyleSheet("font-weight: bold; color: #243B53;")
        apu_cli = apu_ruta_headless()
        apu_txt = (
            f"✓ Apu (PU_LAB): listo ({apu_cli.parent.parent})"
            if apu_cli.exists()
            else f"⚠ Apu (PU_LAB): no encontrado en {apu_cli}"
        )
        self.lbl_integraciones = QLabel(
            f"{apu_txt} · Bandeja staging local: {ruta_staging_db()}"
        )
        self.lbl_integraciones.setWordWrap(True)
        self.lbl_integraciones.setStyleSheet("color: #2E7D32; font-size: 11px;")
        self.lbl_regla = QLabel(
            f"Regla fija (B-23): ≥{UMBRAL_CONFIRMADO}% confirmado · "
            f"{UMBRAL_PREFERENTE}–{UMBRAL_CONFIRMADO}% preferente · "
            f"{PISO_BUSQUEDA}% piso · IA mín. 60% · {self._llm.estado()}"
        )
        self.lbl_regla.setWordWrap(True)
        self.lbl_regla.setStyleSheet("color: #486581; font-size: 11px;")

        row_loc = QHBoxLayout()
        self.btn_locales = QPushButton("Administrar aprendizaje local")
        self.btn_locales.clicked.connect(self._accion_admin_locales)
        self.btn_ir_revision = QPushButton("Ir a Revisión →")
        self.btn_ir_revision.setEnabled(False)
        self.btn_ir_revision.clicked.connect(lambda: self.tabs.setCurrentIndex(1))
        row_loc.addWidget(self.btn_locales)
        row_loc.addStretch()
        row_loc.addWidget(self.btn_ir_revision)

        li.addWidget(self.lbl_fuente)
        li.addWidget(self.lbl_integraciones)
        li.addWidget(self.lbl_regla)
        li.addLayout(row_loc)
        col_izq.addWidget(g_info)
        col_izq.addStretch()

        # Columna derecha: Zona de inicio rápido + proyectos recientes
        col_der = QVBoxLayout()

        g_drop = QGroupBox("Inicio rápido")
        ld = QVBoxLayout(g_drop)
        lbl_drop = QLabel(
            "<b>Arrastra y suelta</b> un catálogo <code>.xlsx</code> o una sesión "
            "<code>.pontem.json</code> en cualquier parte de la ventana, o usa "
            "los botones de la cabecera superior.<br><br>"
            "<span style='color:#486581;'>Atajos: <b>Ctrl+O</b> abrir Excel · "
            "<b>Ctrl+Shift+O</b> abrir sesión · <b>Ctrl+S</b> guardar avance · "
            "<b>Ctrl+F</b> buscar concepto.</span>"
        )
        lbl_drop.setWordWrap(True)
        ld.addWidget(lbl_drop)
        col_der.addWidget(g_drop)

        g_rec = QGroupBox("Proyectos recientes (doble clic para abrir)")
        lr = QVBoxLayout(g_rec)
        self.lst_recientes = QListWidget()
        self.lst_recientes.itemDoubleClicked.connect(self._accion_abrir_reciente)
        lr.addWidget(self.lst_recientes, 1)
        row_r = QHBoxLayout()
        self.btn_abrir_reciente = QPushButton("Abrir reciente")
        self.btn_abrir_reciente.clicked.connect(lambda: self._accion_abrir_reciente())
        self.btn_quitar_reciente = QPushButton("Quitar reciente")
        self.btn_quitar_reciente.clicked.connect(self._accion_quitar_reciente)
        self.btn_limpiar_recientes = QPushButton("Limpiar recientes")
        self.btn_limpiar_recientes.clicked.connect(self._accion_limpiar_recientes)
        row_r.addWidget(self.btn_abrir_reciente)
        row_r.addWidget(self.btn_quitar_reciente)
        row_r.addStretch()
        row_r.addWidget(self.btn_limpiar_recientes)
        lr.addLayout(row_r)
        col_der.addWidget(g_rec, 1)

        scroll_izq = QScrollArea()
        scroll_izq.setWidgetResizable(True)
        scroll_izq.setFrameShape(QFrame.NoFrame)
        scroll_izq.setWidget(w_izq)

        lay.addWidget(scroll_izq, 3)
        lay.addLayout(col_der, 2)
        self.tabs.addTab(w, "1. Proyecto")

    # ---- Paso 2: Revisión --------------------------------------------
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
        self.inp_buscar.setPlaceholderText("Filtrar por id, concepto o clave... (Ctrl+F)")
        self.inp_buscar.textChanged.connect(lambda _: self._refrescar_tabla_revision())

        self.btn_recomparar = QPushButton("Volver a comparar")
        self.btn_recomparar.setEnabled(False)
        self.btn_recomparar.clicked.connect(self._accion_recomparar)

        self.btn_correr_ia = QPushButton("Consultar IA (pendientes)")
        self.btn_correr_ia.setEnabled(False)
        self.btn_correr_ia.clicked.connect(self._accion_correr_ia)

        filtros.addWidget(QLabel("Cola:"))
        filtros.addWidget(self.cmb_segmento)
        filtros.addWidget(QLabel("Partida:"))
        filtros.addWidget(self.cmb_partida)
        filtros.addWidget(self.inp_buscar, 1)
        filtros.addWidget(self.btn_recomparar)
        filtros.addWidget(self.btn_correr_ia)
        lay.addLayout(filtros)

        info_row = QHBoxLayout()
        self.lbl_kpis_rev = QLabel("Sin datos")
        self.lbl_kpis_rev.setStyleSheet("font-weight: bold; color: #102A43;")
        self.lbl_ia_stats = QLabel("")
        self.lbl_ia_stats.setStyleSheet("color: #334E68; font-size: 11px;")
        self.lbl_ia_stats.setVisible(False)
        info_row.addWidget(self.lbl_kpis_rev)
        info_row.addStretch()
        info_row.addWidget(self.lbl_ia_stats)
        lay.addLayout(info_row)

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

        # Panel inferior interactivo: comparación lado a lado + opciones sugeridas
        panel_cands = QGroupBox(
            "Comparación del concepto seleccionado y opciones sugeridas (doble clic para elegir)"
        )
        lc = QVBoxLayout(panel_cands)
        lc.setContentsMargins(8, 8, 8, 6)
        lc.setSpacing(6)

        comp_row = QHBoxLayout()
        comp_row.setSpacing(8)
        card_ent = QFrame()
        card_ent.setObjectName("CompareCard")
        l_ent = QVBoxLayout(card_ent)
        l_ent.setContentsMargins(6, 4, 6, 4)
        self.lbl_comp_entrada = QLabel("<b>Tu concepto (entrada):</b> selecciona una fila arriba.")
        self.lbl_comp_entrada.setWordWrap(True)
        l_ent.addWidget(self.lbl_comp_entrada)

        card_cat = QFrame()
        card_cat.setObjectName("CompareCard")
        l_cat = QVBoxLayout(card_cat)
        l_cat.setContentsMargins(6, 4, 6, 4)
        self.lbl_detalle_rev = QLabel(
            "<b>Coincidencia actual:</b> doble clic en una fila para abrir su APU o elige una opción abajo."
        )
        self.lbl_detalle_rev.setWordWrap(True)
        l_cat.addWidget(self.lbl_detalle_rev)

        comp_row.addWidget(card_ent, 1)
        comp_row.addWidget(card_cat, 1)
        lc.addLayout(comp_row)

        self.model_cands_rev = DataFrameTableModel(parent=self)
        self.tbl_cands_rev = QTableView()
        self.tbl_cands_rev.setModel(self.model_cands_rev)
        self.tbl_cands_rev.setSelectionBehavior(QTableView.SelectRows)
        self.tbl_cands_rev.setSelectionMode(QTableView.SingleSelection)
        self.tbl_cands_rev.setAlternatingRowColors(True)
        self.tbl_cands_rev.doubleClicked.connect(lambda _: self._accion_elegir_candidato_inline())
        lc.addWidget(self.tbl_cands_rev, 1)

        split_rev = QSplitter(Qt.Vertical)
        split_rev.addWidget(self.tbl_rev)
        split_rev.addWidget(panel_cands)
        split_rev.setSizes([380, 240])
        lay.addWidget(split_rev, 1)

        # Dos filas compactas de acciones para que ningún botón se corte a la derecha
        acc1 = QHBoxLayout()
        self.btn_elegir_cand = QPushButton("Elegir opción sugerida")
        self.btn_elegir_cand.setObjectName("PrimaryBtn")
        self.btn_elegir_cand.setEnabled(False)
        self.btn_elegir_cand.clicked.connect(self._accion_elegir_candidato_inline)

        self.btn_apu_lab = QPushButton("Crear / editar PU con Apu")
        self.btn_apu_lab.setObjectName("AccentBtn")
        self.btn_apu_lab.setToolTip(
            "Genera un PU nuevo con Apu (PU_LAB), normaliza insumos o reabre un borrador para verificarlo y corregirlo."
        )
        self.btn_apu_lab.clicked.connect(self._accion_completar_apu)

        self.btn_catalogo = QPushButton("Buscar en catálogo / Alias")
        self.btn_catalogo.clicked.connect(self._accion_catalogo_dialog)
        self.btn_abrir_apu_modal = QPushButton("Abrir APU")
        self.btn_abrir_apu_modal.clicked.connect(self._accion_abrir_apu_modal)

        for b in (
            self.btn_elegir_cand, self.btn_apu_lab, self.btn_catalogo, self.btn_abrir_apu_modal,
        ):
            acc1.addWidget(b)
        acc1.addStretch()
        lay.addLayout(acc1)

        acc2 = QHBoxLayout()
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

        for b in (self.btn_ok, self.btn_pend, self.btn_quitar, self.btn_reset):
            acc2.addWidget(b)
        acc2.addStretch()
        lay.addLayout(acc2)

        self.tabs.addTab(w, "2. Revisión")

    # ---- Paso 3: Presupuesto -----------------------------------------
    def _construir_tab_presupuesto(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        cards = QHBoxLayout()
        self.lbl_kpi_sub = self._crear_kpi_card(cards, "Subtotal (sin IVA)", "$0.00")
        self.lbl_kpi_iva = self._crear_kpi_card(cards, "IVA", "$0.00")
        self.lbl_kpi_tot = self._crear_kpi_card(cards, "Gran Total (IVA incl.)", "$0.00", destacado=True)
        self.lbl_kpi_sin = self._crear_kpi_card(cards, "Sin precio ($0)", "0")
        lay.addLayout(cards)

        tip_row = QHBoxLayout()
        lbl_tip = QLabel(
            "Edita 'PU local' en cualquier concepto (vacíalo para restaurar catálogo/APU). "
            "Doble clic en otra columna abre su APU."
        )
        lbl_tip.setStyleSheet("color: #486581; font-size: 11px;")
        self.btn_editar_apu_pres = QPushButton("Editar APU de la fila")
        self.btn_editar_apu_pres.clicked.connect(self._accion_abrir_apu_desde_presupuesto)
        tip_row.addWidget(lbl_tip, 1)
        tip_row.addWidget(self.btn_editar_apu_pres)
        lay.addLayout(tip_row)

        self.model_pres = PresupuestoTableModel(parent=self)
        self.model_pres.celda_editada.connect(self._on_presupuesto_pu_editado)
        self.tbl_pres = QTableView()
        self.tbl_pres.setModel(self.model_pres)
        self.tbl_pres.setSelectionBehavior(QTableView.SelectRows)
        self.tbl_pres.setSelectionMode(QTableView.SingleSelection)
        self.tbl_pres.setAlternatingRowColors(True)
        self.tbl_pres.horizontalHeader().setSectionResizeMode(QHeaderView.Interactive)
        self.tbl_pres.doubleClicked.connect(self._on_doble_clic_presupuesto)
        lay.addWidget(self.tbl_pres, 1)

        self.tabs.addTab(w, "3. Presupuesto")

    def _crear_kpi_card(
        self, layout: QHBoxLayout, titulo: str, valor: str, *, destacado: bool = False
    ) -> QLabel:
        card = QFrame()
        card.setObjectName("KpiCard")
        cl = QVBoxLayout(card)
        cl.setContentsMargins(6, 4, 6, 4)
        l_tit = QLabel(titulo)
        l_tit.setStyleSheet("color: #627D98; font-size: 11px;")
        l_val = QLabel(valor)
        l_val.setStyleSheet(
            "font-size: 16px; font-weight: bold; color: #1D4ED8;"
            if destacado
            else "font-size: 15px; font-weight: bold; color: #102A43;"
        )
        cl.addWidget(l_tit)
        cl.addWidget(l_val)
        layout.addWidget(card, 1)
        return l_val

    # ---- Paso 4: Libro y Validación (un solo botón) ------------------
    def _construir_tab_libro_validacion(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        bar = QHBoxLayout()
        self.btn_generar_validar = QPushButton("Generar y validar vista previa")
        self.btn_generar_validar.setObjectName("PrimaryBtn")
        self.btn_generar_validar.setEnabled(False)
        self.btn_generar_validar.clicked.connect(self._accion_generar_y_validar)

        self.lbl_estado_vista = QLabel("Vista previa no generada todavía.")
        self.lbl_val_resumen = QLabel("")

        self.cmb_hoja = QComboBox()
        self.cmb_hoja.setMinimumWidth(160)
        self.cmb_hoja.currentTextChanged.connect(self._mostrar_hoja_libro)

        bar.addWidget(self.btn_generar_validar)
        bar.addWidget(self.lbl_estado_vista)
        bar.addWidget(self.lbl_val_resumen, 1)
        bar.addWidget(QLabel("Hoja:"))
        bar.addWidget(self.cmb_hoja)
        lay.addLayout(bar)

        split = QSplitter(Qt.Vertical)

        # Panel superior: checks de validación + reporte
        w_val = QWidget()
        lv = QHBoxLayout(w_val)
        lv.setContentsMargins(0, 0, 0, 0)
        self.model_val = DataFrameTableModel(parent=self)
        self.tbl_val = QTableView()
        self.tbl_val.setModel(self.model_val)
        self.tbl_val.setAlternatingRowColors(True)
        self.txt_validacion = QPlainTextEdit()
        self.txt_validacion.setReadOnly(True)
        lv.addWidget(self.tbl_val, 3)
        lv.addWidget(self.txt_validacion, 2)
        split.addWidget(w_val)

        # Panel inferior: visor de hojas reales del .xlsx
        self.model_hoja = DataFrameTableModel(parent=self)
        self.tbl_hoja = QTableView()
        self.tbl_hoja.setModel(self.model_hoja)
        self.tbl_hoja.setAlternatingRowColors(True)
        split.addWidget(self.tbl_hoja)
        split.setSizes([230, 420])

        lay.addWidget(split, 1)
        self.tabs.addTab(w, "4. Libro y Validación")

    # ---- Paso 5: Entregar + Staging SQL ------------------------------
    def _construir_tab_entregar(self):
        w = QWidget()
        lay = QVBoxLayout(w)

        g_exp = QGroupBox("Entregables finales del proyecto")
        le = QVBoxLayout(g_exp)
        row_e = QHBoxLayout()
        self.btn_exportar = QPushButton("Exportar Excel + PDF")
        self.btn_exportar.setObjectName("PrimaryBtn")
        self.btn_exportar.setEnabled(False)
        self.btn_exportar.clicked.connect(self._accion_exportar)

        self.btn_abrir_carpeta = QPushButton("Abrir carpeta de salida")
        self.btn_abrir_carpeta.setEnabled(False)
        self.btn_abrir_carpeta.clicked.connect(self._accion_abrir_carpeta_salida)

        self.btn_propuesta = QPushButton("Generar propuesta JSON")
        self.btn_propuesta.setEnabled(False)
        self.btn_propuesta.clicked.connect(self._accion_propuesta)

        self.btn_congelar_proyecto = QPushButton("Congelar precios del proyecto")
        self.btn_congelar_proyecto.setEnabled(False)
        self.btn_congelar_proyecto.setToolTip(
            "Guarda el nombre del proyecto y los IDs canónicos + costos usados para priorizarlos en futuras órdenes de cambio."
        )
        self.btn_congelar_proyecto.clicked.connect(self._accion_congelar_proyecto)

        row_e.addWidget(self.btn_exportar)
        row_e.addWidget(self.btn_abrir_carpeta)
        row_e.addSpacing(12)
        row_e.addWidget(self.btn_propuesta)
        row_e.addWidget(self.btn_congelar_proyecto)
        row_e.addStretch()
        le.addLayout(row_e)

        self.chk_congelar_al_exportar = QCheckBox(
            "Congelar automáticamente los precios de este proyecto al exportar (para futuras órdenes de cambio)"
        )
        self.chk_congelar_al_exportar.setChecked(False)
        le.addWidget(self.chk_congelar_al_exportar)

        self.lbl_ultimo_entregable = QLabel(
            "El PDF entregable incluye únicamente Portada, Presupuesto y hojas APU_* (nunca Revisión ni Explosión)."
        )
        self.lbl_ultimo_entregable.setWordWrap(True)
        self.lbl_ultimo_entregable.setStyleSheet("color: #486581;")
        le.addWidget(self.lbl_ultimo_entregable)
        lay.addWidget(g_exp)

        g_stg = QGroupBox("Bandeja Staging SQL (propuestas aprobadas hacia Costeo)")
        ls = QVBoxLayout(g_stg)
        bar = QHBoxLayout()
        self.lbl_staging = QLabel()
        self.cmb_stg_estado = QComboBox()
        self.cmb_stg_estado.addItems(["Todos", "pendiente", "aprobada", "rechazada", "importada"])
        self.cmb_stg_estado.currentTextChanged.connect(lambda _: self._refrescar_staging())
        self.btn_ref_staging = QPushButton("Actualizar bandeja staging")
        self.btn_ref_staging.clicked.connect(self._refrescar_staging)
        bar.addWidget(self.lbl_staging, 1)
        bar.addWidget(QLabel("Estado:"))
        bar.addWidget(self.cmb_stg_estado)
        bar.addWidget(self.btn_ref_staging)
        ls.addLayout(bar)

        self.model_staging = DataFrameTableModel(parent=self)
        self.tbl_staging = QTableView()
        self.tbl_staging.setModel(self.model_staging)
        self.tbl_staging.setAlternatingRowColors(True)
        ls.addWidget(self.tbl_staging, 1)
        lay.addWidget(g_stg, 1)

        self.tabs.addTab(w, "5. Entregar")

    # ------------------------------------------------------------------
    # Drag & drop (.xlsx y .pontem.json)
    # ------------------------------------------------------------------
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                p = url.toLocalFile().lower()
                if p.endswith(".xlsx") or p.endswith(".pontem.json"):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            ruta = Path(url.toLocalFile())
            low = str(ruta).lower()
            if low.endswith(".pontem.json"):
                self.cargar_archivo_sesion(ruta)
                return
            if low.endswith(".xlsx"):
                self._iniciar_analisis_xlsx(ruta)
                return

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

    def _aplicar_proyecto_a_controles(self, proy: dict) -> None:
        if not proy:
            return
        for widget in (
            self.inp_proyecto, self.inp_cliente, self.inp_cotizacion,
            self.inp_revision, self.sp_ind_c, self.sp_ind_o,
            self.sp_fin, self.sp_util, self.sp_iva,
        ):
            widget.blockSignals(True)
        if proy.get("nombre"):
            self.inp_proyecto.setText(str(proy["nombre"]))
        if proy.get("cliente") is not None:
            self.inp_cliente.setText(str(proy["cliente"]))
        if proy.get("cotizacion"):
            self.inp_cotizacion.setText(str(proy["cotizacion"]))
        if proy.get("revision"):
            self.inp_revision.setText(str(proy["revision"]))
        for sp, key in (
            (self.sp_ind_c, "indirectos_campo"),
            (self.sp_ind_o, "indirectos_oficina"),
            (self.sp_fin, "financiamiento"),
            (self.sp_util, "utilidad"),
            (self.sp_iva, "iva"),
        ):
            if proy.get(key) is not None:
                try:
                    sp.setValue(float(proy[key]))
                except (TypeError, ValueError):
                    pass
        for widget in (
            self.inp_proyecto, self.inp_cliente, self.inp_cotizacion,
            self.inp_revision, self.sp_ind_c, self.sp_ind_o,
            self.sp_fin, self.sp_util, self.sp_iva,
        ):
            widget.blockSignals(False)

    def _usar_pu_oficial(self) -> bool:
        return not self.chk_formulas_vivas.isChecked()

    def _token_seleccionado(self) -> Optional[str]:
        idx = self.tbl_rev.currentIndex()
        if not idx.isValid():
            return None
        tok = self.model_rev.token_en_fila(idx.row())
        return str(tok) if tok is not None else None

    def _token_presupuesto_seleccionado(self) -> Optional[str]:
        idx = self.tbl_pres.currentIndex()
        if not idx.isValid():
            return None
        tok = self.model_pres.token_en_fila(idx.row())
        return str(tok) if tok is not None else None

    def _resultado_por_token(self, tok: str) -> Optional[dict]:
        if not self.estado_derivado:
            return None
        return next(
            (r for r in self.estado_derivado["resultados"] if r.get("_token") == tok),
            None,
        )

    def _actualizar_cabecera(self):
        if not self.resultados_base:
            self.lbl_header_proy.setText(
                "<b>Sin proyecto cargado</b> · Arrastra un .xlsx o .pontem.json aquí"
            )
            self.bar_avance.setVisible(False)
            self.lbl_header_total.setText("Total: $0.00")
            return
        nombre = self.inp_proyecto.text().strip() or "PROYECTO"
        archivo = self.archivo_path.name if self.archivo_path else (
            self.sesion_path.name if self.sesion_path else ""
        )
        extra = f" ({archivo})" if archivo else ""
        self.lbl_header_proy.setText(f"<b>{nombre}</b>{extra}")
        if self.estado_derivado:
            res = self.estado_derivado["resumen"]
            tot = self.estado_derivado["totales"]
            self.bar_avance.setVisible(True)
            self.bar_avance.setRange(0, max(1, int(res["total"])))
            self.bar_avance.setValue(int(res["resueltos"]))
            self.lbl_header_total.setText(f"Total: ${tot['gran_total']:,.2f}")

    def cargar_sesion_analizada(self, res: dict, nombre_archivo: str = "") -> None:
        """Inyecta una sesión analizada o restaurada (usado por workers y pruebas)."""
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
            self.btn_guardar_sesion, self.btn_ir_revision, self.btn_recomparar,
            self.btn_generar_validar, self.btn_exportar, self.btn_propuesta,
            self.btn_congelar_proyecto,
        ):
            b.setEnabled(True)
        self.btn_correr_ia.setEnabled(self._llm.disponible)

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
    # Acciones de proyecto: abrir .xlsx, guardar/abrir sesión, recientes
    # ------------------------------------------------------------------
    def _accion_elegir_repo(self):
        carpeta = QFileDialog.getExistingDirectory(
            self, "Seleccionar carpeta del repo Costeo", self.inp_repo.text()
        )
        if carpeta:
            self.inp_repo.setText(carpeta)

    def _accion_abrir(self):
        ruta, _ = QFileDialog.getOpenFileName(
            self, "Seleccionar archivo de entrada (.xlsx)", "", "Excel (*.xlsx)"
        )
        if ruta:
            self._iniciar_analisis_xlsx(Path(ruta))

    def _iniciar_analisis_xlsx(self, ruta: Path):
        self.archivo_path = ruta
        self.sesion_path = None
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
        if self.archivo_path:
            registrar_proyecto_reciente(
                self.archivo_path,
                nombre=self.inp_proyecto.text().strip() or self.archivo_path.stem,
                cliente=self.inp_cliente.text().strip(),
                tipo="xlsx",
            )
            self._refrescar_recientes()
        self.tabs.setCurrentIndex(1)  # Llevar directo al Paso 2: Revisión
        if res.get("ia_error"):
            QMessageBox.warning(self, "IA", str(res["ia_error"]))

    def _on_analisis_error(self, msg: str):
        self.progress.setVisible(False)
        self.btn_abrir.setEnabled(True)
        QMessageBox.critical(self, "Error en análisis", msg)
        self.statusBar().showMessage("Error en análisis.")

    def _accion_guardar_sesion(self):
        if not self.resultados_base:
            return
        sugerida = (
            str(self.sesion_path)
            if self.sesion_path
            else str(
                (self.archivo_path.parent if self.archivo_path else RAIZ / "salidas")
                / f"{self.proyecto_actual()['clave']}.pontem.json"
            )
        )
        ruta, _ = QFileDialog.getSaveFileName(
            self, "Guardar sesión de proyecto", sugerida, "Sesión PONTEM (*.pontem.json)"
        )
        if not ruta:
            return
        self.guardar_a_archivo_sesion(Path(ruta))
        self.statusBar().showMessage(f"Sesión guardada: {self.sesion_path}")

    def guardar_a_archivo_sesion(self, ruta: Path) -> Path:
        """Persiste la sesión actual en `.pontem.json` y actualiza recientes."""
        guardada = guardar_sesion_proyecto(
            ruta,
            proyecto=self.proyecto_actual(),
            archivo_entrada=self.archivo_path,
            repo_path=self.inp_repo.text().strip() or None,
            usar_pu_oficial=self._usar_pu_oficial(),
            conceptos=self.conceptos,
            resultados_base=self.resultados_base,
            tokens=self.tokens,
            correcciones=self.correcciones,
            apu_borradores=self.apu_borradores,
            ia_stats=self.ia_stats,
            proyecto_base_id=self.proyecto_base_id,
        )
        self.sesion_path = guardada
        registrar_proyecto_reciente(
            guardada,
            nombre=self.inp_proyecto.text().strip() or guardada.stem,
            cliente=self.inp_cliente.text().strip(),
            tipo="sesion",
        )
        self._refrescar_recientes()
        self._actualizar_cabecera()
        return guardada

    def _accion_abrir_sesion(self):
        ruta, _ = QFileDialog.getOpenFileName(
            self, "Abrir sesión de proyecto", str(RAIZ / "salidas"), "Sesión PONTEM (*.pontem.json)"
        )
        if ruta:
            self.cargar_archivo_sesion(Path(ruta))

    def cargar_archivo_sesion(
        self,
        ruta: Path,
        *,
        cost_client=None,
        apu_provider=None,
        reconectar_bd: bool = True,
    ) -> bool:
        """Restaura un proyecto guardado `.pontem.json`."""
        try:
            data = cargar_sesion_proyecto(ruta)
        except Exception as exc:
            QMessageBox.critical(self, "Error al abrir sesión", str(exc))
            return False

        self.sesion_path = Path(ruta)
        ent = data.get("archivo_entrada")
        self.archivo_path = Path(ent) if ent else None
        if data.get("repo_path"):
            self.inp_repo.setText(str(data["repo_path"]))
        self._aplicar_proyecto_a_controles(data.get("proyecto") or {})
        self.chk_formulas_vivas.blockSignals(True)
        self.chk_formulas_vivas.setChecked(not bool(data.get("usar_pu_oficial", False)))
        self.chk_formulas_vivas.blockSignals(False)
        self.apu_borradores = dict(data.get("apu_borradores") or {})
        self._seleccionar_proyecto_base_id(data.get("proyecto_base_id"))

        cc = cost_client
        ap = apu_provider
        matcher = None
        if reconectar_bd and cc is None:
            try:
                repo = self.inp_repo.text().strip() or None
                cc = ClienteCosteo(repo) if repo else ClienteCosteo()
                if not getattr(cc, "disponible", False):
                    cc = None
            except Exception:
                cc = None
        if reconectar_bd and ap is None and cc is not None:
            try:
                ap = ProveedorAPU(repo=str(cc.repo) if getattr(cc, "repo", None) else None)
                if ap.disponible:
                    ap.cargar_indice()
            except Exception:
                ap = None
        if cc is not None:
            try:
                matcher = crear_matcher_con_locales(cc)
            except Exception:
                matcher = None

        self.cargar_sesion_analizada(
            {
                "conceptos": data.get("conceptos") or [],
                "resultados": data.get("resultados_base") or [],
                "tokens": data.get("tokens") or [],
                "correcciones": data.get("correcciones") or {},
                "ia_stats": data.get("ia_stats"),
                "cost_client": cc,
                "apu_provider": ap,
                "matcher": matcher,
            },
            nombre_archivo=Path(ruta).name,
        )
        registrar_proyecto_reciente(
            ruta,
            nombre=self.inp_proyecto.text().strip() or Path(ruta).stem,
            cliente=self.inp_cliente.text().strip(),
            tipo="sesion",
        )
        self._refrescar_recientes()
        self.tabs.setCurrentIndex(1)
        return True

    def _refrescar_recientes(self):
        self.lst_recientes.clear()
        for item in listar_proyectos_recientes():
            tipo = "Sesión" if item.get("tipo") == "sesion" else "Excel"
            cli = f" · {item['cliente']}" if item.get("cliente") else ""
            li = QListWidgetItem(f"[{tipo}] {item.get('nombre', '')}{cli}\n{item.get('ruta', '')}")
            li.setData(Qt.UserRole, item)
            self.lst_recientes.addItem(li)

    def _accion_abrir_reciente(self, item=None):
        actual = item if isinstance(item, QListWidgetItem) else self.lst_recientes.currentItem()
        if actual is None:
            return
        info = actual.data(Qt.UserRole) or {}
        ruta = Path(str(info.get("ruta") or ""))
        if not ruta.exists():
            r_del = QMessageBox.question(
                self,
                "Proyecto reciente no encontrado",
                f"El archivo ya no existe:\n{ruta}\n\n¿Deseas quitarlo de la lista de recientes?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if r_del == QMessageBox.Yes:
                eliminar_proyecto_reciente(ruta)
                self._refrescar_recientes()
            return
        if str(ruta).lower().endswith(".pontem.json"):
            self.cargar_archivo_sesion(ruta)
        else:
            self._iniciar_analisis_xlsx(ruta)

    def _accion_quitar_reciente(self):
        actual = self.lst_recientes.currentItem()
        if actual is None:
            return
        info = actual.data(Qt.UserRole) or {}
        ruta = str(info.get("ruta") or "")
        if ruta:
            eliminar_proyecto_reciente(ruta)
            self._refrescar_recientes()

    def _accion_limpiar_recientes(self):
        if self.lst_recientes.count() == 0:
            return
        limpiar_proyectos_recientes()
        self._refrescar_recientes()

    # ------------------------------------------------------------------
    # Acciones de Revisión, IA, Presupuesto y Apu
    # ------------------------------------------------------------------
    def _accion_correr_ia(self):
        if not self.resultados_base or not self._llm.disponible:
            return
        if self.matcher is None and self.cost_client is not None:
            self.matcher = crear_matcher_con_locales(self.cost_client)
        if self.matcher is None:
            QMessageBox.warning(self, "IA", "No hay catálogo cargado para buscar candidatos.")
            return
        pend = sum(1 for r in self.resultados_base if r.get("estado") in ("dudoso", "sin_match"))
        if not pend:
            QMessageBox.information(self, "IA", "No hay conceptos pendientes para consultar con IA.")
            return
        self.btn_correr_ia.setEnabled(False)
        self.progress.setRange(0, 0)
        self.progress.setVisible(True)
        self.statusBar().showMessage(f"Consultando IA ({pend} pendientes)...")

        worker = IaWorker(
            llm_cliente=self._llm,
            resultados_base=self.resultados_base,
            buscar=self.matcher.candidatos_para_ia,
            cost_client=self.cost_client,
            auto_aplicar=self._llm_cfg.get("auto_aplicar", True),
            parent=self,
        )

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

        worker.progreso_ia.connect(self._on_progreso_ia)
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

    def _on_revision_editada(self, tok, columna: str, valor):
        self.correcciones = actualizar_correccion(self.correcciones, str(tok), **{columna: valor})
        self._refrescar_vistas()

    def _on_presupuesto_pu_editado(self, tok, columna: str, valor):
        if columna != "PU local":
            return
        self.correcciones = actualizar_correccion(self.correcciones, str(tok), pu_manual=valor)
        self._refrescar_vistas()

    def _on_doble_clic_revision(self, index):
        if not index.isValid():
            return
        col = str(self.model_rev.dataframe().columns[index.column()])
        if col in {"estado", "cantidad", "descripcion", "pu_manual"}:
            return
        self._accion_abrir_apu_modal()

    def _on_doble_clic_presupuesto(self, index):
        if not index.isValid():
            return
        col = str(self.model_pres.dataframe().columns[index.column()])
        if col == "PU local":
            return
        self._accion_abrir_apu_desde_presupuesto()

    def _abrir_modal_apu_para_token(self, tok: Optional[str]):
        if not tok or not self.estado_derivado:
            return
        res = self._resultado_por_token(tok)
        if res is None:
            return
        df_pres = self.model_pres.dataframe()
        pu_ef = float(df_pres.loc[tok, "PU"]) if (tok in df_pres.index and "PU" in df_pres.columns) else 0.0
        dlg = ApuConceptoDialog(
            token=tok,
            resultado=res,
            apu_actual=self.estado_derivado["apus"].get(tok),
            apu_original=self.estado_derivado["apus_originales"].get(tok),
            proyecto=self.proyecto_actual(),
            pu_efectivo_actual=pu_ef,
            presupuesto=self.archivo_path.name if self.archivo_path else "",
            on_proponer=self._accion_propuesta,
            on_abrir_apu_lab=lambda: self._abrir_apu_lab_para_token(tok),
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
            self._refrescar_vistas()

    def _accion_abrir_apu_modal(self):
        self._abrir_modal_apu_para_token(self._token_seleccionado())

    def _accion_abrir_apu_desde_presupuesto(self):
        self._abrir_modal_apu_para_token(self._token_presupuesto_seleccionado())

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

    def _abrir_apu_lab_para_token(self, tok: Optional[str]):
        res = self._resultado_por_token(tok) if (tok and self.estado_derivado) else None
        if res is None:
            tok = tok or "APU-NUEVO"
            res = {"id_entrada": tok, "concepto_entrada": "", "unidad_entrada": "m2"}
        dlg = ApuLabDialog(
            token=tok,
            resultado=res,
            datos_borrador=self.apu_borradores.get(tok),
            parent=self,
        )
        dlg.exec()
        if dlg.datos_borrador:
            self.apu_borradores[tok] = dlg.datos_borrador
            if self.estado_derivado:
                idx = self.tbl_rev.currentIndex()
                self._actualizar_detalle_fila(idx.row() if idx.isValid() else -1)
        self._refrescar_staging()

    def _accion_completar_apu(self):
        self._abrir_apu_lab_para_token(self._token_seleccionado())

    # ------------------------------------------------------------------
    # Paso 4: Generar y validar vista previa (unificado)
    # ------------------------------------------------------------------
    def _accion_generar_y_validar(self):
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
            extra_apu_overrides=self.estado_derivado.get("overrides_proyecto_base"),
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
        configurar_tabla_legible(
            self.tbl_val, anchos_extra={"Estado": 80, "Verificación": 320, "Detalle": 420}
        )
        self.txt_validacion.setPlainText(formatear_reporte(rep))
        if rep["ok"]:
            self.lbl_val_resumen.setText(
                f"✓ Libro íntegro: 0 errores, {len(rep['advertencias'])} advertencia(s)"
            )
            self.lbl_val_resumen.setStyleSheet("color: #2E7D32; font-weight: bold;")
        else:
            self.lbl_val_resumen.setText(
                f"✗ {len(rep['errores'])} error(es), {len(rep['advertencias'])} advertencia(s)"
            )
            self.lbl_val_resumen.setStyleSheet("color: #C62828; font-weight: bold;")
        self._actualizar_estado_vista_label()
        self.statusBar().showMessage("Vista previa construida y validada.")

    def _actualizar_estado_vista_label(self):
        firma_actual = self.estado_derivado.get("firma") if self.estado_derivado else None
        if not self.vista_path or not self.vista_firma:
            self.lbl_estado_vista.setText("Sin vista previa")
            self.lbl_estado_vista.setStyleSheet("color: #627D98;")
        elif self.vista_firma == firma_actual:
            self.lbl_estado_vista.setText(f"✓ Al día ({len(self.vista_hojas)} hojas)")
            self.lbl_estado_vista.setStyleSheet("color: #2E7D32; font-weight: bold;")
        else:
            self.lbl_estado_vista.setText("⚠ Desactualizada")
            self.lbl_estado_vista.setStyleSheet("color: #B26A00; font-weight: bold;")

    def _mostrar_hoja_libro(self, nombre: str):
        df = self.vista_hojas.get(nombre)
        self.model_hoja.actualizar(df if df is not None else pd.DataFrame())
        configurar_tabla_legible(
            self.tbl_hoja,
            anchos_extra={"C": 380, "B": 160, "A": 110},
            altura_fila=28,
            ajustar_filas=False,
        )

    # ------------------------------------------------------------------
    # Paso 5: Exportar, abrir carpeta, propuesta JSON y staging
    # ------------------------------------------------------------------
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
                "overrides_proyecto_base": self.estado_derivado.get("overrides_proyecto_base"),
                "apus_efectivos": self.estado_derivado.get("apus"),
                "registrar_proyecto": self.chk_congelar_al_exportar.isChecked(),
                "ruta_proyectos_db": self.proyectos_db_path,
            },
            parent=self,
        )

        def _ok(res: dict):
            xlsx = Path(res["xlsx"])
            self.ultima_carpeta_salida = xlsx.parent
            self.btn_abrir_carpeta.setEnabled(True)
            msg = f"Excel: {xlsx}"
            if res.get("pdf"):
                msg += f"\nPDF: {res['pdf']}"
            elif res.get("pdf_error"):
                msg += f"\nAviso PDF: {res['pdf_error']}"
            reg_p = res.get("proyecto_registrado")
            if reg_p:
                msg += (
                    f"\nPrecios congelados ({reg_p['nombre']}): "
                    f"{reg_p['insumos']} insumos · {reg_p['conceptos']} conceptos"
                )
                self._refrescar_proyectos_base()
            self.lbl_ultimo_entregable.setText(msg)
            QMessageBox.information(self, "Exportación completa", msg)
            self.statusBar().showMessage("Exportación completa.")

        worker.completado.connect(_ok)
        worker.error.connect(lambda m: QMessageBox.critical(self, "Error al exportar", m))
        worker.finished.connect(lambda: self._liberar_worker(worker))
        self._workers.append(worker)
        worker.start()

    def _accion_abrir_carpeta_salida(self):
        if self.ultima_carpeta_salida and self.ultima_carpeta_salida.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.ultima_carpeta_salida)))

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
    # Proyectos registrados y prioridad en Órdenes de Cambio (B-46)
    # ------------------------------------------------------------------
    def _refrescar_proyectos_base(self):
        prev_id = self.proyecto_base_id
        self.cmb_proyecto_base.blockSignals(True)
        self.cmb_proyecto_base.clear()
        self.cmb_proyecto_base.addItem("Ninguno — usar precios vigentes del catálogo", None)
        for p in listar_proyectos_registrados(self.proyectos_db_path):
            rev = f" · {p['revision']}" if p.get("revision") else ""
            fecha = str(p.get("fecha_registro") or "")[:10]
            etq = (
                f"#{p['id']} · {p['nombre']}{rev} ({fecha}) — "
                f"{p.get('n_insumos', 0)} ins. / {p.get('n_conceptos', 0)} conc."
            )
            self.cmb_proyecto_base.addItem(etq, int(p["id"]))
        if prev_id is not None:
            idx = self.cmb_proyecto_base.findData(int(prev_id))
            if idx >= 0:
                self.cmb_proyecto_base.setCurrentIndex(idx)
        self.cmb_proyecto_base.blockSignals(False)

    def _seleccionar_proyecto_base_id(self, proyecto_id: Optional[int]):
        self._refrescar_proyectos_base()
        if proyecto_id is None:
            self.proyecto_base_id = None
            self.precios_proyecto_base = None
            self.cmb_proyecto_base.setCurrentIndex(0)
            return
        idx = self.cmb_proyecto_base.findData(int(proyecto_id))
        if idx >= 0:
            self.cmb_proyecto_base.setCurrentIndex(idx)
            self._on_cambiar_proyecto_base(idx)

    def _on_cambiar_proyecto_base(self, _idx: int = 0):
        pid = self.cmb_proyecto_base.currentData()
        if pid is None:
            self.proyecto_base_id = None
            self.precios_proyecto_base = None
            self.lbl_proyecto_base_info.setText(
                "Sin proyecto base: se usan los precios vigentes del catálogo."
            )
            self._refrescar_vistas()
            return
        datos = obtener_precios_proyecto(int(pid), self.proyectos_db_path)
        self.proyecto_base_id = int(pid) if datos else None
        self.precios_proyecto_base = datos
        if datos and self.chk_heredar_sobrecostos.isChecked():
            sc = datos.get("sobrecostos") or {}
            if sc:
                self._aplicar_proyecto_a_controles(sc)
        self._refrescar_vistas()

    def _accion_congelar_proyecto(self):
        if not self.estado_derivado:
            return
        reg = registrar_proyecto_precios(
            proyecto=self.proyecto_actual(),
            resultados=self.estado_derivado["resultados"],
            apus=self.estado_derivado["apus"],
            tokens=self.tokens,
            usar_pu_oficial=self._usar_pu_oficial(),
            presupuesto_archivo=self.archivo_path.name if self.archivo_path else "",
            ruta=self.proyectos_db_path,
        )
        self._refrescar_proyectos_base()
        QMessageBox.information(
            self,
            "Precios congelados",
            f"Proyecto '{reg['nombre']}' registrado (#{reg['proyecto_id']}).\n"
            f"Insumos guardados: {reg['insumos']} · Conceptos guardados: {reg['conceptos']}\n"
            f"Base local: {reg['db']}",
        )
        self.statusBar().showMessage(
            f"Precios del proyecto '{reg['nombre']}' congelados para órdenes de cambio."
        )

    # ------------------------------------------------------------------
    # Refresco de vistas
    # ------------------------------------------------------------------
    def _refrescar_vistas(self):
        if not self.resultados_base:
            self._actualizar_cabecera()
            return
        self.estado_derivado = calcular_estado_sesion(
            self.resultados_base,
            self.correcciones,
            self.tokens,
            cost_client=self.cost_client,
            apu_provider=self.apu_provider,
            proyecto=self.proyecto_actual(),
            usar_pu_oficial=self._usar_pu_oficial(),
            precios_proyecto=self.precios_proyecto_base,
        )
        if self.precios_proyecto_base:
            pinfo = self.precios_proyecto_base.get("proyecto") or {}
            st = self.estado_derivado.get("proyecto_base_stats") or {}
            self.lbl_proyecto_base_info.setText(
                f"Prioridad activa sobre '{pinfo.get('nombre', '')}' "
                f"({len(self.precios_proyecto_base.get('insumos') or {})} insumos / "
                f"{len(self.precios_proyecto_base.get('conceptos') or {})} conceptos registrados) · "
                f"Aplicados en esta sesión: {st.get('insumos_aplicados', 0)} insumo(s), "
                f"{st.get('conceptos_aplicados', 0)} concepto(s)."
            )
            self.lbl_proyecto_base_info.setStyleSheet("color: #0F766E; font-weight: bold; font-size: 11px;")
        else:
            self.lbl_proyecto_base_info.setText(
                "Sin proyecto base: se usan los precios vigentes del catálogo."
            )
            self.lbl_proyecto_base_info.setStyleSheet("color: #486581; font-size: 11px;")
        self._refrescar_tabla_revision()
        self._refrescar_tabla_presupuesto()
        self._actualizar_estado_vista_label()
        self._actualizar_cabecera()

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
        # Orden natural para comparar lado a lado: concepto de entrada junto a descripción sugerida
        orden_cols = [
            "id", "concepto", "descripcion", "unidad", "cantidad",
            "estado", "clave", "score", "pu_efectivo", "pu_manual",
            "importe", "aviso", "partida", "pu_sugerido", "candidatos", "origen",
        ]
        cols_presentes = [c for c in orden_cols if c in df.columns] + [
            c for c in df.columns if c not in orden_cols
        ]
        df = df[cols_presentes]

        self.model_rev.actualizar(df)
        configurar_tabla_legible(
            self.tbl_rev,
            anchos_extra={"concepto": 420, "descripcion": 390, "aviso": 260},
            altura_fila=36,
        )
        if self.model_rev.rowCount() > 0:
            self.tbl_rev.selectRow(0)
            self._actualizar_detalle_fila(0)
        else:
            self._actualizar_detalle_fila(-1)
        res = self.estado_derivado["resumen"]
        sin_p = self.estado_derivado["totales"].get("sin_precio", 0)
        self.lbl_kpis_rev.setText(
            f"Pendientes: {res['pendientes']} · Resueltos: {res['resueltos']} · "
            f"Sin precio ($0): {sin_p} · Total: {res['total']}"
        )

    def _opciones_candidatos_para_fila(self, res: dict) -> list[dict]:
        """Combina sugerencia/alternativas de IA y candidatos del matcher sin duplicar."""
        filas: list[dict] = []
        vistos: set[str] = set()

        def _agregar(clave: str, origen: str, score: float = 0.0, dims: str = "",
                     desc: str = "", uni: str = "", pu: float = 0.0):
            clave = str(clave or "").strip()
            if not clave or clave in vistos:
                return
            if (not desc or not uni) and self.cost_client is not None and hasattr(self.cost_client, "por_clave"):
                try:
                    cat = self.cost_client.por_clave(clave) or {}
                    desc = desc or str(cat.get("descripcion") or "")
                    uni = uni or str(cat.get("unidad") or "")
                    pu = pu or float(cat.get("precio_unitario") or 0)
                except Exception:
                    pass
            vistos.add(clave)
            filas.append({
                "Origen": origen,
                "clave": clave,
                "descripcion": desc,
                "unidad": uni,
                "PU": round(float(pu or 0), 2),
                "score": round(float(score or 0), 1),
                "dimensiones": dims,
            })

        # 1) Sugerencia principal y alternativas de IA
        if res.get("clave_ia"):
            conf = float(res.get("confianza_ia") or 0) * 100.0
            _agregar(str(res["clave_ia"]), f"IA ({conf:.0f}%)", score=conf)
        for alt in (res.get("alternativas_ia") or []):
            if isinstance(alt, dict):
                _agregar(
                    str(alt.get("clave") or ""),
                    "IA alternativa",
                    desc=str(alt.get("descripcion") or alt.get("motivo") or ""),
                )
            elif isinstance(alt, str) and alt.strip():
                _agregar(alt.strip(), "IA alternativa")

        # 2) Top candidatos del matcher
        for c in (res.get("candidatos") or []):
            _agregar(
                str(c.get("clave") or ""),
                "Catálogo",
                score=float(c.get("score") or 0),
                dims=str(c.get("dimensiones") or ""),
                desc=str(c.get("descripcion") or ""),
                uni=str(c.get("unidad") or ""),
                pu=float(c.get("precio_unitario") or 0),
            )
        return filas

    def _actualizar_detalle_fila(self, fila: int):
        tok = self.model_rev.token_en_fila(fila) if fila >= 0 else None
        if not tok:
            self.lbl_comp_entrada.setText("<b>Tu concepto (entrada):</b> selecciona una fila arriba.")
            self.lbl_detalle_rev.setText(
                "<b>Coincidencia actual:</b> doble clic en una fila para abrir su APU o elige una opción abajo."
            )
            self.model_cands_rev.actualizar(pd.DataFrame())
            self.btn_elegir_cand.setEnabled(False)
            return
        res = self._resultado_por_token(str(tok)) or {}
        cant = float(res.get("cantidad") or 0)
        self.lbl_comp_entrada.setText(
            f"<b>Tu concepto ({res.get('id_entrada', tok)}):</b> "
            f"{res.get('concepto_entrada') or '—'}<br>"
            f"<span style='color:#486581;'>Partida: {res.get('partida') or 'GENERAL'} · "
            f"Unidad: <b>{res.get('unidad_entrada') or '—'}</b> · Cantidad: <b>{cant:,.2f}</b></span>"
        )
        desc_cat = res.get("descripcion_sugerida") or "(sin coincidencia en catálogo)"
        partes = [
            f"<b>Coincidencia ({res.get('estado', '')} · {float(res.get('score') or 0):.1f}%):</b> "
            f"<code>{res.get('clave_sugerida') or '—'}</code> — {desc_cat}"
        ]
        extras = []
        if res.get("aviso"):
            extras.append(f"<b>Aviso:</b> {res['aviso']}")
        if res.get("motivo_ia"):
            extras.append(f"<b>IA ({float(res.get('confianza_ia') or 0):.0%}):</b> {res['motivo_ia']}")
        if str(tok) in self.apu_borradores:
            b = self.apu_borradores[str(tok)]
            extras.append(f"<b>Borrador Apu:</b> {b.get('borrador_codigo', '—')} ({b.get('estado', '—')})")
        if extras:
            partes.append("<br><span style='color:#486581;'>" + " · ".join(extras) + "</span>")
        self.lbl_detalle_rev.setText("".join(partes))

        opciones = self._opciones_candidatos_para_fila(res)
        self.model_cands_rev.actualizar(pd.DataFrame(opciones))
        configurar_tabla_legible(
            self.tbl_cands_rev, anchos_extra={"descripcion": 500, "Origen": 115}, altura_fila=34
        )
        tiene_op = len(opciones) > 0
        self.btn_elegir_cand.setEnabled(tiene_op)
        if tiene_op:
            self.tbl_cands_rev.selectRow(0)

    def _accion_elegir_candidato_inline(self):
        tok = self._token_seleccionado()
        idx = self.tbl_cands_rev.currentIndex()
        df_c = self.model_cands_rev.dataframe()
        if not tok or not idx.isValid() or df_c.empty:
            return
        clave = str(df_c.iloc[idx.row()].get("clave") or "").strip()
        if not clave:
            return
        self.correcciones = actualizar_correccion(
            self.correcciones, tok, clave=clave, estado="confirmado"
        )
        self._refrescar_vistas()
        self.statusBar().showMessage(f"Aplicada opción '{clave}' a {tok}.")

    def _refrescar_tabla_presupuesto(self):
        df = self.estado_derivado["df_pres"].copy()
        df.index = list(self.tokens)
        pu_cat = [float(r.get("pu_sugerido") or 0) for r in self.estado_derivado["resultados"]]
        pu_loc = [(self.correcciones.get(tok) or {}).get("pu_manual") for tok in self.tokens]
        if "PU" in df.columns:
            pos = list(df.columns).index("PU")
            df.insert(pos, "PU catálogo", pu_cat)
            df.insert(pos + 1, "PU local", pu_loc)
        self.model_pres.actualizar(df)
        configurar_tabla_legible(
            self.tbl_pres,
            anchos_extra={"Descripción": 480, "Partida": 165},
            altura_fila=36,
        )

        tot = self.estado_derivado["totales"]
        self.lbl_kpi_sub.setText(f"${tot['sin_iva']:,.2f}")
        self.lbl_kpi_iva.setText(f"${tot['iva']:,.2f}")
        self.lbl_kpi_tot.setText(f"${tot['gran_total']:,.2f}")
        self.lbl_kpi_sin.setText(str(tot.get("sin_precio", 0)))

    def _refrescar_staging(self):
        ruta = ruta_staging_db()
        filtro = self.cmb_stg_estado.currentText()
        estado = None if filtro == "Todos" else filtro
        filas = listar_propuestas_staging(ruta, estado=estado)
        self.lbl_staging.setText(f"Staging SQL local: {ruta} ({len(filas)} propuesta(s))")
        self.model_staging.actualizar(pd.DataFrame(filas))
        configurar_tabla_legible(self.tbl_staging, anchos_extra={"notas": 260})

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
