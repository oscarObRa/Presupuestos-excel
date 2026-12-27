"""
dialogs.py
==========
Diálogos modales PySide6 del Presupuestador PONTEM (Fase 4):

- `ApuConceptoDialog` (B-21): abre el APU de un concepto con doble clic o botón,
  permite editar líneas, ajustar PU local, recordar precio local con vigencia
  (B-18) y generar borrador de propuesta JSON (B-20).
- `CatalogoDialog` (B-18): muestra candidatos del concepto, busca en el
  catálogo en vivo, aplica clave, guarda alias local por especificación (B-27)
  y permite capturar conceptos locales `LOCAL-xxxx`.
- `LocalDataDialog` (B-18): administra `datos_locales/` (aliases, conceptos
  locales y precios vigentes) con borrado directo.
- `ApuLabDialog` (Fases 1–3): flujo completo contra `PU_LAB` vía
  `src/apu_headless_client.py` (subproceso + JSON, en `QThread`) y promoción de
  borradores `aprobado` a `costos_staging.db` vía `sesion_service`. Nunca
  invoca `promover --confirmar` contra la BD canónica.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any, Callable, Optional

import pandas as pd
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSplitter,
    QTabWidget,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from src.apu_headless_client import (
    aprobar as apu_aprobar,
    crear_insumo_faltante as apu_crear_insumo,
    editar_componentes as apu_editar_componentes,
    exportar_excel as apu_exportar_excel,
    generar as apu_generar,
    listar as apu_listar,
    mensaje_error as apu_error,
    normalizar as apu_normalizar,
    obtener as apu_obtener,
    rechazar as apu_rechazar,
    validar as apu_validar,
)
from src.local_data import (
    cargar_aliases,
    cargar_conceptos,
    cargar_precios,
    guardar_alias,
    guardar_concepto_local,
    guardar_precio,
    indice_aliases,
    indice_conceptos,
    indice_precios,
    quitar_alias,
    quitar_concepto_local,
    quitar_precio,
)
from src.sesion_service import (
    ALCANCES_APU,
    TIPOS_COMP_APU,
    componentes_desde_df,
    df_componentes_apu,
    lineas_desde_tabla_apu,
    promover_borrador_a_staging,
)
from src.staging_client import obtener_estado_staging, ruta_staging_db
from src.ui_qt.models import (
    ApuTableModel,
    ComponentesApuModel,
    DataFrameTableModel,
    ajustar_tamano_ventana,
    configurar_tabla_legible,
)
from src.ui_qt.workers import FuncionWorker
from src.workbench import calcular_cd_apu, calcular_pu_apu, tabla_desglose


# ---------------------------------------------------------------------------
# 1. Diálogo de APU de un concepto (B-21)
# ---------------------------------------------------------------------------

class ApuConceptoDialog(QDialog):
    """Modal para editar el APU y el PU local de un concepto desde Revisión."""

    def __init__(
        self,
        *,
        token: str,
        resultado: dict,
        apu_actual: Optional[dict],
        apu_original: Optional[dict],
        proyecto: dict,
        pu_efectivo_actual: float,
        presupuesto: str = "",
        on_proponer: Optional[Callable[[], None]] = None,
        on_abrir_apu_lab: Optional[Callable[[], None]] = None,
        parent=None,
    ):
        super().__init__(parent)
        self.token = token
        self.resultado = resultado
        self.apu_actual = apu_actual
        self.apu_original = apu_original
        self.proyecto = proyecto
        self.presupuesto = presupuesto
        self._on_proponer = on_proponer
        self._on_abrir_apu_lab = on_abrir_apu_lab

        self.lineas_resultado: dict[str, dict] = {}
        self.usar_pu_resultado: bool = resultado.get("pu_manual") is not None
        self.pu_resultado: float = float(
            resultado.get("pu_manual")
            if resultado.get("pu_manual") is not None
            else pu_efectivo_actual
        )

        self.setWindowTitle(
            f"APU · {resultado.get('id_entrada', token)} ({resultado.get('clave_sugerida') or 'sin clave'})"
        )
        ajustar_tamano_ventana(self, 1160, 700)
        self._construir_ui(pu_efectivo_actual)

    def _construir_ui(self, pu_efectivo_actual: float):
        lay = QVBoxLayout(self)

        # Encabezado
        hdr = QLabel(
            f"<b>{self.resultado.get('id_entrada', self.token)}</b> · "
            f"{self.resultado.get('concepto_entrada', '')}<br>"
            f"<span style='color:#555;'>Clave: <b>{self.resultado.get('clave_sugerida') or '—'}</b> · "
            f"Unidad: <b>{self.resultado.get('unidad_sugerida') or self.resultado.get('unidad_entrada', '')}</b> · "
            f"Cantidad: <b>{float(self.resultado.get('cantidad') or 0):,.2f}</b> · "
            f"Estado: <b>{self.resultado.get('estado', '')}</b></span>"
        )
        hdr.setWordWrap(True)
        lay.addWidget(hdr)

        pu_cat = float(self.resultado.get("pu_sugerido") or 0)
        cant = float(self.resultado.get("cantidad") or 0)
        self.lbl_metricas = QLabel()
        self.lbl_metricas.setStyleSheet(
            "background:#F4F6F9; border:1px solid #D5DCE4; padding:6px; border-radius:4px;"
        )
        lay.addWidget(self.lbl_metricas)
        self._actualizar_metricas(pu_cat, pu_efectivo_actual, cant)

        # Tabla de desglose
        self.model_apu = ApuTableModel(parent=self)
        if self.apu_actual and self.apu_actual.get("insumos"):
            self.model_apu.actualizar(tabla_desglose(self.apu_actual, self.proyecto))
        self.model_apu.celda_editada.connect(self._recalcular_preview)

        self.tbl = QTableView()
        self.tbl.setModel(self.model_apu)
        self.tbl.setAlternatingRowColors(True)
        configurar_tabla_legible(
            self.tbl, anchos_extra={"Descripción": 460, "Insumo": 460, "Clave": 120}
        )
        lay.addWidget(self.tbl, 1)

        if not (self.apu_actual and self.apu_actual.get("insumos")):
            lbl_sin = QLabel("Este concepto no cuenta con desglose APU cargado; puedes capturar un PU local.")
            lbl_sin.setStyleSheet("color:#8A5A00;")
            lay.addWidget(lbl_sin)

        # Ajuste PU local + recordar precio (B-18)
        box_pu = QGroupBox("Ajuste de PU local (solo sesión u opcionalmente recordar con vigencia)")
        lay_pu = QHBoxLayout(box_pu)
        self.chk_pu = QCheckBox("Usar PU local fijo:")
        self.chk_pu.setChecked(self.usar_pu_resultado)
        self.sp_pu = QDoubleSpinBox()
        self.sp_pu.setRange(0.0, 1e9)
        self.sp_pu.setDecimals(4)
        self.sp_pu.setPrefix("$")
        self.sp_pu.setValue(self.pu_resultado)
        self.sp_pu.setEnabled(self.usar_pu_resultado)
        self.chk_pu.toggled.connect(self.sp_pu.setEnabled)

        self.btn_recordar_pu = QPushButton("Recordar PU para esta clave (local)")
        self.btn_recordar_pu.setEnabled(bool(self.resultado.get("clave_sugerida")))
        self.btn_recordar_pu.clicked.connect(self._recordar_precio_local)

        lay_pu.addWidget(self.chk_pu)
        lay_pu.addWidget(self.sp_pu)
        lay_pu.addStretch()
        lay_pu.addWidget(self.btn_recordar_pu)
        lay.addWidget(box_pu)

        # Botonera inferior
        foot = QHBoxLayout()
        btn_rest = QPushButton("Restaurar desglose original")
        btn_rest.setEnabled(bool(self.apu_original and self.apu_original.get("insumos")))
        btn_rest.clicked.connect(self._restaurar_original)
        foot.addWidget(btn_rest)

        if self._on_abrir_apu_lab is not None:
            btn_lab = QPushButton("Crear / mejorar con Apu (PU_LAB)")
            btn_lab.setObjectName("AccentBtn")
            btn_lab.clicked.connect(self._ir_a_apu_lab)
            foot.addWidget(btn_lab)

        if self._on_proponer is not None:
            btn_prop = QPushButton("Proponer este concepto (JSON)")
            btn_prop.clicked.connect(self._on_proponer)
            foot.addWidget(btn_prop)

        foot.addStretch()
        btns = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        btns.button(QDialogButtonBox.Save).setText("Guardar")
        btns.button(QDialogButtonBox.Cancel).setText("Cerrar")
        btns.accepted.connect(self._aceptar)
        btns.rejected.connect(self.reject)
        foot.addWidget(btns)
        lay.addLayout(foot)

    def _actualizar_metricas(self, pu_cat: float, pu_ef: float, cant: float):
        cd_txt = ""
        if self.apu_actual and self.apu_actual.get("insumos"):
            cd = calcular_cd_apu(self.apu_actual, self.proyecto)
            pu_apu = calcular_pu_apu(self.apu_actual, self.proyecto)
            cd_txt = f" · CD APU: <b>${cd:,.2f}</b> · PU APU: <b>${pu_apu:,.2f}</b>"
        self.lbl_metricas.setText(
            f"PU catálogo: <b>${pu_cat:,.2f}</b> · PU efectivo: <b>${pu_ef:,.2f}</b> · "
            f"Importe: <b>${pu_ef * cant:,.2f}</b>{cd_txt}"
        )

    def _recalcular_preview(self, *_args):
        df = self.model_apu.dataframe()
        if df.empty or "Cantidad" not in df.columns or "Costo unit." not in df.columns:
            return
        cd = 0.0
        for i in range(len(df)):
            try:
                imp = float(df.loc[df.index[i], "Cantidad"] or 0) * float(
                    df.loc[df.index[i], "Costo unit."] or 0
                )
            except (TypeError, ValueError):
                imp = 0.0
            if "Importe" in df.columns:
                df.loc[df.index[i], "Importe"] = round(imp, 2)
            cd += imp
        ind = cd * (
            float(self.proyecto.get("indirectos_campo", 0.14) or 0)
            + float(self.proyecto.get("indirectos_oficina", 0.05) or 0)
        )
        fin = (cd + ind) * float(self.proyecto.get("financiamiento", 0.0135) or 0)
        util = (cd + ind + fin) * float(self.proyecto.get("utilidad", 0.08) or 0)
        pu_calc = cd + ind + fin + util
        cant = float(self.resultado.get("cantidad") or 0)
        pu_cat = float(self.resultado.get("pu_sugerido") or 0)
        pu_ef = float(self.sp_pu.value()) if self.chk_pu.isChecked() else pu_calc
        self.lbl_metricas.setText(
            f"PU catálogo: <b>${pu_cat:,.2f}</b> · CD estimado: <b>${cd:,.2f}</b> · "
            f"PU venta APU: <b>${pu_calc:,.2f}</b> · Importe: <b>${pu_ef * cant:,.2f}</b>"
        )

    def _restaurar_original(self):
        if self.apu_original and self.apu_original.get("insumos"):
            self.model_apu.actualizar(tabla_desglose(self.apu_original, self.proyecto))
            configurar_tabla_legible(
                self.tbl, anchos_extra={"Descripción": 460, "Insumo": 460, "Clave": 120}
            )
            self._recalcular_preview()

    def _ir_a_apu_lab(self):
        if self._on_abrir_apu_lab is not None:
            self.reject()
            self._on_abrir_apu_lab()

    def _recordar_precio_local(self):
        clave = str(self.resultado.get("clave_sugerida") or "").strip()
        if not clave:
            return
        pu = float(self.sp_pu.value())
        hoy = date.today().isoformat()
        guardar_precio(
            clave,
            pu,
            desde=hoy,
            hasta="",
            motivo="Guardado desde modal APU (PySide6)",
            presupuesto=self.presupuesto,
            proyecto=str(self.proyecto.get("nombre") or ""),
        )
        QMessageBox.information(
            self,
            "Precio local guardado",
            f"Se guardó ${pu:,.2f} para la clave '{clave}' en datos_locales/precios.json (vigente desde {hoy}).",
        )

    def _aceptar(self):
        self.lineas_resultado = lineas_desde_tabla_apu(self.model_apu.dataframe(), self.apu_original)
        self.usar_pu_resultado = self.chk_pu.isChecked()
        self.pu_resultado = float(self.sp_pu.value())
        self.accept()


# ---------------------------------------------------------------------------
# 2. Diálogo de candidatos, búsqueda en catálogo y aprendizaje local (B-18)
# ---------------------------------------------------------------------------

class CatalogoDialog(QDialog):
    """Permite elegir candidato, buscar en catálogo, guardar alias o crear LOCAL-xxxx."""

    def __init__(
        self,
        *,
        resultado: dict,
        cost_client,
        proyecto: dict,
        presupuesto: str = "",
        parent=None,
    ):
        super().__init__(parent)
        self.resultado = resultado
        self.cost_client = cost_client
        self.proyecto = proyecto
        self.presupuesto = presupuesto

        self.clave_elegida: Optional[str] = None
        self.correccion_manual: Optional[dict] = None
        self.alias_guardado: bool = False

        self.setWindowTitle(f"Candidatos y catálogo · {resultado.get('id_entrada', '')}")
        ajustar_tamano_ventana(self, 1100, 660)
        self._construir_ui()

    def _construir_ui(self):
        lay = QVBoxLayout(self)

        desc_ent = str(self.resultado.get("concepto_entrada") or "")
        uni_ent = str(self.resultado.get("unidad_entrada") or "")
        lbl = QLabel(
            f"<b>Entrada:</b> {desc_ent}<br>"
            f"<span style='color:#555;'>Unidad: <b>{uni_ent}</b> · "
            f"Clave actual: <b>{self.resultado.get('clave_sugerida') or '—'}</b> · "
            f"Aviso: {self.resultado.get('aviso') or 'ninguno'}</span>"
        )
        lbl.setWordWrap(True)
        lay.addWidget(lbl)

        tabs = QTabWidget()
        lay.addWidget(tabs, 1)

        # --- Tab 1: Candidatos y búsqueda ---
        w_bus = QWidget()
        lb = QVBoxLayout(w_bus)
        bar = QHBoxLayout()
        self.inp_q = QLineEdit(desc_ent[:80])
        self.inp_q.returnPressed.connect(self._buscar_catalogo)
        self.chk_misma_uni = QCheckBox(f"Filtrar unidad ({uni_ent})")
        self.chk_misma_uni.setChecked(bool(uni_ent))
        btn_buscar = QPushButton("Buscar en catálogo")
        btn_buscar.clicked.connect(self._buscar_catalogo)
        bar.addWidget(self.inp_q, 1)
        bar.addWidget(self.chk_misma_uni)
        bar.addWidget(btn_buscar)
        lb.addLayout(bar)

        self.model_cand = DataFrameTableModel(parent=self)
        self.tbl_cand = QTableView()
        self.tbl_cand.setModel(self.model_cand)
        self.tbl_cand.setSelectionBehavior(QTableView.SelectRows)
        self.tbl_cand.setSelectionMode(QTableView.SingleSelection)
        self.tbl_cand.setAlternatingRowColors(True)
        self.tbl_cand.doubleClicked.connect(lambda _: self._aplicar_seleccionado())
        lb.addWidget(self.tbl_cand, 1)

        self.chk_alias = QCheckBox("Guardar también como alias local (especificación + unidad, B-18/B-27)")
        lb.addWidget(self.chk_alias)

        acc = QHBoxLayout()
        btn_aplicar = QPushButton("Aplicar clave seleccionada")
        btn_aplicar.clicked.connect(self._aplicar_seleccionado)
        acc.addWidget(btn_aplicar)
        acc.addStretch()
        lb.addLayout(acc)
        tabs.addTab(w_bus, "Candidatos y búsqueda")

        # --- Tab 2: Capturar concepto local LOCAL-xxxx ---
        w_loc = QWidget()
        fl = QFormLayout(w_loc)
        self.inp_loc_desc = QLineEdit(desc_ent)
        self.inp_loc_uni = QLineEdit(uni_ent)
        self.sp_loc_pu = QDoubleSpinBox()
        self.sp_loc_pu.setRange(0.0, 1e9)
        self.sp_loc_pu.setDecimals(4)
        self.sp_loc_pu.setPrefix("$")
        self.sp_loc_pu.setValue(float(self.resultado.get("pu_manual") or 0.0))
        btn_crear_loc = QPushButton("Crear / actualizar LOCAL-xxxx y aplicar")
        btn_crear_loc.clicked.connect(self._crear_local)
        fl.addRow("Descripción:", self.inp_loc_desc)
        fl.addRow("Unidad:", self.inp_loc_uni)
        fl.addRow("PU local:", self.sp_loc_pu)
        fl.addRow("", btn_crear_loc)
        tabs.addTab(w_loc, "Concepto local (LOCAL-xxxx)")

        btns = QDialogButtonBox(QDialogButtonBox.Close)
        btns.rejected.connect(self.reject)
        lay.addWidget(btns)

        self._cargar_candidatos_iniciales()

    def _cargar_candidatos_iniciales(self):
        cands = self.resultado.get("candidatos") or []
        filas = [
            {
                "clave": c.get("clave", ""),
                "descripcion": c.get("descripcion", ""),
                "unidad": c.get("unidad", ""),
                "PU": float(c.get("precio_unitario") or 0),
                "score": float(c.get("score") or 0),
                "dimensiones": c.get("dimensiones", ""),
            }
            for c in cands
        ]
        self.model_cand.actualizar(pd.DataFrame(filas))
        configurar_tabla_legible(self.tbl_cand, anchos_extra={"descripcion": 480})

    def _buscar_catalogo(self):
        if self.cost_client is None or not hasattr(self.cost_client, "buscar"):
            return
        q = self.inp_q.text().strip()
        if not q:
            self._cargar_candidatos_iniciales()
            return
        uni = str(self.resultado.get("unidad_entrada") or "") if self.chk_misma_uni.isChecked() else None
        try:
            encontrados = self.cost_client.buscar(q, limite=30, unidad=uni or None)
        except TypeError:
            encontrados = self.cost_client.buscar(q, limite=30)
        filas = [
            {
                "clave": c.get("clave", ""),
                "descripcion": c.get("descripcion", ""),
                "unidad": c.get("unidad", ""),
                "PU": float(c.get("precio_unitario") or 0),
                "score": float(c.get("score") or 0),
                "dimensiones": "",
            }
            for c in (encontrados or [])
        ]
        self.model_cand.actualizar(pd.DataFrame(filas))
        configurar_tabla_legible(self.tbl_cand, anchos_extra={"descripcion": 480})

    def _aplicar_seleccionado(self):
        idx = self.tbl_cand.currentIndex()
        df = self.model_cand.dataframe()
        if not idx.isValid() or df.empty:
            return
        fila = df.iloc[idx.row()]
        clave = str(fila.get("clave") or "").strip()
        if not clave:
            return
        self.clave_elegida = clave
        if self.chk_alias.isChecked():
            guardar_alias(
                str(self.resultado.get("concepto_entrada") or ""),
                str(self.resultado.get("unidad_entrada") or ""),
                clave,
                descripcion=str(fila.get("descripcion") or ""),
                presupuesto=self.presupuesto,
                proyecto=str(self.proyecto.get("nombre") or ""),
                motivo="Guardado desde buscador (PySide6)",
            )
            self.alias_guardado = True
        self.accept()

    def _crear_local(self):
        desc = self.inp_loc_desc.text().strip()
        uni = self.inp_loc_uni.text().strip()
        pu = float(self.sp_loc_pu.value())
        if not desc:
            QMessageBox.warning(self, "Concepto local", "La descripción es obligatoria.")
            return
        _, clave = guardar_concepto_local(
            desc,
            uni,
            pu,
            presupuesto=self.presupuesto,
            proyecto=str(self.proyecto.get("nombre") or ""),
        )
        guardar_alias(
            str(self.resultado.get("concepto_entrada") or desc),
            str(self.resultado.get("unidad_entrada") or uni),
            clave,
            descripcion=desc,
            presupuesto=self.presupuesto,
            proyecto=str(self.proyecto.get("nombre") or ""),
            motivo="Concepto local creado en PySide6",
        )
        self.correccion_manual = {
            "clave": clave,
            "descripcion": desc,
            "unidad": uni,
            "pu_manual": round(pu, 4),
            "estado": "manual",
        }
        self.alias_guardado = True
        self.accept()


# ---------------------------------------------------------------------------
# 3. Administrador de datos locales (B-18)
# ---------------------------------------------------------------------------

class LocalDataDialog(QDialog):
    """Permite inspeccionar y eliminar registros en `datos_locales/`."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Aprendizaje local (datos_locales/)")
        ajustar_tamano_ventana(self, 1060, 600)
        self.hubo_cambios = False
        self._construir_ui()
        self._refrescar_todo()

    def _construir_ui(self):
        lay = QVBoxLayout(self)
        tabs = QTabWidget()
        lay.addWidget(tabs, 1)

        # Aliases
        w_al = QWidget()
        la = QVBoxLayout(w_al)
        self.model_al = DataFrameTableModel(parent=self)
        self.tbl_al = QTableView()
        self.tbl_al.setModel(self.model_al)
        self.tbl_al.setSelectionBehavior(QTableView.SelectRows)
        btn_del_al = QPushButton("Eliminar alias seleccionado")
        btn_del_al.clicked.connect(self._borrar_alias)
        la.addWidget(self.tbl_al, 1)
        la.addWidget(btn_del_al)
        tabs.addTab(w_al, "Aliases")

        # Conceptos locales
        w_co = QWidget()
        lc = QVBoxLayout(w_co)
        self.model_co = DataFrameTableModel(parent=self)
        self.tbl_co = QTableView()
        self.tbl_co.setModel(self.model_co)
        self.tbl_co.setSelectionBehavior(QTableView.SelectRows)
        btn_del_co = QPushButton("Eliminar concepto LOCAL seleccionado")
        btn_del_co.clicked.connect(self._borrar_concepto)
        lc.addWidget(self.tbl_co, 1)
        lc.addWidget(btn_del_co)
        tabs.addTab(w_co, "Conceptos LOCAL")

        # Precios locales
        w_pr = QWidget()
        lp = QVBoxLayout(w_pr)
        self.model_pr = DataFrameTableModel(parent=self)
        self.tbl_pr = QTableView()
        self.tbl_pr.setModel(self.model_pr)
        self.tbl_pr.setSelectionBehavior(QTableView.SelectRows)
        btn_del_pr = QPushButton("Eliminar precio local seleccionado")
        btn_del_pr.clicked.connect(self._borrar_precio)
        lp.addWidget(self.tbl_pr, 1)
        lp.addWidget(btn_del_pr)
        tabs.addTab(w_pr, "Precios locales")

        btns = QDialogButtonBox(QDialogButtonBox.Close)
        btns.rejected.connect(self.accept)
        lay.addWidget(btns)

    def _refrescar_todo(self):
        al = list(indice_aliases(cargar_aliases()).values())
        self.model_al.actualizar(pd.DataFrame(al))
        configurar_tabla_legible(self.tbl_al, anchos_extra={"texto": 340, "descripcion": 340})
        co = list(indice_conceptos(cargar_conceptos()).values())
        self.model_co.actualizar(pd.DataFrame(co))
        configurar_tabla_legible(self.tbl_co, anchos_extra={"descripcion": 400})
        pr = list(indice_precios(cargar_precios()).values())
        self.model_pr.actualizar(pd.DataFrame(pr))
        configurar_tabla_legible(self.tbl_pr, anchos_extra={"motivo": 280})

    def _borrar_alias(self):
        idx = self.tbl_al.currentIndex()
        df = self.model_al.dataframe()
        if not idx.isValid() or df.empty:
            return
        fila = df.iloc[idx.row()]
        _, cambio = quitar_alias(str(fila.get("texto") or ""), str(fila.get("unidad") or ""))
        if cambio:
            self.hubo_cambios = True
            self._refrescar_todo()

    def _borrar_concepto(self):
        idx = self.tbl_co.currentIndex()
        df = self.model_co.dataframe()
        if not idx.isValid() or df.empty:
            return
        clave = str(df.iloc[idx.row()].get("clave") or "")
        _, cambio = quitar_concepto_local(clave)
        if cambio:
            self.hubo_cambios = True
            self._refrescar_todo()

    def _borrar_precio(self):
        idx = self.tbl_pr.currentIndex()
        df = self.model_pr.dataframe()
        if not idx.isValid() or df.empty:
            return
        clave = str(df.iloc[idx.row()].get("clave") or "")
        _, cambio = quitar_precio(clave)
        if cambio:
            self.hubo_cambios = True
            self._refrescar_todo()


# ---------------------------------------------------------------------------
# 4. Diálogo iterativo de Apu (PU_LAB) + normalización + staging SQL
# ---------------------------------------------------------------------------

class SeleccionarInsumoApuDialog(QDialog):
    """Mini-selector para elegir el insumo real normalizado por Apu o marcarlo como nuevo."""

    def __init__(
        self,
        *,
        texto_usuario: str,
        tipo: str,
        unidad: str,
        candidatos: list[dict],
        parent=None,
    ):
        super().__init__(parent)
        self.candidatos = list(candidatos or [])
        self.accion: str = "omitir"  # "usar" | "nuevo" | "omitir"
        self.elegido: Optional[dict] = None

        self.setWindowTitle("Normalizar insumo con Apu")
        ajustar_tamano_ventana(self, 960, 520)
        lay = QVBoxLayout(self)

        lbl = QLabel(
            f"<b>Insumo escrito:</b> {texto_usuario} "
            f"<span style='color:#486581;'>({tipo} · {unidad or 's/u'})</span><br>"
            "Elige el insumo real existente del catálogo para reemplazarlo en el cuadro, "
            "o márcalo como insumo nuevo para enviarlo al staging."
        )
        lbl.setWordWrap(True)
        lay.addWidget(lbl)

        filas = [
            {
                "clave": c.get("clave", ""),
                "descripcion": c.get("descripcion", ""),
                "unidad": c.get("unidad", ""),
                "tipo": c.get("tipo", tipo),
                "coincidencia": c.get("coincidencia", ""),
            }
            for c in self.candidatos
        ]
        self.model = DataFrameTableModel(pd.DataFrame(filas), parent=self)
        self.tbl = QTableView()
        self.tbl.setModel(self.model)
        self.tbl.setSelectionBehavior(QTableView.SelectRows)
        self.tbl.setSelectionMode(QTableView.SingleSelection)
        self.tbl.setAlternatingRowColors(True)
        configurar_tabla_legible(self.tbl, anchos_extra={"descripcion": 480})
        self.tbl.doubleClicked.connect(lambda _: self._usar_seleccionado())
        if self.candidatos:
            self.tbl.selectRow(0)
        lay.addWidget(self.tbl, 1)

        row = QHBoxLayout()
        btn_usar = QPushButton("Usar insumo seleccionado")
        btn_usar.setObjectName("PrimaryBtn")
        btn_usar.setEnabled(bool(self.candidatos))
        btn_usar.clicked.connect(self._usar_seleccionado)
        btn_nuevo = QPushButton("No existe — agregar como insumo nuevo (staging)")
        btn_nuevo.clicked.connect(self._marcar_nuevo)
        btn_omitir = QPushButton("Dejar sin cambios")
        btn_omitir.clicked.connect(self.reject)
        row.addWidget(btn_usar)
        row.addWidget(btn_nuevo)
        row.addStretch()
        row.addWidget(btn_omitir)
        lay.addLayout(row)

    def _usar_seleccionado(self):
        idx = self.tbl.currentIndex()
        if not idx.isValid() or not (0 <= idx.row() < len(self.candidatos)):
            return
        self.elegido = dict(self.candidatos[idx.row()])
        self.accion = "usar"
        self.accept()

    def _marcar_nuevo(self):
        self.accion = "nuevo"
        self.accept()


class ApuLabDialog(QDialog):
    """Orquesta un borrador iterativo de Apu vía `apu_headless_client` y staging SQL.

    Flujo iterativo:
      1. `Generar propuesta con Apu` -> llena el cuadro editable de componentes.
      2. Edita cantidades/descripciones, agrega (`+ Agregar insumo`) o quita renglones.
      3. `Normalizar insumos con Apu` -> convierte lo escrito (ej. "concreto de 250")
         al insumo real del catálogo (`clave` + `descripcion` + `unidad`). Si no existe,
         pregunta al usuario si desea agregarlo como insumo nuevo al staging (`id_temporal`).
      4. Repite los pasos 2 y 3 las veces necesarias -> `Validar` -> `Aprobar` ->
         `Promover borrador aprobado a staging SQL`.

    Invariantes:
    - Invoca a `PU_LAB` únicamente vía `src/apu_headless_client.py`.
    - Nunca escribe en `costos_canonico.db`.
    """

    def __init__(
        self,
        *,
        token: str,
        resultado: dict,
        datos_borrador: Optional[dict] = None,
        staging_db: Optional[str | Path] = None,
        on_elegir_normalizacion: Optional[Callable[[str, str, str, list[dict]], tuple[str, Optional[dict]]]] = None,
        on_confirmar_faltante: Optional[Callable[[str, str, str], bool]] = None,
        parent=None,
    ):
        super().__init__(parent)
        self.token = token
        self.resultado = resultado
        self.datos_borrador: Optional[dict[str, Any]] = dict(datos_borrador) if datos_borrador else None
        self.staging_db = staging_db
        self.insumos_nuevos_staging: list[dict[str, Any]] = []
        self.ultima_validacion: Optional[dict[str, Any]] = None
        self._modificado_sin_verificar: bool = False
        self._on_elegir_normalizacion = on_elegir_normalizacion
        self._on_confirmar_faltante = on_confirmar_faltante
        self._workers: list[FuncionWorker] = []

        self.setWindowTitle(f"Crear / verificar PU con Apu (PU_LAB) · {resultado.get('id_entrada', token)}")
        ajustar_tamano_ventana(self, 1240, 800)
        self._construir_ui()
        self._pintar_borrador()

    def _construir_ui(self):
        lay = QVBoxLayout(self)
        lay.setSpacing(8)

        # Paso 1: Solicitud a Apu o reapertura de borrador existente (sin apretar en 1 sola fila)
        box_req = QGroupBox("1. Crear propuesta con Apu o abrir borrador para verificar / corregir")
        lr_v = QVBoxLayout(box_req)
        lr_v.setSpacing(6)

        lr1 = QHBoxLayout()
        self.inp_concepto = QLineEdit(str(self.resultado.get("concepto_entrada") or ""))
        self.inp_concepto.setPlaceholderText("Describe el concepto completo para generar su APU...")
        self.inp_unidad = QLineEdit(str(self.resultado.get("unidad_entrada") or "m2"))
        self.inp_unidad.setMaximumWidth(85)
        lr1.addWidget(QLabel("Concepto:"))
        lr1.addWidget(self.inp_concepto, 1)
        lr1.addWidget(QLabel("Unidad:"))
        lr1.addWidget(self.inp_unidad)
        lr_v.addLayout(lr1)

        lr_act = QHBoxLayout()
        self.cmb_alcance = QComboBox()
        for k, txt in ALCANCES_APU.items():
            self.cmb_alcance.addItem(txt, k)
        self.inp_actor = QLineEdit("USUARIO")
        self.inp_actor.setMaximumWidth(130)
        self.btn_generar = QPushButton("Generar propuesta con Apu")
        self.btn_generar.setObjectName("PrimaryBtn")
        self.btn_generar.clicked.connect(self._accion_generar)
        self.btn_recargar = QPushButton("Recargar borrador")
        self.btn_recargar.clicked.connect(self._accion_recargar)

        lr_act.addWidget(QLabel("Alcance:"))
        lr_act.addWidget(self.cmb_alcance, 1)
        lr_act.addWidget(QLabel("Actor:"))
        lr_act.addWidget(self.inp_actor)
        lr_act.addWidget(self.btn_generar)
        lr_act.addWidget(self.btn_recargar)
        lr_v.addLayout(lr_act)

        # Reabrir cualquier borrador existente en PU_LAB para volver a verificarlo
        lr2 = QHBoxLayout()
        self.cmb_borradores_lab = QComboBox()
        self.cmb_borradores_lab.setPlaceholderText("Borradores existentes en PU_LAB...")
        self.btn_listar_lab = QPushButton("Listar borradores de Apu")
        self.btn_listar_lab.clicked.connect(self._accion_listar_borradores)
        self.btn_abrir_borrador_lab = QPushButton("Abrir borrador seleccionado")
        self.btn_abrir_borrador_lab.setEnabled(False)
        self.btn_abrir_borrador_lab.clicked.connect(self._accion_abrir_borrador_seleccionado)
        lr2.addWidget(QLabel("Volver a verificar un borrador:"))
        lr2.addWidget(self.cmb_borradores_lab, 1)
        lr2.addWidget(self.btn_listar_lab)
        lr2.addWidget(self.btn_abrir_borrador_lab)
        lr_v.addLayout(lr2)
        lay.addWidget(box_req)

        # Estado del borrador + leyenda visual
        self.lbl_estado = QLabel("Sin borrador generado aún.")
        self.lbl_estado.setStyleSheet(
            "background:#F4F6F9; border:1px solid #D5DCE4; padding:7px 10px; border-radius:4px;"
        )
        lay.addWidget(self.lbl_estado)

        # Paso 2: Matriz editable e iterativa + panel persistente de verificación (con splitter)
        tabs = QTabWidget()
        lay.addWidget(tabs, 1)

        w_comp = QWidget()
        lc = QVBoxLayout(w_comp)
        lc.setSpacing(6)

        ayuda_row = QHBoxLayout()
        lbl_ayuda = QLabel(
            "<b>Ciclo iterativo:</b> Edita/agrega renglones (ej. <i>concreto de 250</i>) → "
            "<b>Normalizar insumos con Apu</b> → <b>Guardar y verificar borrador</b>. "
            "<span style='color:#2E7D32;'>Verde = insumo real</span> · "
            "<span style='color:#B26A00;'>Ámbar = falta normalizar</span> · "
            "<span style='color:#1D4ED8;'>Azul = insumo nuevo → staging</span>."
        )
        lbl_ayuda.setWordWrap(True)
        lbl_ayuda.setStyleSheet("color:#486581; font-size:11px;")
        self.chk_cols_avanzadas = QCheckBox("Mostrar columnas avanzadas")
        self.chk_cols_avanzadas.setChecked(False)
        self.chk_cols_avanzadas.toggled.connect(lambda _: self._aplicar_layout_tabla_comp())
        ayuda_row.addWidget(lbl_ayuda, 1)
        ayuda_row.addWidget(self.chk_cols_avanzadas)
        lc.addLayout(ayuda_row)

        self.model_comp = ComponentesApuModel(parent=self)
        self.model_comp.celda_editada.connect(self._marcar_modificado)
        self.tbl_comp = QTableView()
        self.tbl_comp.setModel(self.model_comp)
        self.tbl_comp.setSelectionBehavior(QTableView.SelectRows)
        self.tbl_comp.setSelectionMode(QTableView.SingleSelection)
        self.tbl_comp.setAlternatingRowColors(True)

        bc = QHBoxLayout()
        self.btn_add_comp = QPushButton("+ Agregar insumo")
        self.btn_add_comp.clicked.connect(self._accion_agregar_renglon)
        self.btn_del_comp = QPushButton("- Quitar renglón")
        self.btn_del_comp.clicked.connect(self._accion_quitar_renglon)
        self.btn_normalizar_comp = QPushButton("Normalizar insumos con Apu")
        self.btn_normalizar_comp.setObjectName("PrimaryBtn")
        self.btn_normalizar_comp.clicked.connect(self._accion_normalizar_iterativo)
        self.btn_guardar_comp = QPushButton("Guardar y verificar borrador")
        self.btn_guardar_comp.clicked.connect(self._accion_guardar_y_verificar)
        self.btn_validar = QPushButton("Solo verificar ahora")
        self.btn_validar.clicked.connect(self._accion_validar)
        self.btn_exp_xlsx = QPushButton("Exportar Excel Apu")
        self.btn_exp_xlsx.clicked.connect(self._accion_exportar_excel)

        for b in (
            self.btn_add_comp, self.btn_del_comp, self.btn_normalizar_comp,
            self.btn_guardar_comp, self.btn_validar, self.btn_exp_xlsx,
        ):
            bc.addWidget(b)
        bc.addStretch()

        # Panel superior (tabla + botones) y panel inferior (verificación) en splitter redimensionable
        w_sup = QWidget()
        lsup = QVBoxLayout(w_sup)
        lsup.setContentsMargins(0, 0, 0, 0)
        lsup.addWidget(self.tbl_comp, 1)
        lsup.addLayout(bc)

        box_val = QGroupBox("Resultado de verificación del APU (visible mientras corriges)")
        lv = QVBoxLayout(box_val)
        lv.setContentsMargins(8, 6, 8, 6)
        self.lbl_val_apu = QLabel("Aún no se ha verificado este borrador.")
        self.lbl_val_apu.setStyleSheet("color:#486581; font-weight:bold;")
        self.txt_val_apu = QPlainTextEdit()
        self.txt_val_apu.setReadOnly(True)
        lv.addWidget(self.lbl_val_apu)
        lv.addWidget(self.txt_val_apu, 1)

        split_apu = QSplitter(Qt.Vertical)
        split_apu.addWidget(w_sup)
        split_apu.addWidget(box_val)
        split_apu.setSizes([360, 145])
        lc.addWidget(split_apu, 1)

        tabs.addTab(w_comp, "2. Matriz de componentes y verificación")

        self.txt_notas = QPlainTextEdit()
        self.txt_notas.setReadOnly(True)
        tabs.addTab(self.txt_notas, "Alertas, supuestos e insumos nuevos")

        # Paso 3: Decisión y staging SQL (nunca escribe en costos_canonico.db)
        foot = QHBoxLayout()
        self.btn_aprobar = QPushButton("Aprobar borrador")
        self.btn_aprobar.clicked.connect(self._accion_aprobar)
        self.btn_rechazar = QPushButton("Rechazar borrador")
        self.btn_rechazar.clicked.connect(self._accion_rechazar)
        self.btn_staging = QPushButton("Promover borrador aprobado a staging SQL")
        self.btn_staging.clicked.connect(self._accion_promover_staging)
        foot.addWidget(self.btn_aprobar)
        foot.addWidget(self.btn_rechazar)
        foot.addWidget(self.btn_staging)
        foot.addStretch()

        self.lbl_busy = QLabel("")
        foot.addWidget(self.lbl_busy)
        btns = QDialogButtonBox(QDialogButtonBox.Close)
        btns.rejected.connect(self.accept)
        foot.addWidget(btns)
        lay.addLayout(foot)

    def _codigo_actual(self) -> str:
        return str((self.datos_borrador or {}).get("borrador_codigo") or "").strip()

    def _pintar_borrador(self):
        d = self.datos_borrador or {}
        codigo = self._codigo_actual()
        estado = str(d.get("estado") or "").strip().lower()
        clave = str(d.get("clave_concepto") or "—")
        tiene = bool(codigo)

        stg_db = ruta_staging_db(self.staging_db)
        est_stg = obtener_estado_staging(codigo, ruta=stg_db) if codigo else None
        txt_stg = (
            f" · Staging: <b>{est_stg['estado_costeo']}</b>"
            if est_stg
            else f" · Staging local: <code>{stg_db.name}</code>"
        )
        n_nuevos = len(self.insumos_nuevos_staging)
        txt_nuevos = f" · Insumos nuevos → staging: <b>{n_nuevos}</b>" if n_nuevos else ""

        if tiene:
            self.lbl_estado.setText(
                f"Borrador: <b>{codigo}</b> · Clave provisional: <b>{clave}</b> · "
                f"Estado: <b>{estado or '—'}</b>{txt_nuevos}{txt_stg}"
            )
            comps = d.get("componentes") or []
            self.model_comp.actualizar(df_componentes_apu(comps))
            notas = []
            if d.get("alertas"):
                notas.append("=== ALERTAS ===\n" + "\n".join(f"- {a}" for a in d["alertas"]))
            if d.get("supuestos"):
                notas.append("=== SUPUESTOS ===\n" + "\n".join(f"- {s}" for s in d["supuestos"]))
            if self.insumos_nuevos_staging:
                notas.append(
                    "=== INSUMOS NUEVOS REGISTRADOS PARA STAGING ===\n"
                    + "\n".join(
                        f"- {x.get('id_temporal', '')} | {x.get('tipo', '')} | "
                        f"{x.get('descripcion', '')} ({x.get('unidad', '')})"
                        for x in self.insumos_nuevos_staging
                    )
                )
            self.txt_notas.setPlainText("\n\n".join(notas) or "Sin alertas ni supuestos.")
        else:
            self.lbl_estado.setText(f"Sin borrador generado aún.{txt_stg}")
            self.model_comp.actualizar(df_componentes_apu([]))
            self.txt_notas.setPlainText("")

        for b in (
            self.btn_recargar, self.btn_guardar_comp, self.btn_validar,
            self.btn_exp_xlsx, self.btn_aprobar, self.btn_rechazar,
        ):
            b.setEnabled(tiene)
        self.btn_normalizar_comp.setEnabled(self.model_comp.rowCount() > 0)
        self.btn_staging.setEnabled(tiene and estado == "aprobado" and stg_db is not None)
        self._aplicar_layout_tabla_comp()

    def _aplicar_layout_tabla_comp(self):
        """Deja la descripción amplia y oculta columnas técnicas si no se piden."""
        configurar_tabla_legible(
            self.tbl_comp,
            anchos_extra={"descripcion": 430, "clave": 115, "id_temporal": 115, "nota": 210},
        )
        avanzadas = {
            "modo_cantidad", "factor_desperdicio", "es_porcentual",
            "es_estimado", "requiere_revision", "confianza",
        }
        mostrar = self.chk_cols_avanzadas.isChecked()
        cols = list(self.model_comp.dataframe().columns)
        for i, col in enumerate(cols):
            self.tbl_comp.setColumnHidden(i, (not mostrar) and (col in avanzadas))

    def _correr(self, msg: str, fn: Callable[[], Any], on_ok: Callable[[Any], None]):
        self.lbl_busy.setText(msg)
        self.setEnabled(False)
        worker = FuncionWorker(fn, parent=self)

        def _done(res):
            self.setEnabled(True)
            self.lbl_busy.setText("")
            on_ok(res)

        def _err(err_msg: str):
            self.setEnabled(True)
            self.lbl_busy.setText("")
            QMessageBox.critical(self, "Apu (PU_LAB)", err_msg)

        worker.completado.connect(_done)
        worker.error.connect(_err)
        worker.finished.connect(lambda: self._liberar(worker))
        self._workers.append(worker)
        worker.start()

    def _liberar(self, w):
        if w in self._workers:
            self._workers.remove(w)
        w.deleteLater()

    def _marcar_modificado(self, *_args):
        self._modificado_sin_verificar = True
        self.lbl_val_apu.setText(
            "⚠ Matriz modificada — pulsa 'Guardar y verificar borrador' para volver a validar."
        )
        self.lbl_val_apu.setStyleSheet("color:#B26A00; font-weight:bold;")

    def _pintar_validacion(self, resp: dict):
        if not resp.get("ok"):
            err = apu_error(resp)
            self.lbl_val_apu.setText(f"✗ Error al verificar: {err}")
            self.lbl_val_apu.setStyleSheet("color:#C62828; font-weight:bold;")
            self.txt_val_apu.setPlainText(err)
            return
        data = resp.get("data") or {}
        self.ultima_validacion = data
        self._modificado_sin_verificar = False
        bloqueos = data.get("bloqueos") or []
        advs = data.get("advertencias") or []
        pre = data.get("pre_promocion") or {}
        pre_errs = pre.get("errores") or []
        pre_advs = pre.get("advertencias") or []

        lineas: list[str] = []
        for b in bloqueos:
            lineas.append(f"[BLOQUEO] {b}")
        for e in pre_errs:
            lineas.append(f"[PRE-PROMOCIÓN] {e}")
        for a in advs:
            lineas.append(f"[ADVERTENCIA] {a}")
        for pa in pre_advs:
            lineas.append(f"[AVISO PRE-PROMOCIÓN] {pa}")

        valido = bool(data.get("valido", True)) and not bloqueos and not pre_errs
        if valido:
            self.lbl_val_apu.setText(
                f"✓ Verificado sin bloqueos ({len(advs) + len(pre_advs)} advertencia(s)) — listo para aprobar o seguir corrigiendo."
            )
            self.lbl_val_apu.setStyleSheet("color:#2E7D32; font-weight:bold;")
        else:
            self.lbl_val_apu.setText(
                f"✗ Requiere corrección: {len(bloqueos) + len(pre_errs)} bloqueo(s), {len(advs) + len(pre_advs)} advertencia(s)."
            )
            self.lbl_val_apu.setStyleSheet("color:#C62828; font-weight:bold;")
        self.txt_val_apu.setPlainText("\n".join(lineas) or "Sin bloqueos ni advertencias.")

    def _accion_agregar_renglon(self):
        fila = self.model_comp.agregar_fila()
        self.btn_normalizar_comp.setEnabled(True)
        self._aplicar_layout_tabla_comp()
        self._marcar_modificado()
        col_desc = list(self.model_comp.dataframe().columns).index("descripcion")
        idx = self.model_comp.index(fila, col_desc)
        self.tbl_comp.selectRow(fila)
        self.tbl_comp.setCurrentIndex(idx)
        self.tbl_comp.edit(idx)

    def _accion_quitar_renglon(self):
        idx = self.tbl_comp.currentIndex()
        if idx.isValid():
            self.model_comp.quitar_fila(idx.row())
            self.btn_normalizar_comp.setEnabled(self.model_comp.rowCount() > 0)
            self._marcar_modificado()

    def _filas_para_normalizar(self) -> list[int]:
        """Devuelve índices de filas con texto sin `clave` ni `id_temporal`.

        Si todas ya tienen clave/id_temporal, toma la fila seleccionada para
        permitir re-normalizarla bajo demanda.
        """
        df = self.model_comp.dataframe()
        pendientes: list[int] = []
        for i in range(len(df)):
            fila = df.iloc[i]
            desc = str(fila.get("descripcion") or "").strip()
            clave = str(fila.get("clave") or "").strip()
            id_t = str(fila.get("id_temporal") or "").strip()
            if desc and not clave and not id_t:
                pendientes.append(i)
        if pendientes:
            return pendientes
        idx = self.tbl_comp.currentIndex()
        if idx.isValid() and 0 <= idx.row() < len(df):
            if str(df.iloc[idx.row()].get("descripcion") or "").strip():
                return [idx.row()]
        return []

    def _normalizar_filas_con_fn(
        self,
        filas: list[int],
        *,
        fn_normalizar: Callable[[str, Optional[str]], dict],
        fn_crear_faltante: Callable[[str, str, str], dict],
        guardar_en_lab: bool = True,
    ) -> dict[str, int]:
        """Ejecuta el ciclo iterativo de normalización sobre `filas`.

        Reemplaza cada insumo encontrado por su `clave`/`descripcion`/`unidad`
        real del catálogo, o pregunta si agregar el insumo faltante para staging.
        """
        df = self.model_comp.dataframe()
        resumen = {"normalizados": 0, "nuevos_staging": 0, "omitidos": 0}

        for r in filas:
            if not (0 <= r < len(df)):
                continue
            fila = df.iloc[r]
            desc = str(fila.get("descripcion") or "").strip()
            tipo = str(fila.get("tipo") or "material").strip() or "material"
            uni = str(fila.get("unidad") or "pza").strip() or "pza"
            if not desc:
                continue

            resp = fn_normalizar(desc, tipo)
            cands = ((resp.get("data") or {}).get("candidatos") or []) if resp.get("ok") else []

            accion = "omitir"
            elegido = None
            if cands:
                if self._on_elegir_normalizacion is not None:
                    accion, elegido = self._on_elegir_normalizacion(desc, tipo, uni, cands)
                else:
                    dlg = SeleccionarInsumoApuDialog(
                        texto_usuario=desc, tipo=tipo, unidad=uni, candidatos=cands, parent=self
                    )
                    dlg.exec()
                    accion, elegido = dlg.accion, dlg.elegido
            else:
                accion = "nuevo"

            if accion == "usar" and elegido:
                self.model_comp.aplicar_normalizacion_en_fila(
                    r,
                    clave=str(elegido.get("clave") or ""),
                    id_temporal="",
                    descripcion=str(elegido.get("descripcion") or desc),
                    unidad=str(elegido.get("unidad") or uni),
                    nota="Normalizado con Apu",
                    requiere_revision=False,
                )
                resumen["normalizados"] += 1
            elif accion == "nuevo":
                if self._on_confirmar_faltante is not None:
                    confirmar = bool(self._on_confirmar_faltante(desc, tipo, uni))
                else:
                    r_msg = QMessageBox.question(
                        self,
                        "Insumo no encontrado en catálogo",
                        f"El insumo '{desc}' ({tipo} · {uni}) no existe en el catálogo.\n\n"
                        "¿Deseas agregarlo como insumo nuevo para enviarlo en el staging SQL?",
                        QMessageBox.Yes | QMessageBox.No,
                        QMessageBox.Yes,
                    )
                    confirmar = r_msg == QMessageBox.Yes

                if confirmar:
                    resp_f = fn_crear_faltante(desc, uni, tipo)
                    if resp_f.get("ok"):
                        id_temp = str(
                            (resp_f.get("data") or {}).get("id_temporal")
                            or f"TMP-NEW-{len(self.insumos_nuevos_staging) + 1:03d}"
                        )
                        self.model_comp.aplicar_normalizacion_en_fila(
                            r,
                            clave="",
                            id_temporal=id_temp,
                            descripcion=desc,
                            unidad=uni,
                            nota="Insumo nuevo → staging",
                            requiere_revision=True,
                        )
                        self.insumos_nuevos_staging.append({
                            "id_temporal": id_temp,
                            "tipo": tipo,
                            "descripcion": desc,
                            "unidad": uni,
                        })
                        resumen["nuevos_staging"] += 1
                    else:
                        QMessageBox.warning(self, "Insumo faltante", apu_error(resp_f))
                        resumen["omitidos"] += 1
                else:
                    resumen["omitidos"] += 1
            else:
                resumen["omitidos"] += 1

        if guardar_en_lab and self._codigo_actual() and (resumen["normalizados"] or resumen["nuevos_staging"]):
            self._accion_guardar_y_verificar()
        return resumen

    def _accion_normalizar_iterativo(self):
        filas = self._filas_para_normalizar()
        if not filas:
            QMessageBox.information(
                self,
                "Normalizar con Apu",
                "Agrega un renglón o escribe una descripción en la tabla para normalizarla con Apu.",
            )
            return

        df = self.model_comp.dataframe()
        consultas = [
            (
                r,
                str(df.iloc[r].get("descripcion") or "").strip(),
                str(df.iloc[r].get("tipo") or "material").strip() or "material",
            )
            for r in filas
        ]

        def _buscar_todos():
            return {r: apu_normalizar(desc, tipo=tipo, limite=8) for r, desc, tipo in consultas}

        def _tras_busqueda(resultados_norm: dict[int, dict]):
            actor = self.inp_actor.text().strip() or "USUARIO"
            cod = self._codigo_actual() or None

            def _fn_norm(desc: str, tipo: Optional[str]) -> dict:
                for r_idx, d_txt, _t in consultas:
                    if d_txt == desc and r_idx in resultados_norm:
                        return resultados_norm[r_idx]
                return apu_normalizar(desc, tipo=tipo, limite=8)

            def _fn_crear(desc: str, uni: str, tipo: str) -> dict:
                return apu_crear_insumo(
                    desc,
                    uni,
                    tipo=tipo,
                    borrador_codigo=cod,
                    justificacion="Alta iterativa desde Presupuestos PySide6",
                    actor=actor,
                )

            resumen = self._normalizar_filas_con_fn(
                filas,
                fn_normalizar=_fn_norm,
                fn_crear_faltante=_fn_crear,
                guardar_en_lab=True,
            )
            QMessageBox.information(
                self,
                "Normalización completada",
                f"Insumos normalizados: {resumen['normalizados']}\n"
                f"Insumos nuevos agregados para staging: {resumen['nuevos_staging']}\n"
                f"Sin cambios: {resumen['omitidos']}",
            )

        self._correr(
            f"Normalizando {len(filas)} insumo(s) con Apu...",
            _buscar_todos,
            _tras_busqueda,
        )

    def _accion_listar_borradores(self):
        def _ok(resp: dict):
            if not resp.get("ok"):
                QMessageBox.warning(self, "Borradores de Apu", apu_error(resp))
                return
            data = resp.get("data") or {}
            items = data.get("borradores") if isinstance(data, dict) else (data if isinstance(data, list) else [])
            self.cmb_borradores_lab.clear()
            for b in items or []:
                if not isinstance(b, dict):
                    continue
                cod = str(b.get("borrador_codigo") or b.get("codigo") or "").strip()
                if not cod:
                    continue
                est = str(b.get("estado") or "")
                desc = str(b.get("concepto") or b.get("descripcion") or "")[:65]
                self.cmb_borradores_lab.addItem(f"{cod} [{est}] · {desc}", cod)
            self.btn_abrir_borrador_lab.setEnabled(self.cmb_borradores_lab.count() > 0)
            if self.cmb_borradores_lab.count() == 0:
                QMessageBox.information(self, "Borradores de Apu", "No hay borradores guardados en PU_LAB todavía.")

        self._correr("Listando borradores en PU_LAB...", lambda: apu_listar(limite=50), _ok)

    def _accion_abrir_borrador_seleccionado(self):
        cod = self.cmb_borradores_lab.currentData()
        if not cod:
            return
        self._correr(
            f"Abriendo borrador {cod}...",
            lambda: apu_obtener(str(cod)),
            self._manejar_resp_borrador_y_verificar,
        )

    def _accion_generar(self):
        concepto = self.inp_concepto.text().strip()
        unidad = self.inp_unidad.text().strip() or "m2"
        alcance = self.cmb_alcance.currentData() or "ambiguo"
        if not concepto:
            QMessageBox.warning(self, "Apu", "Escribe la descripción del concepto para generar su APU.")
            return
        self._correr(
            "Generando propuesta con Apu...",
            lambda: apu_generar(concepto, unidad, alcance),
            self._manejar_resp_borrador_y_verificar,
        )

    def _accion_recargar(self):
        cod = self._codigo_actual()
        if not cod:
            return
        self._correr("Recargando borrador...", lambda: apu_obtener(cod), self._manejar_resp_borrador_y_verificar)

    def _manejar_resp_borrador(self, resp: dict):
        if resp.get("ok"):
            self.datos_borrador = resp.get("data") or {}
            self._pintar_borrador()
        else:
            QMessageBox.warning(self, "Apu", apu_error(resp))

    def _manejar_resp_borrador_y_verificar(self, resp: dict):
        if not resp.get("ok"):
            QMessageBox.warning(self, "Apu", apu_error(resp))
            return
        self.datos_borrador = resp.get("data") or {}
        self._pintar_borrador()
        cod = self._codigo_actual()
        if cod:
            self._correr("Verificando borrador en Apu...", lambda: apu_validar(cod), self._pintar_validacion)

    def _accion_guardar_y_verificar(self):
        cod = self._codigo_actual()
        if not cod:
            return
        orig = (self.datos_borrador or {}).get("componentes") or []
        nuevos = componentes_desde_df(self.model_comp.dataframe(), orig)
        actor = self.inp_actor.text().strip() or "USUARIO"

        def _guardar_y_validar():
            r_ed = apu_editar_componentes(cod, nuevos, actor=actor)
            if not r_ed.get("ok"):
                return {"editar": r_ed, "validar": None}
            r_val = apu_validar(cod)
            return {"editar": r_ed, "validar": r_val}

        def _ok(pack: dict):
            r_ed = pack["editar"]
            if not r_ed.get("ok"):
                QMessageBox.warning(self, "Guardar componentes", apu_error(r_ed))
                return
            self.datos_borrador = r_ed.get("data") or self.datos_borrador
            self._pintar_borrador()
            if pack["validar"] is not None:
                self._pintar_validacion(pack["validar"])

        self._correr("Guardando y verificando borrador...", _guardar_y_validar, _ok)

    def _accion_validar(self):
        cod = self._codigo_actual()
        if not cod:
            return
        self._correr("Verificando borrador...", lambda: apu_validar(cod), self._pintar_validacion)

    def _accion_exportar_excel(self):
        cod = self._codigo_actual()
        if not cod:
            return
        ruta, _ = QFileDialog.getSaveFileName(self, "Guardar Excel de Apu", f"{cod}.xlsx", "Excel (*.xlsx)")
        if not ruta:
            return

        def _ok(resp: dict):
            if resp.get("ok"):
                QMessageBox.information(self, "Exportar Excel Apu", f"Exportado a:\n{ruta}")
            else:
                QMessageBox.warning(self, "Exportar Excel Apu", apu_error(resp))

        self._correr("Exportando Excel...", lambda: apu_exportar_excel(cod, salida=ruta), _ok)

    def _accion_aprobar(self):
        cod = self._codigo_actual()
        if not cod:
            return
        actor = self.inp_actor.text().strip() or "USUARIO"
        self._correr(
            "Aprobando borrador...",
            lambda: apu_aprobar(cod, revisado_por=actor, aprobado_por=actor),
            self._manejar_resp_borrador,
        )

    def _accion_rechazar(self):
        cod = self._codigo_actual()
        if not cod:
            return
        actor = self.inp_actor.text().strip() or "USUARIO"
        self._correr(
            "Rechazando borrador...",
            lambda: apu_rechazar(cod, motivo="Rechazado desde PySide6", actor=actor),
            self._manejar_resp_borrador,
        )

    def _accion_promover_staging(self):
        if not self.datos_borrador:
            return
        actor = self.inp_actor.text().strip() or "USUARIO"
        borrador_envio = dict(self.datos_borrador)
        if self.insumos_nuevos_staging:
            borrador_envio["insumos_nuevos_staging"] = list(self.insumos_nuevos_staging)

        def _ok(res: dict):
            if res.get("ok"):
                QMessageBox.information(
                    self,
                    "Promovido a staging SQL",
                    f"Borrador {self._codigo_actual()} enviado a staging ({res.get('via')}).\n"
                    "Costeo validará e importará el APU y sus insumos nuevos a costos_canonico.db.",
                )
                self._pintar_borrador()
            else:
                QMessageBox.warning(self, "Staging SQL", str(res.get("error") or "Error desconocido"))

        self._correr(
            "Promoviendo a staging SQL...",
            lambda: promover_borrador_a_staging(
                borrador_envio,
                aprobado_por=actor,
                staging_db=self.staging_db,
            ),
            _ok,
        )
