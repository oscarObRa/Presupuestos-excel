"""
models.py
=========
Modelos Qt (`QAbstractTableModel`) sobre los DataFrames de `src/workbench.py`
y `src/sesion_service.py`.

Permiten editar Revisión, PU masivo de Presupuesto, APU y componentes de
`PU_LAB` directamente en `QTableView` con formato monetario/numérico, código de
colores por estado y sin congelar la interfaz.
"""

from __future__ import annotations

from typing import Optional

import pandas as pd
from PySide6.QtCore import QAbstractTableModel, QModelIndex, Qt, Signal
from PySide6.QtGui import QBrush, QColor, QGuiApplication
from PySide6.QtWidgets import QHeaderView, QTableView, QWidget

_COLS_MONEDA = {
    "pu_sugerido", "pu_manual", "pu_efectivo", "importe",
    "P.U.", "PU", "PU catálogo", "PU local", "PU efectivo",
    "Importe", "Costo unit.",
}
_COLS_DEC4 = {"Cantidad", "cantidad_apu", "rendimiento", "factor_desperdicio"}
_COLS_DEC2 = {"cantidad", "score", "confianza"}
_COLS_BOOL = {"es_porcentual", "es_estimado", "requiere_revision"}

_BG_ESTADO = {
    "sin_match": QColor("#FDECEC"),
    "dudoso": QColor("#FFF8E1"),
    "confirmado": QColor("#EEF7EE"),
    "confirmado_ia": QColor("#E8F5E9"),
    "manual": QColor("#EAF2FD"),
}

# Anchos recomendados (px) para que conceptos/descripciones se lean con amplitud
_ANCHOS_COLUMNA: dict[str, int] = {
    "#": 44,
    "id": 92,
    "Id": 92,
    "clave": 115,
    "Clave": 115,
    "id_temporal": 115,
    "tipo": 92,
    "Tipo": 92,
    "Origen": 110,
    "origen": 90,
    "estado": 108,
    "Estado": 100,
    "partida": 150,
    "Partida": 150,
    "concepto": 380,
    "Concepto": 380,
    "descripcion": 380,
    "Descripción": 420,
    "unidad": 72,
    "Unidad": 72,
    "cantidad": 88,
    "Cantidad": 92,
    "rendimiento": 96,
    "score": 68,
    "candidatos": 78,
    "coincidencia": 92,
    "dimensiones": 100,
    "pu_sugerido": 102,
    "pu_manual": 102,
    "pu_efectivo": 105,
    "PU": 105,
    "P.U.": 105,
    "PU catálogo": 105,
    "PU local": 105,
    "PU efectivo": 105,
    "Costo unit.": 105,
    "importe": 112,
    "Importe": 112,
    "Revisar": 68,
    "aviso": 260,
    "nota": 220,
    "Verificación": 290,
    "Detalle": 360,
    "borrador_codigo": 130,
    "clave_concepto": 120,
    "estado_costeo": 105,
    "aprobado_por_lab": 130,
    "notas": 220,
}

_COLS_DESCRIPCION = {"concepto", "Concepto", "descripcion", "Descripción", "Detalle"}


def configurar_tabla_legible(
    view: QTableView,
    *,
    anchos_extra: Optional[dict[str, int]] = None,
    altura_fila: int = 34,
    ajustar_filas: bool = True,
) -> None:
    """Aplica anchos amplios a columnas de concepto/descripción, word-wrap y altura cómoda."""
    model = view.model()
    if model is None:
        return
    view.setWordWrap(True)
    view.setTextElideMode(Qt.ElideRight)
    vh = view.verticalHeader()
    vh.setDefaultSectionSize(altura_fila)
    vh.setMinimumSectionSize(28)

    hh = view.horizontalHeader()
    hh.setSectionResizeMode(QHeaderView.Interactive)
    hh.setStretchLastSection(False)
    hh.setMinimumSectionSize(44)

    mapa = dict(_ANCHOS_COLUMNA)
    if anchos_extra:
        mapa.update(anchos_extra)

    ncols = model.columnCount()
    for c in range(ncols):
        nombre = str(model.headerData(c, Qt.Horizontal, Qt.DisplayRole) or "")
        ancho = mapa.get(nombre)
        if ancho is not None:
            view.setColumnWidth(c, ancho)
        else:
            view.setColumnWidth(c, 120)

    if ajustar_filas and model.rowCount() <= 400:
        view.resizeRowsToContents()
        for r in range(model.rowCount()):
            h = view.rowHeight(r)
            if h < altura_fila:
                view.setRowHeight(r, altura_fila)
            elif h > 76:
                view.setRowHeight(r, 76)


def ajustar_tamano_ventana(widget: QWidget, ancho: int, alto: int) -> None:
    """Dimensiona ventana/diálogo con amplitud sin salirse del monitor disponible."""
    screen = QGuiApplication.primaryScreen()
    if screen is not None:
        geo = screen.availableGeometry()
        max_w = max(860, int(geo.width() * 0.94))
        max_h = max(600, int(geo.height() * 0.92))
        widget.resize(min(ancho, max_w), min(alto, max_h))
    else:
        widget.resize(ancho, alto)


class DataFrameTableModel(QAbstractTableModel):
    """Modelo base de solo lectura/editable sobre un `pd.DataFrame`."""

    celda_editada = Signal(object, str, object)  # (index_key, nombre_col, nuevo_valor)

    def __init__(
        self,
        df: Optional[pd.DataFrame] = None,
        *,
        editables: Optional[set[str]] = None,
        col_estado: Optional[str] = None,
        parent=None,
    ):
        super().__init__(parent)
        self._df = df.copy() if df is not None else pd.DataFrame()
        self._editables = set(editables or ())
        self._col_estado = col_estado

    def actualizar(self, df: pd.DataFrame) -> None:
        self.beginResetModel()
        self._df = df.copy() if df is not None else pd.DataFrame()
        self.endResetModel()

    def dataframe(self) -> pd.DataFrame:
        return self._df

    def token_en_fila(self, fila: int):
        if 0 <= fila < len(self._df):
            return self._df.index[fila]
        return None

    # -- Qt model API ---------------------------------------------------
    def rowCount(self, parent: QModelIndex = QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._df.index)

    def columnCount(self, parent: QModelIndex = QModelIndex()) -> int:
        return 0 if parent.isValid() else len(self._df.columns)

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = Qt.DisplayRole):
        if role != Qt.DisplayRole:
            return None
        if orientation == Qt.Horizontal and 0 <= section < len(self._df.columns):
            return str(self._df.columns[section])
        if orientation == Qt.Vertical and 0 <= section < len(self._df.index):
            return str(self._df.index[section])
        return None

    def flags(self, index: QModelIndex):
        if not index.isValid():
            return Qt.NoItemFlags
        base = Qt.ItemIsEnabled | Qt.ItemIsSelectable
        col = str(self._df.columns[index.column()])
        if col in self._editables:
            base |= Qt.ItemIsEditable
        return base

    def data(self, index: QModelIndex, role: int = Qt.DisplayRole):
        if not index.isValid():
            return None
        val = self._df.iat[index.row(), index.column()]
        col = str(self._df.columns[index.column()])
        es_nulo = val is None or (isinstance(val, float) and pd.isna(val))

        if role == Qt.BackgroundRole and self._col_estado and self._col_estado in self._df.columns:
            est = str(self._df.iloc[index.row()][self._col_estado] or "").strip().lower()
            color = _BG_ESTADO.get(est)
            if color is not None:
                return QBrush(color)
            return None

        if role == Qt.ToolTipRole:
            if es_nulo:
                return None
            txt = str(val)
            return txt if len(txt) > 20 or col in _COLS_DESCRIPCION else None

        if role == Qt.EditRole:
            return "" if es_nulo else str(val)

        if role == Qt.DisplayRole:
            if es_nulo:
                return ""
            if col in _COLS_BOOL:
                return "Sí" if bool(val) else "No"
            if col in _COLS_MONEDA:
                try:
                    return f"${float(val):,.2f}"
                except (TypeError, ValueError):
                    return str(val)
            if col in _COLS_DEC4:
                try:
                    return f"{float(val):,.4f}"
                except (TypeError, ValueError):
                    return str(val)
            if col in _COLS_DEC2:
                try:
                    return f"{float(val):,.2f}"
                except (TypeError, ValueError):
                    return str(val)
            return str(val)

        if role == Qt.TextAlignmentRole:
            if col in _COLS_MONEDA or col in _COLS_DEC4 or col in _COLS_DEC2:
                return int(Qt.AlignRight | Qt.AlignVCenter)
            if col in _COLS_BOOL:
                return int(Qt.AlignCenter | Qt.AlignVCenter)
            return int(Qt.AlignLeft | Qt.AlignVCenter)

        return None

    def setData(self, index: QModelIndex, value, role: int = Qt.EditRole) -> bool:
        if role != Qt.EditRole or not index.isValid():
            return False
        col = str(self._df.columns[index.column()])
        if col not in self._editables:
            return False
        txt = str(value if value is not None else "").strip()
        nuevo = value
        if col in _COLS_BOOL:
            nuevo = txt.lower() in ("1", "true", "si", "sí", "s", "yes", "y")
        elif col in _COLS_MONEDA or col in _COLS_DEC4 or col in _COLS_DEC2:
            if txt == "":
                nuevo = None
            else:
                try:
                    nuevo = float(txt.replace("$", "").replace(",", ""))
                except ValueError:
                    return False
        self._df.iat[index.row(), index.column()] = nuevo
        self.dataChanged.emit(index, index, [Qt.DisplayRole, Qt.EditRole])
        self.celda_editada.emit(self._df.index[index.row()], col, nuevo)
        return True


class RevisionTableModel(DataFrameTableModel):
    """Modelo editable de la cola de Revisión con código de color por estado."""

    def __init__(self, df: Optional[pd.DataFrame] = None, parent=None):
        super().__init__(
            df,
            editables={"estado", "cantidad", "descripcion", "pu_manual"},
            col_estado="estado",
            parent=parent,
        )


class PresupuestoTableModel(DataFrameTableModel):
    """Modelo de Presupuesto con `PU local` editable (B-19)."""

    def __init__(self, df: Optional[pd.DataFrame] = None, parent=None):
        super().__init__(
            df,
            editables={"PU local"},
            col_estado="Estado",
            parent=parent,
        )


class ApuTableModel(DataFrameTableModel):
    """Modelo editable del desglose de un APU."""

    def __init__(self, df: Optional[pd.DataFrame] = None, parent=None):
        super().__init__(
            df,
            editables={"Cantidad", "Costo unit."},
            parent=parent,
        )


class ComponentesApuModel(DataFrameTableModel):
    """Modelo editable de componentes de un borrador `PU_LAB`.

    Resalta visualmente cada fila:
    - Verde: insumo normalizado con `clave` real del catálogo.
    - Azul: insumo nuevo registrado con `id_temporal` (viaja al staging).
    - Ámbar: fila nueva o editada pendiente de normalizar con Apu.
    Al editar `descripcion`, limpia `clave`/`id_temporal` para forzar
    re-normalización iterativa.
    """

    def __init__(self, df: Optional[pd.DataFrame] = None, parent=None):
        super().__init__(
            df,
            editables={
                "tipo", "clave", "id_temporal", "descripcion", "unidad",
                "modo_cantidad", "cantidad", "rendimiento",
                "factor_desperdicio", "es_porcentual", "nota",
            },
            parent=parent,
        )

    def data(self, index: QModelIndex, role: int = Qt.DisplayRole):
        if role == Qt.BackgroundRole and index.isValid() and not self._df.empty:
            fila = self._df.iloc[index.row()]
            clave = str(fila.get("clave") or "").strip()
            id_temp = str(fila.get("id_temporal") or "").strip()
            if clave:
                return QBrush(QColor("#EEF7EE"))
            if id_temp:
                return QBrush(QColor("#EAF2FD"))
            return QBrush(QColor("#FFF8E1"))
        return super().data(index, role)

    def setData(self, index: QModelIndex, value, role: int = Qt.EditRole) -> bool:
        if role != Qt.EditRole or not index.isValid():
            return False
        col = str(self._df.columns[index.column()])
        anterior = str(self._df.iat[index.row(), index.column()] or "").strip()
        ok = super().setData(index, value, role)
        if ok and col == "descripcion":
            nuevo_txt = str(value or "").strip()
            if nuevo_txt != anterior:
                r = index.row()
                if "clave" in self._df.columns:
                    self._df.at[self._df.index[r], "clave"] = ""
                if "id_temporal" in self._df.columns:
                    self._df.at[self._df.index[r], "id_temporal"] = ""
                if "requiere_revision" in self._df.columns:
                    self._df.at[self._df.index[r], "requiere_revision"] = True
                izq = self.index(r, 0)
                der = self.index(r, self.columnCount() - 1)
                self.dataChanged.emit(izq, der, [Qt.DisplayRole, Qt.EditRole, Qt.BackgroundRole])
        return ok

    def agregar_fila(
        self,
        *,
        tipo: str = "material",
        descripcion: str = "",
        unidad: str = "pza",
        cantidad: float = 1.0,
    ) -> int:
        from src.sesion_service import CAMPOS_COMP_APU

        nueva = {
            "tipo": tipo,
            "clave": "",
            "id_temporal": "",
            "descripcion": descripcion,
            "unidad": unidad,
            "modo_cantidad": "cantidad",
            "cantidad": float(cantidad),
            "rendimiento": None,
            "factor_desperdicio": 0.0,
            "es_porcentual": False,
            "es_estimado": False,
            "requiere_revision": True,
            "confianza": 0.8,
            "nota": "",
        }
        self.beginResetModel()
        cols = list(self._df.columns) if len(self._df.columns) else list(CAMPOS_COMP_APU)
        df_new = pd.DataFrame([nueva], columns=cols)
        self._df = pd.concat([self._df, df_new], ignore_index=True) if not self._df.empty else df_new
        self.endResetModel()
        return len(self._df) - 1

    def quitar_fila(self, fila: int) -> bool:
        if not (0 <= fila < len(self._df)):
            return False
        self.beginResetModel()
        self._df = self._df.drop(self._df.index[fila]).reset_index(drop=True)
        self.endResetModel()
        return True

    def aplicar_normalizacion_en_fila(
        self,
        fila: int,
        *,
        clave: str = "",
        id_temporal: str = "",
        descripcion: Optional[str] = None,
        unidad: Optional[str] = None,
        nota: Optional[str] = None,
        requiere_revision: bool = False,
    ) -> None:
        if not (0 <= fila < len(self._df)):
            return
        idx_lbl = self._df.index[fila]
        if "clave" in self._df.columns:
            self._df.at[idx_lbl, "clave"] = str(clave or "")
        if "id_temporal" in self._df.columns:
            self._df.at[idx_lbl, "id_temporal"] = str(id_temporal or "")
        if descripcion is not None and "descripcion" in self._df.columns:
            self._df.at[idx_lbl, "descripcion"] = str(descripcion)
        if unidad is not None and "unidad" in self._df.columns:
            self._df.at[idx_lbl, "unidad"] = str(unidad)
        if nota is not None and "nota" in self._df.columns:
            self._df.at[idx_lbl, "nota"] = str(nota)
        if "requiere_revision" in self._df.columns:
            self._df.at[idx_lbl, "requiere_revision"] = bool(requiere_revision)
        izq = self.index(fila, 0)
        der = self.index(fila, self.columnCount() - 1)
        self.dataChanged.emit(izq, der, [Qt.DisplayRole, Qt.EditRole, Qt.BackgroundRole])
