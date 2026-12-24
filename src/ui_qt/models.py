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
from PySide6.QtGui import QBrush, QColor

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
    """Modelo editable de componentes de un borrador `PU_LAB`."""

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
