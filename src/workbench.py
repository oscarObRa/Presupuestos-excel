"""
workbench.py
============
Estación de trabajo de revisión (workbench) del presupuestador.

Cambio de centro de gravedad (docs/funciones_futuro.md §7):

    antes:  matchear -> generar libro -> corregir en Excel -> re-ejecutar
    ahora:  matchear -> revisar/corregir en la app -> exportar Excel + PDF

Este módulo NO depende de Streamlit: es el modelo de sesión que la app usa
para (1) aplicar correcciones sobre los resultados del matcheo, (2) mostrar
las hojas del libro antes de exportarlo y (3) alimentar al constructor con
los overrides (PU manual, clave elegida, desglose de APU).

Reglas:
- El Excel/PDF es la SALIDA, no el escritorio. El workbench solo decide qué
  se escribirá en él.
- Las correcciones viven en un dict `{token: {...}}` y NUNCA modifican el
  resultado original del matcher: se aplican sobre una copia.
- Los tokens son estables (id de entrada; si se repite, `id#2`, `id#3`...).
"""

from __future__ import annotations

import copy
import hashlib
import json
import math
import statistics
from pathlib import Path
from typing import Any, Optional

import pandas as pd

# ---------------------------------------------------------------------------
# Constantes del modelo de sesión
# ---------------------------------------------------------------------------

ESTADOS = ("confirmado", "confirmado_ia", "dudoso", "sin_match", "manual")
ESTADOS_CON_PRECIO = ("confirmado", "confirmado_ia", "dudoso", "manual")
# B-16: qué estados siguen requiriendo una decisión del usuario.
ESTADOS_PENDIENTES = ("dudoso", "sin_match")
ESTADOS_RESUELTOS = ("confirmado", "confirmado_ia", "manual")

ETIQUETAS_ESTADO = {
    "confirmado": "Confirmado",
    "confirmado_ia": "Confirmado (IA)",
    "dudoso": "Dudoso",
    "sin_match": "Sin match",
    "manual": "Manual",
}


def es_pendiente(estado: str) -> bool:
    """True si el concepto todavía requiere decisión (B-16)."""
    return str(estado or "sin_match") in ESTADOS_PENDIENTES


def estado_grupo(estado: str) -> str:
    """'pendiente' o 'resuelto', para segmentar la cola de revisión."""
    return "pendiente" if es_pendiente(estado) else "resuelto"


# ---------------------------------------------------------------------------
# Tokens de fila (id de entrada único dentro de la sesión)
# ---------------------------------------------------------------------------

def tokens_resultados(resultados: list[dict]) -> list[str]:
    """Token estable por fila, aunque el id de entrada se repita."""
    vistos: dict[str, int] = {}
    tokens: list[str] = []
    for res in resultados:
        base = str(res.get("id_entrada") or "SIN-ID").strip() or "SIN-ID"
        n = vistos.get(base, 0) + 1
        vistos[base] = n
        tokens.append(base if n == 1 else f"{base}#{n}")
    return tokens


# ---------------------------------------------------------------------------
# Correcciones
# ---------------------------------------------------------------------------

def correccion_vacia() -> dict:
    """Estructura de una corrección (todas las claves son opcionales)."""
    return {
        "clave": None,        # clave elegida a mano / candidato / "" = quitar
        "descripcion": None,  # texto mostrado (concepto nuevo o corregido)
        "unidad": None,
        "cantidad": None,
        "estado": None,
        "pu_manual": None,
        "lineas": None,       # {indice_linea: {"cantidad": x, "costo": y}}
        "nota": "",
    }


def _buscar_concepto(clave: str, cliente=None, apu_provider=None) -> dict:
    """Datos del catálogo para una clave (descripción, unidad, PU)."""
    clave = str(clave or "").strip()
    if not clave:
        return {}
    if cliente is not None and hasattr(cliente, "por_clave"):
        try:
            c = cliente.por_clave(clave)
            if c:
                return c
        except Exception:
            pass
    if apu_provider is not None:
        try:
            c = apu_provider.concepto(clave)
            if c:
                return c
        except Exception:
            pass
    return {}


def _aplicar_una(res: dict, corr: dict, cliente=None, apu_provider=None) -> None:
    """Aplica una corrección sobre un resultado (mutando la copia)."""
    if not corr:
        return

    estado_inicial = res.get("estado")
    clave_explicita = bool(str(corr.get("clave") or "").strip())

    # 1) Clave elegida (candidato o captura manual)
    if "clave" in corr and corr.get("clave") is not None:
        clave = str(corr.get("clave") or "").strip()
        if clave and clave != str(res.get("clave_sugerida") or ""):
            cat = _buscar_concepto(clave, cliente, apu_provider)
            res["clave_sugerida"] = clave
            res["metodo"] = "manual"
            res["score"] = 100.0
            if res.get("estado") in ("sin_match", "dudoso"):
                res["estado"] = "confirmado"
            if cat:
                if cat.get("descripcion"):
                    res["descripcion_sugerida"] = cat["descripcion"]
                if cat.get("unidad"):
                    res["unidad_sugerida"] = cat["unidad"]
                if cat.get("precio_unitario") is not None:
                    res["pu_sugerido"] = float(cat["precio_unitario"] or 0)
            res["aviso"] = ""
        elif not clave and res.get("clave_sugerida"):
            # El usuario decidió quitar el match: se cotiza en $0 y se marca.
            res["clave_sugerida"] = ""
            res["estado"] = "sin_match"
            res["metodo"] = "manual"
            res["score"] = 0.0

    # 2) Texto / unidad / cantidad
    if corr.get("descripcion") is not None and str(corr["descripcion"]).strip():
        res["descripcion_sugerida"] = str(corr["descripcion"]).strip()
    if corr.get("unidad") is not None and str(corr["unidad"]).strip():
        res["unidad_sugerida"] = str(corr["unidad"]).strip()
    if corr.get("cantidad") is not None:
        try:
            res["cantidad"] = float(corr["cantidad"])
        except (TypeError, ValueError):
            pass

    # 3) Estado
    estado = corr.get("estado")
    if estado in ESTADOS:
        res["estado"] = estado

    # 4) PU manual (manda sobre catálogo y APU)
    pu_manual = corr.get("pu_manual")
    if pu_manual is not None:
        try:
            pu = float(pu_manual)
            if not math.isnan(pu):
                res["pu_manual"] = round(pu, 4)
                res["metodo"] = "manual"
                # Un PU manual sin estado explícito convierte el concepto en
                # "manual" (se cotiza, aunque no exista en el catálogo).
                if not estado and res.get("estado") == "sin_match":
                    res["estado"] = "manual"
        except (TypeError, ValueError):
            pass

    # 5) Concepto manual: si provenía de sin_match y el usuario no asignó una
    # clave del catálogo, descartar el candidato rechazado (< 35 %) para no
    # heredar su clave/descripción en el presupuesto.
    if res.get("estado") == "manual" and estado_inicial == "sin_match" and not clave_explicita:
        res["clave_sugerida"] = "MANUAL"
        if not (corr.get("descripcion") is not None and str(corr["descripcion"]).strip()):
            res["descripcion_sugerida"] = ""
        if not (corr.get("unidad") is not None and str(corr["unidad"]).strip()):
            res["unidad_sugerida"] = ""
    elif res.get("estado") == "manual" and not str(res.get("clave_sugerida") or "").strip():
        res["clave_sugerida"] = "MANUAL"

    if corr.get("nota"):
        res["nota_workbench"] = str(corr["nota"])


def aplicar_correcciones(resultados: list[dict],
                         correcciones: Optional[dict] = None,
                         tokens: Optional[list[str]] = None,
                         cliente=None,
                         apu_provider=None) -> list[dict]:
    """Copia los resultados y aplica las correcciones del workbench.

    Devuelve una lista NUEVA (deepcopy) con una clave interna `_token` que
    liga cada fila con su corrección.
    """
    salida = copy.deepcopy(resultados)
    if tokens is None:
        tokens = tokens_resultados(salida)
    correcciones = correcciones or {}
    for res, tok in zip(salida, tokens):
        _aplicar_una(res, correcciones.get(tok) or {}, cliente, apu_provider)
        res["_token"] = tok
    return salida


def fusionar_edicion(resultados: list[dict],
                     correcciones: Optional[dict],
                     tokens: list[str],
                     df_editado: pd.DataFrame) -> tuple[dict, bool]:
    """Vuelca lo editado en el `st.data_editor` al dict de correcciones.

    Compara contra el resultado ORIGINAL del matcher (no contra el corregido)
    para que borrar un valor restaure el comportamiento automático.
    Devuelve (correcciones_nuevas, hubo_cambios).
    """
    corr = copy.deepcopy(correcciones or {})
    cambios = False

    for tok, res in zip(tokens, resultados):
        if tok not in df_editado.index:
            continue
        fila = df_editado.loc[tok]
        actual = dict(corr.get(tok) or {})
        antes = copy.deepcopy(actual)

        # Cantidad
        try:
            cant = fila.get("cantidad")
            if cant is not None and not pd.isna(cant):
                cant = float(cant)
                if abs(cant - float(res.get("cantidad") or 0)) > 1e-9:
                    actual["cantidad"] = cant
                else:
                    actual.pop("cantidad", None)
        except (TypeError, ValueError):
            pass

        # Estado
        est = str(fila.get("estado") or "").strip()
        if est in ESTADOS and est != str(res.get("estado") or ""):
            actual["estado"] = est
        else:
            actual.pop("estado", None)

        # Descripción mostrada (la original del matcher es la referencia)
        desc = str(fila.get("descripcion") or "").strip()
        desc_original = str(res.get("descripcion_sugerida")
                            or res.get("concepto_entrada") or "").strip()
        if desc and desc != desc_original:
            actual["descripcion"] = desc
        else:
            actual.pop("descripcion", None)

        # PU manual (vacío = usar catálogo/APU)
        pu = fila.get("pu_manual")
        try:
            if pu is None or pd.isna(pu) or str(pu).strip() == "":
                actual.pop("pu_manual", None)
            else:
                actual["pu_manual"] = round(float(pu), 4)
        except (TypeError, ValueError):
            actual.pop("pu_manual", None)

        actual = {k: v for k, v in actual.items()
                  if v is not None and not (isinstance(v, dict) and not v)
                  and not (isinstance(v, str) and not v.strip())}
        if actual != antes:
            corr[tok] = actual
            cambios = True

    return corr, cambios


def fusionar_pu(correcciones: Optional[dict],
                tokens: list[str],
                df_editado: pd.DataFrame) -> tuple[dict, bool]:
    """Vuelca SOLO la columna `pu_manual` de una tabla de ajuste de PU.

    A diferencia de `fusionar_edicion`, no toca estado/descripción/cantidad:
    sirve para la vista "Ajustar PU de todos los conceptos", donde se edita el
    precio sin cambiar el estado del match. `pu_manual` vacío = usar catálogo.
    """
    corr = copy.deepcopy(correcciones or {})
    cambios = False

    for tok in tokens:
        if tok not in df_editado.index:
            continue
        fila = df_editado.loc[tok]
        actual = dict(corr.get(tok) or {})
        antes = copy.deepcopy(actual)

        pu = fila.get("pu_manual")
        try:
            if pu is None or pd.isna(pu) or str(pu).strip() == "":
                actual.pop("pu_manual", None)
            else:
                actual["pu_manual"] = round(float(pu), 4)
        except (TypeError, ValueError):
            actual.pop("pu_manual", None)

        actual = {k: v for k, v in actual.items() if v is not None}
        if actual != antes:
            if actual:
                corr[tok] = actual
            else:
                corr.pop(tok, None)
            cambios = True

    return corr, cambios


def overrides_apu(correcciones: Optional[dict], resultados: list[dict],
                  tokens: list[str]) -> dict[str, dict]:
    """Overrides de desglose para el constructor: {token: {idx: cambios}} (B-32).

    Usa el token único (`id`, `id#2`…) en vez de `id_entrada` crudo para evitar
    colisiones cuando la entrada repite IDs; para IDs únicos el token coincide
    exactamente con `id_entrada`.
    """
    out: dict[str, dict] = {}
    correcciones = correcciones or {}
    for tok, res in zip(tokens, resultados):
        lineas = (correcciones.get(tok) or {}).get("lineas")
        if lineas:
            out[str(tok or res.get("id_entrada") or "")] = lineas
    return out


# ---------------------------------------------------------------------------
# Cálculo de APU (espejo de las fórmulas de la hoja APU de Excel)
# ---------------------------------------------------------------------------

def _es_linea_pct(ins: dict) -> bool:
    return "%" in str(ins.get("unidad", "")).upper()


def _importes_apu(apu: dict) -> tuple[float, float, float, float, float, list[float]]:
    """Costo directo y PU de venta de un APU tal como los calcula la hoja (B-28).

    La hoja APU agrupa por sección y las líneas '%' valen fracción x subtotal
    de Mano de Obra. Después aplica indirectos, financiamiento y utilidad de
    Variables:
        CI  = CD × (ind_campo + ind_oficina)
        Fin = (CD + CI) × financiamiento
        U   = (CD + CI + Fin) × utilidad
        PU  = CD + CI + Fin + U

    Devuelve (cd, ind, fin, util, pu, importes_por_linea) — importes en el MISMO
    orden que `apu['insumos']`.
    """
    insumos = apu.get("insumos") or []
    importes: list[float] = [0.0] * len(insumos)

    # Subtotal de mano de obra (solo líneas reales)
    mo = 0.0
    for ins in insumos:
        if str(ins.get("tipo", "")).lower() == "mano_obra" and not _es_linea_pct(ins):
            mo += float(ins.get("cantidad", 0) or 0) * float(ins.get("costo", 0) or 0)

    cd = 0.0
    for i, ins in enumerate(insumos):
        cant = float(ins.get("cantidad", 0) or 0)
        costo = float(ins.get("costo", 0) or 0)
        imp = cant * mo if _es_linea_pct(ins) else cant * costo
        importes[i] = imp
        cd += imp

    ind = cd * (float(apu.get("_ind_campo", 0.14)) + float(apu.get("_ind_oficina", 0.05)))
    fin = (cd + ind) * float(apu.get("_financiamiento", 0.0135))
    util = (cd + ind + fin) * float(apu.get("_utilidad", 0.08))
    return cd, ind, fin, util, cd + ind + fin + util, importes


def calcular_pu_apu(apu: dict, proyecto: Optional[dict] = None) -> float:
    """PU de venta que recalcularía la hoja APU (CD + Ind + Fin + Util)."""
    apu = dict(apu or {})
    proyecto = proyecto or {}
    apu["_ind_campo"] = float(proyecto.get("indirectos_campo", 0.14) or 0)
    apu["_ind_oficina"] = float(proyecto.get("indirectos_oficina", 0.05) or 0)
    apu["_financiamiento"] = float(proyecto.get("financiamiento", 0.0135) or 0)
    apu["_utilidad"] = float(proyecto.get("utilidad", 0.08) or 0)
    return _importes_apu(apu)[4]


def calcular_cd_apu(apu: dict, proyecto: Optional[dict] = None) -> float:
    apu = dict(apu or {})
    proyecto = proyecto or {}
    apu["_ind_campo"] = float(proyecto.get("indirectos_campo", 0.14) or 0)
    apu["_ind_oficina"] = float(proyecto.get("indirectos_oficina", 0.05) or 0)
    apu["_financiamiento"] = float(proyecto.get("financiamiento", 0.0135) or 0)
    apu["_utilidad"] = float(proyecto.get("utilidad", 0.08) or 0)
    return _importes_apu(apu)[0]


def aplicar_lineas_apu(apu: dict, lineas: Optional[dict]) -> dict:
    """Aplica overrides del workbench al desglose de un APU.

    `lineas` = {indice: {"cantidad": x, "costo": y}}. Devuelve una copia.
    """
    apu = copy.deepcopy(apu or {})
    if not lineas:
        return apu
    insumos = apu.get("insumos") or []
    for k, cambios in (lineas or {}).items():
        try:
            i = int(k)
        except (TypeError, ValueError):
            continue
        if not (0 <= i < len(insumos)) or not isinstance(cambios, dict):
            continue
        ins = insumos[i]
        if cambios.get("cantidad") is not None:
            ins["cantidad"] = float(cambios["cantidad"])
        if cambios.get("costo") is not None:
            ins["costo"] = float(cambios["costo"])
            # Marca para que la agregación de Insumos respete el costo capturado
            # aunque el mismo insumo venga con otra tasa de otra matriz.
            ins["costo_override"] = True
        ins["total"] = round(float(ins.get("cantidad", 0) or 0)
                              * float(ins.get("costo", 0) or 0), 4)
    apu["insumos"] = insumos
    return apu


def cargar_apus(resultados: list[dict], tokens: list[str],
                apu_provider=None, correcciones: Optional[dict] = None,
                precios_proyecto: Optional[dict] = None
                ) -> dict[str, dict]:
    """APU (con precios de proyecto base y overrides aplicados) por token."""
    cache: dict[str, dict] = {}
    if apu_provider is None:
        return cache
    correcciones = correcciones or {}
    from src.proyectos_precios import aplicar_precios_base_a_apu
    for tok, res in zip(tokens, resultados):
        if res.get("estado") not in ESTADOS_CON_PRECIO:
            continue
        clave = str(res.get("clave_sugerida") or "").strip()
        if not clave or clave == "MANUAL":
            continue
        try:
            apu = apu_provider.apu_de(clave)
        except Exception:
            apu = None
        if apu:
            if precios_proyecto:
                apu = aplicar_precios_base_a_apu(apu, precios_proyecto)
            apu = aplicar_lineas_apu(apu, (correcciones.get(tok) or {}).get("lineas"))
            cache[tok] = apu
    return cache


# ---------------------------------------------------------------------------
# Tablas de la sesión
# ---------------------------------------------------------------------------

def _con_precio(res: dict, apu: Optional[dict]) -> bool:
    return (res.get("estado") in ESTADOS_CON_PRECIO
            and bool(str(res.get("clave_sugerida") or "").strip()))


def _mediana_por_unidad(resultados: list[dict], apus: dict[str, dict],
                        tokens: list[str]) -> dict[str, float]:
    from src.matcher import normalizar_unidad as _norm_uni
    valores: dict[str, list[float]] = {}
    for tok, res in zip(tokens, resultados):
        if not _con_precio(res, apus.get(tok)):
            continue
        pu = float(res.get("pu_sugerido") or 0)
        if pu > 0:
            valores.setdefault(_norm_uni(res.get("unidad_entrada", "")), []).append(pu)
    return {u: statistics.median(v) for u, v in valores.items() if v}


def es_outlier(res: dict, apu: Optional[dict], medianas: dict[str, float]) -> bool:
    """Misma guardia que aplica el constructor antes de escribir el PU."""
    from src.matcher import normalizar_unidad as _norm_uni
    if res.get("estado") in ("confirmado", "confirmado_ia"):
        return False
    if res.get("pu_manual") is not None:
        return False
    u = _norm_uni(res.get("unidad_entrada", ""))
    med = medianas.get(u, 0) or 0
    pu = float(res.get("pu_sugerido") or 0)
    if med > 0 and pu > 12 * med:
        return True
    if apu:
        pu_desglose = float(apu.get("pu_matriz") or apu.get("pu_apu") or 0)
        if med > 0 and pu_desglose > 12 * med:
            return True
    return False


def pu_efectivo(res: dict, apu: Optional[dict], proyecto: Optional[dict],
                usar_pu_oficial: bool, revisar: bool = False) -> float:
    """PU que quedará en el Presupuesto con el estado actual."""
    if res.get("pu_manual") is not None:
        return round(float(res["pu_manual"]), 4)
    if revisar or not _con_precio(res, apu):
        return 0.0
    if usar_pu_oficial:
        if apu and apu.get("pu_oficial"):
            return round(float(apu["pu_oficial"]), 4)
        return round(float(res.get("pu_sugerido") or 0), 4)
    if apu and apu.get("insumos"):
        pu = calcular_pu_apu(apu, proyecto)
        if pu > 0:
            return round(pu, 4)
    return round(float(res.get("pu_sugerido") or 0), 4)


def tabla_revision(resultados: list[dict], tokens: list[str],
                   apus: Optional[dict[str, dict]] = None,
                   proyecto: Optional[dict] = None,
                   usar_pu_oficial: bool = False) -> pd.DataFrame:
    """Tabla editable de la pestaña Revisión.

    `resultados` deben venir YA corregidos (aplicar_correcciones).
    """
    apus = apus or {}
    proyecto = proyecto or {}
    medianas = _mediana_por_unidad(resultados, apus, tokens)
    filas = []
    for tok, res in zip(tokens, resultados):
        apu = apus.get(tok)
        revisar = es_outlier(res, apu, medianas)
        pu = pu_efectivo(res, apu, proyecto, usar_pu_oficial, revisar)
        candidatos = res.get("candidatos") or []
        filas.append({
            "id": res.get("id_entrada", ""),
            "partida": res.get("partida", "") or "GENERAL",
            "concepto": res.get("concepto_entrada", ""),
            "unidad": res.get("unidad_sugerida") or res.get("unidad_entrada", ""),
            "cantidad": float(res.get("cantidad") or 0),
            "estado": res.get("estado", "sin_match"),
            "clave": res.get("clave_sugerida", ""),
            "descripcion": (res.get("descripcion_sugerida")
                            or res.get("concepto_entrada", "")),
            "score": float(res.get("score") or 0),
            "candidatos": len(candidatos),
            "pu_sugerido": round(float(res.get("pu_sugerido") or 0), 4),
            "pu_manual": (round(float(res["pu_manual"]), 4)
                          if res.get("pu_manual") is not None else None),
            "pu_efectivo": pu,
            "importe": round(pu * float(res.get("cantidad") or 0), 2),
            "origen": res.get("metodo", ""),
            "aviso": res.get("aviso", "") or "",
        })
    df = pd.DataFrame(filas, index=tokens)
    return df


def tabla_presupuesto(resultados: list[dict], tokens: list[str],
                      proyecto: Optional[dict] = None,
                      apus: Optional[dict[str, dict]] = None,
                      usar_pu_oficial: bool = False
                      ) -> tuple[pd.DataFrame, dict]:
    """Vista previa calculada de la hoja Presupuesto + totales (B-28).

    Cada PU ya integra CD + Indirectos + Financiamiento + Utilidad; el
    Presupuesto suma importes y aplica IVA una sola vez:
        Subtotal (sin IVA) = Σ importes
        IVA                = Subtotal × iva
        Gran total         = Subtotal + IVA
    """
    proyecto = proyecto or {}
    apus = apus or {}
    medianas = _mediana_por_unidad(resultados, apus, tokens)
    filas = []
    for tok, res in zip(tokens, resultados):
        apu = apus.get(tok)
        revisar = es_outlier(res, apu, medianas)
        pu = pu_efectivo(res, apu, proyecto, usar_pu_oficial, revisar)
        cant = float(res.get("cantidad") or 0)
        filas.append({
            "Partida": res.get("partida", "") or "GENERAL",
            "Id": res.get("id_entrada", ""),
            "Clave": res.get("clave_sugerida", "") or "-",
            "Descripción": (res.get("descripcion_sugerida")
                            or res.get("concepto_entrada", "")),
            "Unidad": res.get("unidad_sugerida") or res.get("unidad_entrada", ""),
            "Cantidad": cant,
            "PU": pu,
            "Importe": round(cant * pu, 2),
            "Estado": res.get("estado", ""),
            "Revisar": "⚠" if revisar else "",
        })
    df = pd.DataFrame(filas)

    sin_iva = float(df["Importe"].sum()) if len(df) else 0.0
    iva = sin_iva * float(proyecto.get("iva", 0.16) or 0)
    totales = {
        "subtotal": sin_iva,
        "sin_iva": sin_iva,
        "iva": iva,
        "gran_total": sin_iva + iva,
        "outliers": int((df["Revisar"] == "⚠").sum()) if len(df) else 0,
        "sin_precio": int(((df["PU"] == 0) & (df["Importe"] == 0)).sum()) if len(df) else 0,
    }
    return df, totales


def tabla_desglose(apu: dict, proyecto: Optional[dict] = None) -> pd.DataFrame:
    """Desglose editable de un APU con importes calculados."""
    apu = dict(apu or {})
    proyecto = proyecto or {}
    apu["_ind_campo"] = float(proyecto.get("indirectos_campo", 0.14) or 0)
    apu["_ind_oficina"] = float(proyecto.get("indirectos_oficina", 0.05) or 0)
    apu["_financiamiento"] = float(proyecto.get("financiamiento", 0.0135) or 0)
    apu["_utilidad"] = float(proyecto.get("utilidad", 0.08) or 0)
    cd, ind, fin, util, pu, importes = _importes_apu(apu)
    filas = []
    for i, ins in enumerate(apu.get("insumos") or []):
        filas.append({
            "#": i,
            "Tipo": ins.get("tipo", ""),
            "Clave": ins.get("clave", ""),
            "Descripción": ins.get("descripcion", ""),
            "Unidad": ins.get("unidad", ""),
            "Cantidad": float(ins.get("cantidad", 0) or 0),
            "Costo unit.": (None if _es_linea_pct(ins)
                            else float(ins.get("costo", 0) or 0)),
            "Importe": round(importes[i] if i < len(importes) else 0, 2),
            "Origen": ins.get("origen_costo", ""),
        })
    return pd.DataFrame(filas)


# ---------------------------------------------------------------------------
# Vista previa: construir el libro en la sombra (sin exportarlo)
# ---------------------------------------------------------------------------

def construir_vista_previa(resultados: list[dict],
                           proyecto: dict,
                           ruta_plantilla: str | Path,
                           carpeta: str | Path,
                           apu_provider=None,
                           correcciones: Optional[dict] = None,
                           tokens: Optional[list[str]] = None,
                           usar_pu_oficial: bool = False,
                           empresa: Optional[str] = None,
                           extra_apu_overrides: Optional[dict] = None) -> Path:
    """Construye un .xlsx temporal idéntico al que se exportará.

    Se usa para que la app muestre las hojas reales del libro (Presupuesto,
    Insumos, Cuadrillas, Variables, Revision y APU_*) antes de descargarlo.
    """
    from src.constructor import construir_presupuesto

    tokens = tokens or tokens_resultados(resultados)
    overrides = {}
    for tok, lineas in (extra_apu_overrides or {}).items():
        overrides[tok] = {k: dict(v) for k, v in (lineas or {}).items()}
    for tok, lineas in overrides_apu(correcciones, resultados, tokens).items():
        destino = overrides.setdefault(tok, {})
        for k, v in (lineas or {}).items():
            destino[k] = {**(destino.get(k) or {}), **dict(v)}
    return construir_presupuesto(
        ruta_plantilla=str(ruta_plantilla),
        proyecto=proyecto,
        resultados_matcheo=resultados,
        carpeta_salida=str(carpeta),
        usar_timestamp=False,
        apu_provider=apu_provider,
        incluir_revision=True,
        validar=False,
        recalcular=False,
        usar_pu_oficial=usar_pu_oficial,
        apu_overrides=overrides,
        empresa=empresa,
    )


def leer_hojas(ruta: str | Path, max_filas: int = 600,
               max_cols: int = 20) -> dict[str, pd.DataFrame]:
    """Lee un .xlsx y devuelve {hoja: DataFrame} para mostrarlo en la app.

    Las fórmulas se muestran como texto (es la vista del libro, no un motor
    de cálculo). La app muestra los valores calculados en las pestañas
    Presupuesto y APU, que sí replican las fórmulas.
    """
    import openpyxl

    wb = openpyxl.load_workbook(str(ruta), data_only=False)
    hojas: dict[str, pd.DataFrame] = {}
    for ws in wb.worksheets:
        filas = []
        n_cols = min(ws.max_column or 1, max_cols)
        for row in ws.iter_rows(min_row=1,
                                max_row=min(ws.max_row or 1, max_filas),
                                max_col=n_cols, values_only=True):
            # Vista textual: evita mezclar tipos (número/fórmula/texto) en la
            # misma columna, que rompe la serialización Arrow de Streamlit.
            filas.append(["" if v is None else str(v) for v in row])
        while filas and all(str(v).strip() == "" for v in filas[-1]):
            filas.pop()
        if not filas:
            hojas[ws.title] = pd.DataFrame()
            continue
        etiquetas = [chr(ord("A") + i) if i < 26 else f"C{i + 1}"
                     for i in range(n_cols)]
        hojas[ws.title] = pd.DataFrame(filas, columns=etiquetas)
    wb.close()
    return hojas


# ---------------------------------------------------------------------------
# Resumen y firma de la sesión
# ---------------------------------------------------------------------------

def resumen_estados(resultados: list[dict]) -> dict:
    total = len(resultados)
    conteo = {e: 0 for e in ESTADOS}
    for res in resultados:
        e = str(res.get("estado") or "sin_match")
        conteo[e] = conteo.get(e, 0) + 1
    con_precio = sum(conteo.get(e, 0) for e in ESTADOS_CON_PRECIO)
    pendientes = sum(conteo.get(e, 0) for e in ESTADOS_PENDIENTES)
    return {
        "total": total,
        "por_estado": conteo,
        "con_precio": con_precio,
        "dudosos": conteo.get("dudoso", 0),
        "sin_match": conteo.get("sin_match", 0),
        "pendientes": pendientes,
        "resueltos": total - pendientes,
        "pct_con_precio": round(con_precio / total * 100, 1) if total else 0.0,
    }


def firma_sesion(resultados: list[dict], correcciones: Optional[dict],
                 proyecto: Optional[dict], usar_pu_oficial: bool,
                 empresa: Optional[str] = None) -> str:
    """Huella de lo que determina el libro: sirve para saber si la vista quedó
    desactualizada respecto a las correcciones."""
    payload = {
        "resultados": [
            {k: v for k, v in r.items() if k not in ("candidatos",)}
            for r in (resultados or [])
        ],
        "correcciones": correcciones or {},
        "proyecto": proyecto or {},
        "usar_pu_oficial": bool(usar_pu_oficial),
        "empresa": empresa or "",
    }
    blob = json.dumps(payload, sort_keys=True, default=str, ensure_ascii=False)
    return hashlib.sha1(blob.encode("utf-8")).hexdigest()
