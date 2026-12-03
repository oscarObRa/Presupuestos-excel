"""
retorno_costeo.py
=================
Exportador de **propuestas** para el repo de costeo (B-13/B-20).

Regla de oro: este módulo **nunca** escribe en `C:\\Pontem_dev\\costeo`. Solo
genera un JSON local (`datos_locales/propuestas/`) que costeo podrá importar
cuando exista el contrato v1.3 (R-6/R-7) y su importador. Mientras ese contrato
no exista, la acción de la app queda como **borrador local**, no como envío.

Formato del payload (borrador 0.1):

    {
      "meta": {formato, version, estado, contrato_destino, fecha, origen,
               proyecto, presupuesto},
      "conceptos": [
        {tipo: alta|actualizacion_precio|actualizacion_apu, clave, descripcion,
         unidad, pu_catalogo, pu_propuesto, id_entrada, desglose[]}
      ],
      "insumos": [
        {concepto_clave, clave, descripcion, unidad,
         costo_actual, costo_propuesto}
      ],
      "cuadrillas": [
        {concepto_clave, clave, descripcion, jornal_actual, jornal_propuesto}
      ],
      "hallazgos": [
        {tipo, id_entrada, clave, detalle}
      ]
    }
"""

import hashlib
import json
import re
from datetime import datetime
from pathlib import Path
from typing import Optional

from src.local_data import DIR_DATOS

FORMATO = "pontem-propuesta-costeo"
VERSION = "0.1-borrador"
CONTRATO_DESTINO = "v1.3 (pendiente R-6/R-7)"
DIR_PROPUESTAS = DIR_DATOS / "propuestas"


def _ahora() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _es_pct(insumo: dict) -> bool:
    return "%" in str(insumo.get("unidad", "")).upper()


def _num(valor, default: float = 0.0) -> float:
    try:
        return float(valor)
    except (TypeError, ValueError):
        return default


def _clave_de(corr: dict, res: dict) -> str:
    if "clave" in corr:
        return str(corr.get("clave") or "").strip()
    return str(res.get("clave_sugerida") or "").strip()


def _desglose(apu: dict, lineas: dict) -> list[dict]:
    """Desglose propuesto (base del APU + overrides de cantidad/costo)."""
    out = []
    lineas = lineas or {}
    for i, ins in enumerate(apu.get("insumos") or []):
        cambio = lineas.get(str(i)) or {}
        cant = _num(ins.get("cantidad"), 0.0)
        costo = _num(ins.get("costo"), 0.0)
        out.append({
            "clave": ins.get("clave", ""),
            "descripcion": ins.get("descripcion", ""),
            "unidad": ins.get("unidad", ""),
            "tipo": ins.get("tipo", ""),
            "cantidad_actual": round(cant, 6),
            "cantidad_propuesta": round(_num(cambio.get("cantidad"), cant), 6),
            "costo_actual": (None if _es_pct(ins) else round(costo, 6)),
            "costo_propuesto": (None if _es_pct(ins)
                                else round(_num(cambio.get("costo"), costo), 6)),
        })
    return out


def construir_propuesta(resultados: list[dict],
                        tokens: list[str],
                        correcciones: Optional[dict] = None,
                        apus: Optional[dict] = None,
                        proyecto: Optional[dict] = None,
                        origen: str = "workbench",
                        presupuesto: str = "") -> dict:
    """Arma el payload de propuesta a partir de la sesión del workbench."""
    correcciones = correcciones or {}
    apus = apus or {}
    proyecto = proyecto or {}

    conceptos: list[dict] = []
    insumos: list[dict] = []
    cuadrillas: list[dict] = []
    hallazgos: list[dict] = []

    vistos_conceptos: set = set()
    vistos_insumos: set = set()
    vistos_cuadrillas: set = set()
    vistos_hallazgos: set = set()

    for tok, res in zip(tokens, resultados):
        corr = dict(correcciones.get(tok) or {})
        apu = apus.get(tok) or {}
        clave = _clave_de(corr, res)
        desc = str(corr.get("descripcion")
                   or res.get("descripcion_sugerida")
                   or res.get("concepto_entrada") or "").strip()
        unidad = str(corr.get("unidad")
                     or res.get("unidad_sugerida")
                     or res.get("unidad_entrada") or "").strip()
        estado = str(corr.get("estado") or res.get("estado") or "")
        pu_manual = corr.get("pu_manual", res.get("pu_manual"))
        pu_catalogo = res.get("pu_sugerido")
        lineas = corr.get("lineas") or {}

        es_local = (clave.upper().startswith("LOCAL-")
                    or (estado == "manual" and not clave))
        tipo = None
        if es_local:
            tipo = "alta"
            clave = clave or "LOCAL-NUEVO"
        elif pu_manual is not None and abs(_num(pu_manual) - _num(pu_catalogo)) > 1e-6:
            tipo = "actualizacion_precio"
        elif lineas and clave:
            tipo = "actualizacion_apu"

        if tipo:
            clave_efectiva = clave or f"ENTRADA-{res.get('id_entrada', tok)}"
            marca = (tipo, clave_efectiva)
            if marca not in vistos_conceptos:
                vistos_conceptos.add(marca)
                conceptos.append({
                    "tipo": tipo,
                    "clave": clave_efectiva,
                    "descripcion": desc,
                    "unidad": unidad,
                    "id_entrada": res.get("id_entrada", ""),
                    "pu_catalogo": (None if pu_catalogo is None
                                    else round(_num(pu_catalogo), 4)),
                    "pu_propuesto": round(_num(pu_manual, _num(pu_catalogo)), 4),
                    "desglose": _desglose(apu, lineas),
                })

        # Insumos con costo corregido (materiales/equipo).
        for idx_str, cambio in lineas.items():
            try:
                idx = int(idx_str)
            except (TypeError, ValueError):
                continue
            insumos_apu = apu.get("insumos") or []
            if not (0 <= idx < len(insumos_apu)):
                continue
            ins = insumos_apu[idx]
            if _es_pct(ins) or "costo" not in cambio:
                continue
            clave_ins = str(ins.get("clave") or "").strip()
            if not clave_ins:
                continue
            marca = (clave, clave_ins)
            if marca in vistos_insumos:
                continue
            vistos_insumos.add(marca)
            registro = {
                "concepto_clave": clave or "",
                "clave": clave_ins,
                "descripcion": ins.get("descripcion", ""),
                "unidad": ins.get("unidad", ""),
                "costo_actual": round(_num(ins.get("costo")), 6),
                "costo_propuesto": round(_num(cambio.get("costo")), 6),
            }
            if str(ins.get("tipo", "")).lower() in ("mano_obra", "cuadrilla"):
                cuadrillas.append({
                    "concepto_clave": clave or "",
                    "clave": clave_ins,
                    "descripcion": ins.get("descripcion", ""),
                    "jornal_actual": registro["costo_actual"],
                    "jornal_propuesto": registro["costo_propuesto"],
                })
            else:
                insumos.append(registro)

        # Hallazgos (informativos, no cambian precios).
        aviso = str(res.get("aviso") or "").strip()
        if aviso:
            marca = ("aviso", tok, aviso)
            if marca not in vistos_hallazgos:
                vistos_hallazgos.add(marca)
                hallazgos.append({"tipo": "aviso", "id_entrada": res.get("id_entrada", ""),
                                  "clave": clave, "detalle": aviso})
        if estado == "sin_match" and not clave:
            marca = ("sin_coincidencia", tok)
            if marca not in vistos_hallazgos:
                vistos_hallazgos.add(marca)
                hallazgos.append({
                    "tipo": "sin_coincidencia",
                    "id_entrada": res.get("id_entrada", ""),
                    "clave": "",
                    "detalle": str(res.get("concepto_entrada") or ""),
                })

    payload = {
        "meta": {
            "formato": FORMATO,
            "version": VERSION,
            "estado": "borrador",
            "contrato_destino": CONTRATO_DESTINO,
            "fecha": _ahora(),
            "origen": origen,
            "proyecto": str(proyecto.get("nombre") or ""),
            "presupuesto": str(presupuesto or ""),
        },
        "conceptos": conceptos,
        "insumos": insumos,
        "cuadrillas": cuadrillas,
        "hallazgos": hallazgos,
    }
    return payload


def validar_propuesta(payload: dict) -> list[str]:
    """Valida el borrador antes de escribirlo. Devuelve lista de errores."""
    errores: list[str] = []
    if not isinstance(payload, dict):
        return ["El payload no es un objeto JSON."]
    meta = payload.get("meta") or {}
    for campo in ("formato", "version", "estado", "fecha", "origen"):
        if not meta.get(campo):
            errores.append(f"meta.{campo} es obligatorio.")
    for i, c in enumerate(payload.get("conceptos") or []):
        pref = f"conceptos[{i}]"
        if c.get("tipo") not in ("alta", "actualizacion_precio", "actualizacion_apu"):
            errores.append(f"{pref}.tipo inválido: {c.get('tipo')!r}.")
        if not str(c.get("clave") or "").strip():
            errores.append(f"{pref}.clave es obligatoria.")
        if not str(c.get("descripcion") or "").strip():
            errores.append(f"{pref}.descripcion es obligatoria.")
        if not str(c.get("unidad") or "").strip():
            errores.append(f"{pref}.unidad es obligatoria.")
        try:
            if float(c.get("pu_propuesto")) < 0:
                errores.append(f"{pref}.pu_propuesto no puede ser negativo.")
        except (TypeError, ValueError):
            errores.append(f"{pref}.pu_propuesto no es numérico.")
    for i, ins in enumerate(payload.get("insumos") or []):
        pref = f"insumos[{i}]"
        if not str(ins.get("clave") or "").strip():
            errores.append(f"{pref}.clave es obligatoria.")
        try:
            if float(ins.get("costo_propuesto")) < 0:
                errores.append(f"{pref}.costo_propuesto no puede ser negativo.")
        except (TypeError, ValueError):
            errores.append(f"{pref}.costo_propuesto no es numérico.")
    for i, c in enumerate(payload.get("cuadrillas") or []):
        pref = f"cuadrillas[{i}]"
        if not str(c.get("clave") or "").strip():
            errores.append(f"{pref}.clave es obligatoria.")
        try:
            if float(c.get("jornal_propuesto")) < 0:
                errores.append(f"{pref}.jornal_propuesto no puede ser negativo.")
        except (TypeError, ValueError):
            errores.append(f"{pref}.jornal_propuesto no es numérico.")
    return errores


def _huella(payload: dict) -> str:
    """Hash estable: ignora meta.fecha para que el mismo borrador sea idempotente."""
    copia = json.loads(json.dumps(payload, default=str, ensure_ascii=False))
    meta = copia.get("meta")
    if isinstance(meta, dict):
        meta.pop("fecha", None)
    blob = json.dumps(copia, sort_keys=True, ensure_ascii=False, default=str)
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()[:12]


def exportar_propuesta(payload: dict, carpeta=None, ruta_destino=None) -> Path:
    """Valida y escribe el borrador local. Devuelve la ruta del JSON.

    - `carpeta`: carpeta donde se deja `propuesta_<huella>.json` (idempotente).
    - `ruta_destino`: ruta exacta del JSON (la CLI la usa).
    """
    errores = validar_propuesta(payload)
    if errores:
        raise ValueError("Propuesta inválida: " + " | ".join(errores))

    texto = json.dumps(payload, ensure_ascii=False, indent=2,
                       sort_keys=True, default=str)

    if ruta_destino:
        destino = Path(ruta_destino)
        if destino.suffix.lower() != ".json":
            destino = destino.with_suffix(".json")
        destino.parent.mkdir(parents=True, exist_ok=True)
        tmp = destino.with_suffix(destino.suffix + ".tmp")
        tmp.write_text(texto, encoding="utf-8")
        tmp.replace(destino)
        return destino

    destino_dir = Path(carpeta) if carpeta else DIR_PROPUESTAS
    destino_dir.mkdir(parents=True, exist_ok=True)
    ruta = destino_dir / f"propuesta_{_huella(payload)}.json"
    if not ruta.exists():
        tmp = ruta.with_suffix(".tmp")
        tmp.write_text(texto, encoding="utf-8")
        tmp.replace(ruta)
    return ruta


def resumen_propuesta(payload: dict) -> dict:
    """Conteos para mostrar en la app."""
    meta = payload.get("meta") or {}
    return {
        "formato": meta.get("formato", ""),
        "version": meta.get("version", ""),
        "estado": meta.get("estado", ""),
        "contrato_destino": meta.get("contrato_destino", ""),
        "conceptos": len(payload.get("conceptos") or []),
        "insumos": len(payload.get("insumos") or []),
        "cuadrillas": len(payload.get("cuadrillas") or []),
        "hallazgos": len(payload.get("hallazgos") or []),
    }


# ---------------------------------------------------------------------------
# Lector: propuesta a partir de un .xlsx YA EDITADO (B-13)
# ---------------------------------------------------------------------------
# El libro es la fuente de verdad de la revisión: las hojas Insumos,
# Cuadrillas y APU_* traen los valores que el usuario dejó. Lo que se propone
# es ese contenido; el valor "anterior" del catálogo se deja como None cuando
# el libro no lo guarda (el catálogo canónico no se toca ni se copia).
#
# Limitación conocida: los importes y PU que en el libro son fórmulas solo
# tienen valor si Excel/LibreOffice recalculó y guardó el archivo. Si no se
# recalculó, se usan los valores literales disponibles (Insumos, Cuadrillas y
# la trazabilidad de precio de la hoja Revision).

_HDR = 4  # fila de encabezados (Revision, Insumos, APU_*)


def _num_opt(valor, default=None):
    """Número o `default` (no lanza)."""
    if valor is None or isinstance(valor, bool):
        return default
    if isinstance(valor, (int, float)):
        return float(valor)
    txt = str(valor).strip().replace(",", "").replace("$", "")
    if not txt:
        return default
    try:
        return float(txt)
    except ValueError:
        return default


def _txt(valor) -> str:
    return "" if valor is None else str(valor).strip()


def _cel(ws, fila: int, col):
    if not col:
        return None
    return ws.cell(row=fila, column=col).value


def _encabezados(ws, fila: int = _HDR) -> dict:
    """{encabezado en minúsculas: columna} de la fila de encabezados."""
    mapa = {}
    for c in range(1, (ws.max_column or 0) + 1):
        val = ws.cell(row=fila, column=c).value
        if val is None:
            continue
        mapa[str(val).strip().lower()] = c
    return mapa


def _leer_revision(wb_f, wb_v) -> dict:
    """Datos de la hoja Revision (editable por el usuario)."""
    revision: dict = {}
    if "Revision" not in wb_f.sheetnames:
        return revision
    wsf = wb_f["Revision"]
    wsv = wb_v["Revision"] if "Revision" in wb_v.sheetnames else wsf
    cols = _encabezados(wsf)
    for r in range(_HDR + 1, (wsf.max_row or 0) + 1):
        id_ = _txt(_cel(wsf, r, cols.get("id entrada")))
        if not id_:
            continue
        revision[id_] = {
            "id": id_,
            "concepto": _txt(_cel(wsf, r, cols.get("concepto entrada"))),
            "unidad": _txt(_cel(wsf, r, cols.get("unidad"))),
            "cantidad": _num_opt(_cel(wsf, r, cols.get("cantidad")), 0.0),
            "clave": _txt(_cel(wsf, r, cols.get("clave sugerida"))),
            "descripcion": _txt(_cel(wsf, r, cols.get("descripción sugerida"))),
            "score": _num_opt(_cel(wsf, r, cols.get("score")), 0.0),
            "metodo": _txt(_cel(wsf, r, cols.get("método"))),
            "estado": _txt(_cel(wsf, r, cols.get("estado"))),
            "desglosar": _txt(_cel(wsf, r, cols.get("desglosar apu"))).upper(),
            "pu_oficial": _num_opt(_cel(wsf, r, cols.get("pu oficial"))),
            "pu_apu": _num_opt(_cel(wsf, r, cols.get("pu apu"))),
            "clave_ia": _txt(_cel(wsf, r, cols.get("clave ia"))),
            "confianza_ia": _num_opt(_cel(wsf, r, cols.get("confianza ia"))),
        }
    return revision


def _leer_insumos(wb_f, wb_v):
    """{(id local): datos} y las propuestas de insumos con costo editable."""
    por_id: dict = {}
    propuestas: list[dict] = []
    if "Insumos" not in wb_f.sheetnames:
        return por_id, propuestas
    wsf = wb_f["Insumos"]
    wsv = wb_v["Insumos"] if "Insumos" in wb_v.sheetnames else wsf
    cols = _encabezados(wsf)
    c_tipo = cols.get("tipo", 2)
    c_desc = cols.get("descripcion", 3)
    c_uni = cols.get("unidad", 4)
    c_costo = cols.get("costo unitario", 5)
    c_clave = cols.get("clave origen", 9)
    for r in range(_HDR + 1, (wsf.max_row or 0) + 1):
        id_local = _txt(_cel(wsf, r, 1))
        if not id_local:
            continue
        tipo = _txt(_cel(wsf, r, c_tipo))
        desc = _txt(_cel(wsf, r, c_desc))
        unidad = _txt(_cel(wsf, r, c_uni))
        costo = _num_opt(_cel(wsf, r, c_costo))
        if costo is None:
            costo = _num_opt(_cel(wsv, r, c_costo))
        clave = _txt(_cel(wsf, r, c_clave))
        por_id[id_local] = {"clave": clave, "descripcion": desc, "unidad": unidad,
                            "tipo": tipo, "costo": costo, "fila": r}
        if tipo.lower() == "cuadrilla" or not clave or costo is None:
            continue
        propuestas.append({
            "concepto_clave": "",
            "clave": clave,
            "descripcion": desc,
            "unidad": unidad,
            "costo_actual": None,
            "costo_propuesto": round(costo, 6),
            "id_insumo": id_local,
        })
    return por_id, propuestas


def _leer_cuadrillas(wb_f, wb_v):
    """{(id local): datos} y las propuestas de cuadrillas ($/Jornal editable)."""
    por_id: dict = {}
    propuestas: list[dict] = []
    if "Cuadrillas" not in wb_f.sheetnames:
        return por_id, propuestas
    wsf = wb_f["Cuadrillas"]
    wsv = wb_v["Cuadrillas"] if "Cuadrillas" in wb_v.sheetnames else wsf
    for r in range(_HDR + 1, (wsf.max_row or 0) + 1):
        id_local = _txt(_cel(wsf, r, 1))
        if not id_local:
            continue
        jornal = _num_opt(_cel(wsf, r, 9))
        if jornal is None:
            jornal = _num_opt(_cel(wsv, r, 9))
        if jornal is None:
            continue
        desc = _txt(_cel(wsf, r, 2))
        origen_txt = _txt(_cel(wsf, r, 10))
        m = re.search(r"origen:\s*([^\s\)]+)", origen_txt, re.IGNORECASE)
        clave = m.group(1) if m else ""
        por_id[id_local] = {"clave": clave, "descripcion": desc, "jornal": jornal}
        if not clave:
            continue
        propuestas.append({
            "concepto_clave": "",
            "clave": clave,
            "descripcion": desc,
            "unidad": "JOR",
            "jornal_actual": None,
            "jornal_propuesto": round(jornal, 6),
            "id_insumo": id_local,
        })
    return por_id, propuestas


def _es_hoja_apu(ws) -> bool:
    """True si la hoja tiene la tabla de insumos de un APU (fila 4)."""
    a4 = _txt(ws.cell(row=_HDR, column=1).value).lower()
    b4 = _txt(ws.cell(row=_HDR, column=2).value).lower()
    d4 = _txt(ws.cell(row=_HDR, column=4).value).lower()
    return a4 == "id local" and b4 == "insumo" and d4 == "cantidad"


def _leer_apus(wb_f, wb_v) -> dict:
    """Hojas APU_*: desglose y PU de venta por concepto (id entrada).

    El nombre de la hoja es el id de entrada (p.ej. "CIM-02"), no "APU_*":
    se detectan por contenido (encabezados de la tabla de insumos).
    """
    apus: dict = {}
    for nombre in wb_f.sheetnames:
        wsf = wb_f[nombre]
        if not _es_hoja_apu(wsf):
            continue
        wsv = wb_v[nombre] if nombre in wb_v.sheetnames else wsf
        id_entrada = _txt(_cel(wsf, 1, 3)) or nombre
        filas: list[dict] = []
        pu_venta = None
        pu_oficial = None
        for r in range(_HDR + 1, (wsf.max_row or 0) + 1):
            etiqueta = " ".join(_txt(_cel(wsf, r, c)) for c in (3, 4, 5)).upper()
            if "PU DE VENTA" in etiqueta:
                pu_venta = _num_opt(_cel(wsv, r, 6))
                if pu_venta is None:
                    pu_venta = _num_opt(_cel(wsf, r, 6))
                continue
            if "PU OFICIAL" in etiqueta:
                pu_oficial = _num_opt(_cel(wsf, r, 6))
                continue
            id_local = _txt(_cel(wsf, r, 1))
            clave = _txt(_cel(wsf, r, 7))
            if not id_local and not clave:
                continue
            cantidad = _num_opt(_cel(wsf, r, 4))
            if cantidad is None and not clave:
                continue
            filas.append({
                "id_insumo": id_local,
                "clave": clave or id_local,
                "descripcion": _txt(_cel(wsf, r, 2)),
                "unidad": _txt(_cel(wsf, r, 3)),
                "tipo": "",
                "cantidad_actual": None,
                "cantidad_propuesta": cantidad,
                "costo_actual": None,
                "costo_propuesto": None,
            })
        apus[id_entrada or nombre] = {"hoja": nombre, "filas": filas,
                                      "pu_venta": pu_venta, "pu_oficial": pu_oficial}
    return apus


def leer_propuesta_desde_xlsx(ruta_xlsx, proyecto=None, origen: str = "xlsx",
                              presupuesto: str = "") -> dict:
    """Lee un presupuesto `.xlsx` (ya editado) y arma el payload de propuesta.

    El libro es la fuente de verdad de la revisión. Se leen las hojas
    `Revision`, `Insumos`, `Cuadrillas` y `APU_*`. **Nunca** se escribe en el
    catálogo canónico: esto solo arma el JSON local de propuesta.
    """
    from openpyxl import load_workbook

    ruta = Path(ruta_xlsx)
    wb_f = load_workbook(ruta, data_only=False)
    wb_v = load_workbook(ruta, data_only=True)

    revision = _leer_revision(wb_f, wb_v)
    insumos_por_id, propuestas_insumos = _leer_insumos(wb_f, wb_v)
    cuadrillas_por_id, propuestas_cuadrillas = _leer_cuadrillas(wb_f, wb_v)
    apus = _leer_apus(wb_f, wb_v)

    # Insumo/cuadrilla -> concepto (gracias a las hojas APU).
    concepto_de_insumo: dict = {}
    for id_entrada, apu in apus.items():
        rev = revision.get(id_entrada) or {}
        clave_conc = rev.get("clave") or f"ENTRADA-{id_entrada}"
        for f in apu["filas"]:
            iid = f.get("id_insumo")
            if iid:
                concepto_de_insumo.setdefault(iid, set()).add(clave_conc)
    for p in propuestas_insumos + propuestas_cuadrillas:
        claves = sorted(concepto_de_insumo.get(p["id_insumo"]) or [])
        p["concepto_clave"] = claves[0] if claves else ""

    conceptos: list[dict] = []
    hallazgos: list[dict] = []
    for id_, rev in revision.items():
        apu = apus.get(id_)
        clave = rev.get("clave") or ""
        estado = rev.get("estado") or ""
        if apu:
            desglose = []
            for f in apu["filas"]:
                iid = f.get("id_insumo")
                costo = (insumos_por_id.get(iid) or {}).get("costo")
                if costo is None:
                    costo = (cuadrillas_por_id.get(iid) or {}).get("jornal")
                desglose.append({
                    "clave": f["clave"],
                    "descripcion": f["descripcion"],
                    "unidad": f["unidad"],
                    "tipo": f["tipo"],
                    "cantidad_actual": None,
                    "cantidad_propuesta": f["cantidad_propuesta"],
                    "costo_actual": None,
                    "costo_propuesto": (None if costo is None else round(costo, 6)),
                })
            pu_prop = apu.get("pu_venta")
            if pu_prop is None:
                pu_prop = rev.get("pu_apu")
            if pu_prop is None:
                pu_prop = rev.get("pu_oficial")
            conceptos.append({
                "tipo": "actualizacion_apu",
                "clave": clave or f"ENTRADA-{id_}",
                "descripcion": (rev.get("descripcion") or rev.get("concepto")
                                or id_),
                "unidad": rev.get("unidad") or "(sin unidad)",
                "id_entrada": id_,
                "pu_catalogo": rev.get("pu_oficial"),
                "pu_propuesto": round(float(pu_prop or 0), 4),
                "desglose": desglose,
            })
        if estado == "sin_match" and not clave:
            hallazgos.append({"tipo": "sin_coincidencia", "id_entrada": id_,
                              "clave": "", "detalle": rev.get("concepto") or ""})
        if rev.get("desglosar") == "S":
            hallazgos.append({"tipo": "desglosar_apu", "id_entrada": id_,
                              "clave": clave,
                              "detalle": "Marcado para desglosar APU"})
        if rev.get("clave_ia"):
            hallazgos.append({
                "tipo": "ia_sugerida", "id_entrada": id_, "clave": rev["clave_ia"],
                "detalle": (f"IA propuso {rev['clave_ia']} "
                            f"(confianza {rev.get('confianza_ia')})")})

    return {
        "meta": {
            "formato": FORMATO,
            "version": VERSION,
            "estado": "borrador",
            "contrato_destino": CONTRATO_DESTINO,
            "fecha": _ahora(),
            "origen": origen,
            "proyecto": str((proyecto or {}).get("nombre") or ""),
            "presupuesto": str(presupuesto or Path(ruta).name),
            "origen_archivo": str(ruta),
        },
        "conceptos": conceptos,
        "insumos": propuestas_insumos,
        "cuadrillas": propuestas_cuadrillas,
        "hallazgos": hallazgos,
    }
