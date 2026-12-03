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


def exportar_propuesta(payload: dict, carpeta=None) -> Path:
    """Valida y escribe el borrador local. Devuelve la ruta del JSON."""
    errores = validar_propuesta(payload)
    if errores:
        raise ValueError("Propuesta inválida: " + " | ".join(errores))
    destino = Path(carpeta) if carpeta else DIR_PROPUESTAS
    destino.mkdir(parents=True, exist_ok=True)
    ruta = destino / f"propuesta_{_huella(payload)}.json"
    if not ruta.exists():
        tmp = ruta.with_suffix(".tmp")
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2,
                                  sort_keys=True, default=str), encoding="utf-8")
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
