"""
sesion_service.py
=================
Capa de servicios UI-agnóstica para el workbench de presupuestación (B-40).

Desacopla la lógica de negocio (análisis, re-comparación, correcciones,
edición de APU, propuestas locales, exportación Excel+PDF y conversión de
componentes de `PU_LAB`) de Streamlit (`app.py`), preparando la futura
migración a PySide6 (Fase 4) o FastAPI sin duplicar reglas de negocio.

Regla: este módulo NO importa `streamlit` ni `PySide6`.
"""

from __future__ import annotations

from datetime import datetime
import json
import os
import tempfile
from pathlib import Path
from typing import Any, Callable, Optional

import pandas as pd

from src.apu_db import ProveedorAPU
from src.constructor import construir_presupuesto
from src.costeo_client import ClienteCosteo
from src.lector_entrada import leer_entrada
from src.local_data import (
    cargar_aliases,
    cargar_conceptos,
    cargar_precios,
    indice_aliases,
    indice_conceptos,
    precios_vigentes,
)
from src.matcher import Matcher
from src.proyectos_precios import (
    aplicar_precios_base_a_apu,
    aplicar_precios_base_a_resultados,
    overrides_desde_apus_proyecto_base,
    registrar_proyecto_precios,
)
from src.retorno_costeo import (
    construir_propuesta,
    exportar_propuesta,
    resumen_propuesta,
    validar_propuesta,
)
from src.workbench import (
    aplicar_correcciones,
    aplicar_lineas_apu,
    cargar_apus,
    firma_sesion,
    overrides_apu,
    resumen_estados,
    tabla_presupuesto,
    tokens_resultados,
)

CAMPOS_COMP_APU = [
    "tipo", "clave", "id_temporal", "descripcion", "unidad", "modo_cantidad",
    "cantidad", "rendimiento", "factor_desperdicio", "es_porcentual",
    "es_estimado", "requiere_revision", "confianza", "nota",
]
TIPOS_COMP_APU = ["material", "mano_obra", "equipo", "herramienta", "auxiliar"]
ALCANCES_APU = {
    "ambiguo": "Ambiguo (asumir suministro + colocación)",
    "suministro": "Solo suministro",
    "suministro_colocacion": "Suministro + colocación",
}


# ---------------------------------------------------------------------------
# Matcher + aprendizaje local
# ---------------------------------------------------------------------------

def crear_matcher_con_locales(cliente) -> Matcher:
    """Matcher con aliases y conceptos locales vigentes (regla fija B-23)."""
    return Matcher(
        cliente=cliente,
        aliases=indice_aliases(cargar_aliases()),
        locales=indice_conceptos(cargar_conceptos()),
    )


def correcciones_precios_locales(resultados: list[dict]) -> dict[str, dict]:
    """Correcciones `pu_manual` para los precios locales vigentes (B-18)."""
    vigentes = precios_vigentes(cargar_precios())
    if not vigentes:
        return {}
    out: dict[str, dict] = {}
    for tok, res in zip(tokens_resultados(resultados), resultados):
        clave = str(res.get("clave_sugerida") or "")
        if clave in vigentes:
            out[tok] = {"pu_manual": round(float(vigentes[clave]), 4)}
    return out


# ---------------------------------------------------------------------------
# Análisis inicial y re-comparación
# ---------------------------------------------------------------------------

def analizar_entrada(
    ruta_entrada: str | Path,
    *,
    repo_path: Optional[str | Path] = None,
    cost_client=None,
    apu_provider=None,
    usar_ia: bool = False,
    llm_cliente=None,
    llm_cfg: Optional[dict] = None,
    on_paso: Optional[Callable[[str], None]] = None,
    on_progreso_ia: Optional[Callable[[str, int, int], None]] = None,
) -> dict[str, Any]:
    """Ejecuta el flujo completo de análisis sobre un `.xlsx` de entrada.

    No depende de ningún framework de UI; reporta avance opcionalmente vía
    `on_paso(mensaje)` y `on_progreso_ia(etapa, actual, total)`.
    """
    def _paso(msg: str):
        if on_paso is not None:
            try:
                on_paso(msg)
            except Exception:
                pass

    _paso("Leyendo archivo de entrada...")
    conceptos = leer_entrada(str(ruta_entrada))
    _paso(f"✓ {len(conceptos)} conceptos leídos")

    if cost_client is None:
        _paso("Ubicando repo de costos PONTEM...")
        cost_client = ClienteCosteo(repo_path) if repo_path else ClienteCosteo()
    if not getattr(cost_client, "disponible", True):
        raise FileNotFoundError(
            f"No se encontró la fuente de costos (BD canónica costos_canonico.db "
            f"o catálogo) en `{repo_path}`"
        )
    if hasattr(cost_client, "descripcion_contrato"):
        _paso(f"✓ {cost_client.descripcion_contrato()}")

    if apu_provider is None:
        _paso("Cargando APUs (BD canónica)...")
        apu_provider = ProveedorAPU(
            repo=str(cost_client.repo) if getattr(cost_client, "repo", None) else None
        )
        if apu_provider.disponible:
            n_apus = apu_provider.cargar_indice()
            stats_prov = apu_provider.stats().get("canonica", {})
            _paso(
                f"✓ BD canónica: {n_apus:,} APUs "
                f"({stats_prov.get('conceptos', 0):,} conceptos)"
            )

    _paso("Comparando conceptos...")
    matcher = crear_matcher_con_locales(cost_client)
    resultados = matcher.emparejar(conceptos)
    corr_locales = correcciones_precios_locales(resultados)

    ia_stats = None
    ia_error = None
    if usar_ia and llm_cliente is not None:
        pend = sum(1 for r in resultados if r["estado"] in ("dudoso", "sin_match"))
        if pend:
            _paso(f"Consultando IA ({pend} pendientes)...")
            try:
                from src.llm import CONFIANZA_MIN_IA, aplicar_sugerencias

                ia_stats = {}
                sugerencias = llm_cliente.resolver(
                    resultados,
                    buscar=matcher.candidatos_para_ia,
                    stats=ia_stats,
                    on_progreso=on_progreso_ia,
                )
                aplicadas = aplicar_sugerencias(
                    resultados,
                    cost_client,
                    sugerencias,
                    auto_aplicar=(llm_cfg or {}).get("auto_aplicar", True),
                    confianza_minima=CONFIANZA_MIN_IA,
                )
                quedan = sum(1 for r in resultados if r["estado"] in ("dudoso", "sin_match"))
                ia_stats.update(
                    sugerencias=len(sugerencias),
                    aplicadas=int(aplicadas),
                    no_aplicadas=max(0, len(sugerencias) - int(aplicadas)),
                    quedan=quedan,
                )
                _paso(
                    f"✓ IA: {ia_stats['pendientes']} pendientes → "
                    f"{ia_stats['enviados']} enviados → "
                    f"{len(sugerencias)} sugerencias → "
                    f"{aplicadas} aplicadas → quedan {quedan}"
                )
            except Exception as exc:
                ia_error = str(exc)

    stats = matcher.stats_matcheo(resultados)
    return {
        "conceptos": conceptos,
        "resultados": resultados,
        "tokens": tokens_resultados(resultados),
        "correcciones": corr_locales,
        "stats": stats,
        "ia_stats": ia_stats,
        "ia_error": ia_error,
        "cost_client": cost_client,
        "apu_provider": apu_provider,
        "matcher": matcher,
    }


def analizar_bytes_entrada(
    contenido_xlsx: bytes,
    **kwargs,
) -> dict[str, Any]:
    """Analiza un `.xlsx` recibido en memoria asegurando limpieza del temporal."""
    ruta_tmp = None
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
            tmp.write(contenido_xlsx)
            ruta_tmp = tmp.name
        return analizar_entrada(ruta_tmp, **kwargs)
    finally:
        if ruta_tmp and os.path.exists(ruta_tmp):
            try:
                os.unlink(ruta_tmp)
            except OSError:
                pass


def recomparar_sesion(
    conceptos: list[dict],
    cliente,
    correcciones_actuales: Optional[dict] = None,
) -> dict[str, Any]:
    """Re-ejecuta el matcher con la regla fija conservando correcciones vigentes."""
    matcher = crear_matcher_con_locales(cliente)
    nuevos = matcher.emparejar(conceptos)
    tokens = tokens_resultados(nuevos)
    corr_locales = correcciones_precios_locales(nuevos)
    corr_actual = dict(correcciones_actuales or {})
    for tok, corr in corr_locales.items():
        corr_actual.setdefault(tok, corr)
    return {
        "matcher": matcher,
        "resultados": nuevos,
        "tokens": tokens,
        "correcciones": corr_actual,
        "stats": matcher.stats_matcheo(nuevos),
    }


# ---------------------------------------------------------------------------
# Estado derivado y edición de correcciones / APU
# ---------------------------------------------------------------------------

def calcular_estado_sesion(
    resultados_base: list[dict],
    correcciones: Optional[dict],
    tokens: list[str],
    *,
    cost_client=None,
    apu_provider=None,
    proyecto: Optional[dict] = None,
    usar_pu_oficial: bool = False,
    precios_proyecto: Optional[dict] = None,
) -> dict[str, Any]:
    """Calcula en una pasada todos los derivados que consumen las vistas.

    Si se recibe `precios_proyecto` (Orden de Cambio, B-46), los precios
    pactados de ese proyecto tienen prioridad sobre `costos_canonico.db`,
    mientras las ediciones manuales de la sesión actual mantienen máxima
    prioridad.
    """
    corr = correcciones or {}
    resultados = aplicar_correcciones(
        resultados_base, corr, tokens,
        cliente=cost_client, apu_provider=apu_provider,
    )
    apus_originales = cargar_apus(resultados, tokens, apu_provider)
    apus_con_base = (
        {tok: aplicar_precios_base_a_apu(apu, precios_proyecto) for tok, apu in apus_originales.items()}
        if precios_proyecto
        else apus_originales
    )
    apus = {
        tok: aplicar_lineas_apu(apu, (corr.get(tok) or {}).get("lineas"))
        for tok, apu in apus_con_base.items()
    }
    n_ins_base = sum(int((a or {}).get("insumos_desde_proyecto_base") or 0) for a in apus_con_base.values())
    n_con_base = 0
    if precios_proyecto:
        resultados, n_con_base = aplicar_precios_base_a_resultados(
            resultados, tokens, precios_proyecto, apus=apus, usar_pu_oficial=usar_pu_oficial
        )
    overrides_proyecto_base = (
        overrides_desde_apus_proyecto_base(apus_con_base, resultados, tokens)
        if precios_proyecto
        else {}
    )
    resumen = resumen_estados(resultados)
    df_pres, totales = tabla_presupuesto(
        resultados, tokens, proyecto=proyecto, apus=apus,
        usar_pu_oficial=usar_pu_oficial,
    )
    base_tag = str(((precios_proyecto or {}).get("proyecto") or {}).get("id") or "")
    firma = firma_sesion(resultados_base, corr, proyecto, usar_pu_oficial, empresa=base_tag)
    return {
        "resultados": resultados,
        "apus_originales": apus_con_base,
        "apus": apus,
        "resumen": resumen,
        "df_pres": df_pres,
        "totales": totales,
        "firma": firma,
        "overrides_proyecto_base": overrides_proyecto_base,
        "proyecto_base_stats": {
            "insumos_aplicados": n_ins_base,
            "conceptos_aplicados": n_con_base,
        },
    }


def actualizar_correccion(
    correcciones: Optional[dict], tok: str, **cambios
) -> dict:
    """Devuelve una copia de `correcciones` con los cambios aplicados al token."""
    corr = dict(correcciones or {})
    actual = dict(corr.get(tok) or {})
    for k, v in cambios.items():
        if v is None:
            actual.pop(k, None)
        else:
            actual[k] = v
    if actual:
        corr[tok] = actual
    else:
        corr.pop(tok, None)
    return corr


def guardar_apu_en_correcciones(
    correcciones: Optional[dict],
    tok: str,
    lineas: dict,
    usar_pu: bool,
    pu: float,
) -> dict:
    """Actualiza overrides de líneas y PU local de un concepto (inmutable)."""
    corr = dict(correcciones or {})
    actual = dict(corr.get(tok) or {})
    if lineas:
        actual["lineas"] = lineas
    else:
        actual.pop("lineas", None)
    if usar_pu:
        actual["pu_manual"] = round(float(pu), 4)
    else:
        actual.pop("pu_manual", None)
    actual = {k: v for k, v in actual.items() if v is not None}
    if actual:
        corr[tok] = actual
    else:
        corr.pop(tok, None)
    return corr


def lineas_desde_tabla_apu(
    df_edit: pd.DataFrame, apu_original: Optional[dict]
) -> dict[str, dict]:
    """Traduce una tabla editada de desglose a `{idx: {cantidad, costo}}`.

    Compara contra el APU original (sin overrides) para que revertir al valor
    base limpie el override automáticamente.
    """
    lineas_nuevas: dict[str, dict] = {}
    insumos = (apu_original or {}).get("insumos") or []
    for _, fila in df_edit.iterrows():
        try:
            i = int(fila["#"])
        except (TypeError, ValueError):
            continue
        base = insumos[i] if 0 <= i < len(insumos) else {}
        clave_linea = str(i)
        actual_linea: dict[str, float] = {}
        cant = fila.get("Cantidad")
        if cant is not None and not pd.isna(cant):
            if abs(float(cant) - float(base.get("cantidad", 0) or 0)) > 1e-9:
                actual_linea["cantidad"] = float(cant)
        costo = fila.get("Costo unit.")
        if costo is not None and not pd.isna(costo):
            if abs(float(costo) - float(base.get("costo", 0) or 0)) > 1e-9:
                actual_linea["costo"] = float(costo)
        if actual_linea:
            lineas_nuevas[clave_linea] = actual_linea
    return lineas_nuevas


# ---------------------------------------------------------------------------
# Exportación final y propuestas locales
# ---------------------------------------------------------------------------

def exportar_entregables(
    *,
    ruta_plantilla: str | Path,
    proyecto: dict,
    resultados: list[dict],
    correcciones: Optional[dict],
    tokens: list[str],
    carpeta_salida: str | Path,
    apu_provider=None,
    usar_pu_oficial: bool = False,
    generar_pdf: bool = True,
    overrides_proyecto_base: Optional[dict] = None,
    apus_efectivos: Optional[dict[str, dict]] = None,
    registrar_proyecto: bool = False,
    ruta_proyectos_db: Optional[str | Path] = None,
) -> dict[str, Any]:
    """Genera el Excel vivo, opcionalmente el PDF cliente y opcionalmente
    congela los precios pactados del proyecto en `proyectos_precios.db` (B-46)."""
    carpeta = Path(carpeta_salida)
    carpeta.mkdir(parents=True, exist_ok=True)
    overrides: dict[str, dict] = {}
    for tok, lineas in (overrides_proyecto_base or {}).items():
        overrides[tok] = {k: dict(v) for k, v in (lineas or {}).items()}
    for tok, lineas in overrides_apu(correcciones, resultados, tokens).items():
        destino = overrides.setdefault(tok, {})
        for k, v in (lineas or {}).items():
            destino[k] = {**(destino.get(k) or {}), **dict(v)}
    ruta_xlsx = construir_presupuesto(
        ruta_plantilla=str(ruta_plantilla),
        proyecto=proyecto,
        resultados_matcheo=resultados,
        carpeta_salida=str(carpeta),
        usar_timestamp=True,
        apu_provider=apu_provider,
        incluir_revision=True,
        validar=True,
        recalcular=False,
        usar_pu_oficial=usar_pu_oficial,
        apu_overrides=overrides,
    )
    ruta_pdf = None
    pdf_error = None
    if generar_pdf:
        try:
            from src.pdf_export import exportar_pdf
            ruta_pdf = exportar_pdf(str(ruta_xlsx))
        except Exception as exc:
            pdf_error = str(exc)

    proyecto_registrado = None
    if registrar_proyecto:
        apus_reg = apus_efectivos if apus_efectivos is not None else cargar_apus(
            resultados, tokens, apu_provider, correcciones=correcciones
        )
        proyecto_registrado = registrar_proyecto_precios(
            proyecto=proyecto,
            resultados=resultados,
            apus=apus_reg,
            tokens=tokens,
            usar_pu_oficial=usar_pu_oficial,
            presupuesto_archivo=Path(ruta_xlsx).name,
            ruta=ruta_proyectos_db,
        )
    return {
        "xlsx": str(ruta_xlsx),
        "pdf": str(ruta_pdf) if ruta_pdf else None,
        "pdf_error": pdf_error,
        "proyecto_registrado": proyecto_registrado,
    }


def generar_borrador_propuesta(
    *,
    resultados: list[dict],
    resultados_base: list[dict],
    tokens: list[str],
    correcciones: Optional[dict],
    apu_provider,
    proyecto: dict,
    presupuesto: str = "",
    origen: str = "workbench",
    carpeta: Optional[str | Path] = None,
) -> dict[str, Any]:
    """Construye, valida y guarda el JSON de propuesta local (nunca escribe BD)."""
    apus_base = cargar_apus(resultados_base, tokens, apu_provider)
    payload = construir_propuesta(
        resultados,
        tokens,
        correcciones=correcciones,
        apus=apus_base,
        proyecto=proyecto,
        origen=origen,
        presupuesto=presupuesto,
    )
    errores = validar_propuesta(payload)
    if errores:
        return {"ok": False, "errores": errores, "ruta": None, "resumen": None}
    ruta = exportar_propuesta(payload, carpeta=carpeta)
    return {
        "ok": True,
        "errores": [],
        "ruta": str(ruta),
        "resumen": resumen_propuesta(payload),
    }


def promover_borrador_a_staging(
    datos_borrador: dict[str, Any],
    *,
    aprobado_por: str = "USUARIO",
    notas: str = "",
    staging_db: Optional[str | Path] = None,
    usar_cli_apu: bool = True,
) -> dict[str, Any]:
    """Promueve un borrador `aprobado` a `costos_staging.db` (Fase 2).

    Nunca invoca `promover --confirmar` contra la BD canónica. Si `PU_LAB` ya
    expone `promover-staging` lo delega ahí; de lo contrario registra la
    propuesta en `costos_staging.db` vía `src/staging_client.py`.
    """
    from src.staging_client import (
        StagingError,
        registrar_propuesta_staging,
        ruta_staging_db,
    )

    codigo = str((datos_borrador or {}).get("borrador_codigo") or "").strip()
    clave = str((datos_borrador or {}).get("clave_concepto") or "").strip()
    estado = str((datos_borrador or {}).get("estado") or "").strip().lower()
    payload = (datos_borrador or {}).get("payload") or datos_borrador or {}

    if estado != "aprobado":
        return {
            "ok": False,
            "error": f"El borrador debe estar 'aprobado' antes de enviarlo a staging (actual: {estado or '—'}).",
            "via": None,
        }

    db_resuelta = ruta_staging_db(staging_db)
    if usar_cli_apu and codigo:
        try:
            from src.apu_headless_client import (
                ApuHeadlessError,
                promover_staging as apu_promover_staging,
            )
            resp = apu_promover_staging(
                codigo,
                aprobado_por=aprobado_por,
                staging_db=str(db_resuelta) if db_resuelta else None,
            )
            if resp.get("ok"):
                return {
                    "ok": True,
                    "via": "apu_headless",
                    "estado_staging": "en_staging",
                    "data": resp.get("data") or {},
                }
            # Si PU_LAB todavía no implementa `promover-staging`, caemos a staging_client.
            errores = resp.get("errores") or []
            no_soportado = any(
                isinstance(e, dict) and e.get("codigo") == "entrada_invalida"
                for e in errores
            )
            if not no_soportado:
                from src.apu_headless_client import mensaje_error
                return {"ok": False, "error": mensaje_error(resp), "via": "apu_headless"}
        except ApuHeadlessError:
            pass

    try:
        res = registrar_propuesta_staging(
            borrador_codigo=codigo,
            clave_concepto=clave or codigo,
            estado_borrador=estado,
            payload=payload if isinstance(payload, dict) else {"datos": payload},
            aprobado_por_lab=aprobado_por,
            notas=notas,
            ruta=db_resuelta,
        )
        return {
            "ok": True,
            "via": "staging_client",
            "estado_staging": "en_staging",
            "data": res,
        }
    except StagingError as exc:
        return {"ok": False, "error": str(exc), "via": "staging_client"}


# ---------------------------------------------------------------------------
# Helpers tabulares para matriz de Apu (`PU_LAB`)
# ---------------------------------------------------------------------------

def _valor_limpio(v):
    try:
        if v is None or pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def df_componentes_apu(componentes: list[dict]) -> pd.DataFrame:
    """Convierte componentes de un borrador `PU_LAB` a DataFrame tabular."""
    filas = []
    for comp in componentes or []:
        filas.append({
            "tipo": comp.get("tipo") or "material",
            "clave": comp.get("clave") or "",
            "id_temporal": comp.get("id_temporal") or "",
            "descripcion": comp.get("descripcion") or "",
            "unidad": comp.get("unidad") or "",
            "modo_cantidad": comp.get("modo_cantidad") or "cantidad",
            "cantidad": comp.get("cantidad"),
            "rendimiento": comp.get("rendimiento"),
            "factor_desperdicio": float(comp.get("factor_desperdicio") or 0.0),
            "es_porcentual": bool(comp.get("es_porcentual")),
            "es_estimado": bool(comp.get("es_estimado")),
            "requiere_revision": bool(comp.get("requiere_revision")),
            "confianza": float(comp.get("confianza") if comp.get("confianza") is not None else 0.8),
            "nota": comp.get("nota") or "",
        })
    return pd.DataFrame(filas, columns=CAMPOS_COMP_APU)


def componentes_desde_df(df_edit: pd.DataFrame, originales: list[dict]) -> list[dict]:
    """Convierte el DataFrame editado de vuelta al formato de `apu_headless`."""
    salida = []
    for idx, fila in df_edit.iterrows():
        base = {}
        try:
            i = int(idx)
            if float(idx) == i and 0 <= i < len(originales):
                base = dict(originales[i])
        except (TypeError, ValueError):
            base = {}
        comp = dict(base)
        for campo in CAMPOS_COMP_APU:
            valor = fila.get(campo)
            if campo in ("es_porcentual", "es_estimado", "requiere_revision"):
                comp[campo] = bool(valor) if not pd.isna(valor) else False
            elif campo in ("cantidad", "rendimiento", "factor_desperdicio", "confianza"):
                v = _valor_limpio(valor)
                comp[campo] = float(v) if v is not None else (0.0 if campo != "confianza" else 0.8)
            else:
                comp[campo] = _valor_limpio(valor)
        comp["tipo"] = comp.get("tipo") or "material"
        comp["modo_cantidad"] = comp.get("modo_cantidad") or "cantidad"
        if comp["modo_cantidad"] == "rendimiento":
            comp["cantidad"] = None
        else:
            comp["rendimiento"] = None
        if not base and not (comp.get("descripcion") or comp.get("clave") or comp.get("id_temporal")):
            continue
        salida.append(comp)
    return salida


# ---------------------------------------------------------------------------
# Persistencia de sesión de proyecto (.pontem.json) y proyectos recientes
# ---------------------------------------------------------------------------

VERSION_SESION = 1
_ARCHIVO_RECIENTES = Path(__file__).resolve().parents[1] / "datos_locales" / "recientes.json"


def _escribir_json_atomico(ruta: Path, data: Any) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=str(ruta.parent), prefix=ruta.name, suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2, default=str)
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.unlink(tmp)
            except OSError:
                pass


def guardar_sesion_proyecto(
    ruta_destino: str | Path,
    *,
    proyecto: dict[str, Any],
    archivo_entrada: Optional[str | Path] = None,
    repo_path: Optional[str | Path] = None,
    usar_pu_oficial: bool = False,
    conceptos: Optional[list[dict]] = None,
    resultados_base: Optional[list[dict]] = None,
    tokens: Optional[list[str]] = None,
    correcciones: Optional[dict[str, dict]] = None,
    apu_borradores: Optional[dict[str, dict]] = None,
    ia_stats: Optional[dict[str, Any]] = None,
    proyecto_base_id: Optional[int] = None,
) -> Path:
    """Guarda el avance completo del proyecto en un archivo `.pontem.json`."""
    ruta = Path(ruta_destino)
    if not str(ruta).lower().endswith(".pontem.json"):
        ruta = ruta.with_suffix(".pontem.json")
    payload = {
        "formato": "pontem-sesion-proyecto",
        "version": VERSION_SESION,
        "guardado_en": datetime.now().isoformat(timespec="seconds"),
        "archivo_entrada": str(archivo_entrada) if archivo_entrada else "",
        "repo_path": str(repo_path) if repo_path else "",
        "usar_pu_oficial": bool(usar_pu_oficial),
        "proyecto_base_id": int(proyecto_base_id) if proyecto_base_id is not None else None,
        "proyecto": dict(proyecto or {}),
        "conceptos": list(conceptos or []),
        "resultados_base": list(resultados_base or []),
        "tokens": list(tokens or []),
        "correcciones": dict(correcciones or {}),
        "apu_borradores": dict(apu_borradores or {}),
        "ia_stats": dict(ia_stats) if isinstance(ia_stats, dict) else None,
    }
    _escribir_json_atomico(ruta, payload)
    return ruta


def cargar_sesion_proyecto(ruta_origen: str | Path) -> dict[str, Any]:
    """Lee y valida un archivo `.pontem.json` guardado previamente."""
    ruta = Path(ruta_origen)
    if not ruta.exists():
        raise FileNotFoundError(f"No existe el archivo de sesión: {ruta}")
    with open(ruta, "r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict) or data.get("formato") != "pontem-sesion-proyecto":
        raise ValueError("El archivo no corresponde a una sesión válida (.pontem.json).")
    if not isinstance(data.get("resultados_base"), list):
        raise ValueError("La sesión no contiene resultados de comparación.")
    data.setdefault("proyecto", {})
    data.setdefault("conceptos", [])
    data.setdefault("tokens", tokens_resultados(data["resultados_base"]))
    data.setdefault("correcciones", {})
    data.setdefault("apu_borradores", {})
    data.setdefault("usar_pu_oficial", False)
    return data


def listar_proyectos_recientes(
    ruta_indice: Optional[str | Path] = None, limite: int = 10
) -> list[dict[str, str]]:
    """Devuelve los proyectos recientes guardados en `datos_locales/recientes.json`."""
    ruta = Path(ruta_indice) if ruta_indice else _ARCHIVO_RECIENTES
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return []
    items = data.get("recientes") if isinstance(data, dict) else []
    if not isinstance(items, list):
        return []
    out = [x for x in items if isinstance(x, dict) and x.get("ruta")]
    return out[:limite]


def registrar_proyecto_reciente(
    ruta_archivo: str | Path,
    *,
    nombre: str = "",
    cliente: str = "",
    tipo: str = "sesion",
    ruta_indice: Optional[str | Path] = None,
    limite: int = 10,
) -> list[dict[str, str]]:
    """Agrega o promueve un proyecto al principio de la lista de recientes."""
    indice = Path(ruta_indice) if ruta_indice else _ARCHIVO_RECIENTES
    ruta_str = str(Path(ruta_archivo).resolve())
    actuales = [
        x for x in listar_proyectos_recientes(indice, limite=limite * 2)
        if str(x.get("ruta", "")).lower() != ruta_str.lower()
    ]
    entrada = {
        "ruta": ruta_str,
        "nombre": str(nombre or Path(ruta_str).stem),
        "cliente": str(cliente or ""),
        "tipo": str(tipo or "sesion"),
        "actualizado": datetime.now().isoformat(timespec="seconds"),
    }
    nuevos = [entrada] + actuales[: max(1, limite - 1)]
    _escribir_json_atomico(indice, {"version": 1, "recientes": nuevos})
    return nuevos


def eliminar_proyecto_reciente(
    ruta_archivo: str | Path,
    *,
    ruta_indice: Optional[str | Path] = None,
) -> list[dict[str, str]]:
    """Elimina una ruta de la lista de proyectos recientes."""
    indice = Path(ruta_indice) if ruta_indice else _ARCHIVO_RECIENTES
    objetivo = str(Path(ruta_archivo).resolve()).lower()
    actuales = listar_proyectos_recientes(indice, limite=100)
    restantes = [
        x for x in actuales
        if str(Path(str(x.get("ruta", ""))).resolve()).lower() != objetivo
        and str(x.get("ruta", "")).lower() != str(ruta_archivo).lower()
    ]
    _escribir_json_atomico(indice, {"version": 1, "recientes": restantes})
    return restantes


def limpiar_proyectos_recientes(
    *,
    ruta_indice: Optional[str | Path] = None,
) -> list[dict[str, str]]:
    """Vacía la lista de proyectos recientes."""
    indice = Path(ruta_indice) if ruta_indice else _ARCHIVO_RECIENTES
    _escribir_json_atomico(indice, {"version": 1, "recientes": []})
    return []
