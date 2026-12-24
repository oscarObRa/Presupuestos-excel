"""
app.py — Workbench de presupuestación PONTEM (Streamlit).

Cambio de flujo (rama feature/workbench-revision):

    1. Se sube la entrada y se compara.
    2. TODO se revisa y corrige en la app: las hojas del libro se muestran
       antes de exportar (Presupuesto, Insumos, Cuadrillas, Variables,
       Revisión y cada APU).
    3. El .xlsx y el .pdf son la SALIDA final, no el escritorio de trabajo.

Uso:
    streamlit run app.py
"""

import hashlib
import json
import os
import shutil
import sys
import tempfile
import traceback
from datetime import date
from pathlib import Path

# Asegurar que src/ está en el path
SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))


def detectar_repo_pontem() -> Path:
    """Busca el repo de costos entre carpetas hermanas usando el contrato."""
    try:
        from src.costeo_client import descubrir_repo_costeo
        repo = descubrir_repo_costeo(SCRIPT_DIR)
        if repo:
            return repo
    except Exception:
        pass
    return SCRIPT_DIR.parent / "costeo"


def info_snapshot_costos(repo: Path | str | None) -> dict | None:
    """Resuelve EN VIVO la fuente de costos (modelo vivo: la BD canónica).

    Devuelve {"modo": "bd"|"json", "ruta", "conceptos", "apus", "version",
    "fecha_generado", "moneda"} o None si no hay nada.
    """
    try:
        from src.costeo_client import info_fuente_costos
        info = info_fuente_costos(repo)
        return info or None
    except Exception:
        return None


REPO_PONTEM_DEFAULT = detectar_repo_pontem()

import streamlit as st
import pandas as pd

from src.lector_entrada import leer_entrada
from src.matcher import (
    Matcher,
    PISO_BUSQUEDA,
    UMBRAL_CONFIRMADO,
    UMBRAL_PREFERENTE,
)
from src.constructor import construir_presupuesto
from src.apu_db import ProveedorAPU
from src.costeo_client import ClienteCosteo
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
    precios_vigentes,
    quitar_alias,
    quitar_concepto_local,
    quitar_precio,
)
from src.retorno_costeo import (
    construir_propuesta,
    exportar_propuesta,
    resumen_propuesta,
    validar_propuesta,
)
from src.apu_headless_client import (
    ApuHeadlessError,
    aprobar as apu_headless_aprobar,
    crear_insumo_faltante as apu_headless_crear_insumo,
    editar_componentes as apu_headless_editar,
    exportar_excel as apu_headless_exportar,
    generar as apu_headless_generar,
    mensaje_error as apu_headless_error,
    normalizar as apu_headless_normalizar,
    obtener as apu_headless_obtener,
    rechazar as apu_headless_rechazar,
    validar as apu_headless_validar,
)
from src.workbench import (
    ESTADOS,
    ESTADOS_PENDIENTES,
    ETIQUETAS_ESTADO,
    aplicar_correcciones,
    aplicar_lineas_apu,
    cargar_apus,
    construir_vista_previa,
    firma_sesion,
    fusionar_edicion,
    fusionar_pu,
    leer_hojas,
    overrides_apu,
    resumen_estados,
    tabla_desglose,
    tabla_presupuesto,
    tabla_revision,
    tokens_resultados,
)

# ---------------------------------------------------------------------------
# Config de página
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Presupuestador PONTEM · Workbench",
    page_icon="📊",
    layout="wide",
)

SOLO_LECTURA = ["id", "partida", "concepto", "unidad", "clave", "score",
                "candidatos", "pu_sugerido", "pu_efectivo", "importe",
                "origen", "aviso"]

_DEFAULTS = {
    "fase": "inicio",
    "conceptos": [],
    "resultados": [],
    "tokens": [],
    "correcciones": {},
    "archivo_nombre": None,
    "archivo_bytes": None,
    "stats": {},
    "cost_client": None,
    "apu_provider": None,
    "matcher": None,
    "repo_usado": None,
    "vista_path": None,
    "vista_firma": None,
    "vista_carpeta": None,
    "validacion": None,
    "export_xlsx": None,
    "export_pdf": None,
    "apu_borradores": {},
    "apu_borradores_cache": {},
}


@st.cache_data(ttl=15, show_spinner=False)
def _cargar_llm_cfg_cached(config_path: str) -> dict:
    from src.llm import cargar_config_llm
    return cargar_config_llm(config_path)


def init_estado():
    for k, v in _DEFAULTS.items():
        if k not in st.session_state:
            st.session_state[k] = v


def nueva_sesion():
    apu_prov_prev = st.session_state.get("apu_provider")
    if apu_prov_prev is not None and hasattr(apu_prov_prev, "canonico"):
        try:
            apu_prov_prev.canonico.cerrar()
        except Exception:
            pass
    _borrar_vista()
    for k in _DEFAULTS:
        st.session_state.pop(k, None)
    init_estado()
    st.rerun()


def _borrar_vista():
    carpeta = st.session_state.get("vista_carpeta")
    if carpeta:
        shutil.rmtree(carpeta, ignore_errors=True)
    st.session_state["vista_path"] = None
    st.session_state["vista_firma"] = None
    st.session_state["vista_carpeta"] = None
    st.session_state["validacion"] = None


def _num(valor, default: float = 0.0) -> float:
    """Número seguro para widgets (None/NaN -> default)."""
    try:
        if valor is None or pd.isna(valor):
            return default
        return float(valor)
    except (TypeError, ValueError):
        return default


def _set_correccion(tok: str, **cambios):
    """Actualiza (o crea) la corrección de una fila."""
    corr = dict(st.session_state.get("correcciones") or {})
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
    st.session_state["correcciones"] = corr


def _matcher_con_locales(cliente):
    """Matcher con los aliases y conceptos locales vigentes (B-18).

    La regla de coincidencia es fija (B-23): 75 % confirmado, 35 % piso.
    """
    return Matcher(
        cliente=cliente,
        aliases=indice_aliases(cargar_aliases()),
        locales=indice_conceptos(cargar_conceptos()),
    )


def _correcciones_precios_locales(resultados: list[dict]) -> dict:
    """Correcciones `pu_manual` para los precios locales vigentes (B-18)."""
    vigentes = precios_vigentes(cargar_precios())
    if not vigentes:
        return {}
    out = {}
    for tok, res in zip(tokens_resultados(resultados), resultados):
        clave = str(res.get("clave_sugerida") or "")
        if clave in vigentes:
            out[tok] = {"pu_manual": round(float(vigentes[clave]), 4)}
    return out


# ---------------------------------------------------------------------------
# Sidebar: datos del proyecto
# ---------------------------------------------------------------------------

init_estado()

st.title("📊 Presupuestador PONTEM")
st.caption("Revisa y corrige en pantalla. El Excel y el PDF son el resultado final.")

with st.sidebar:
    st.header("⚙️ Datos del Proyecto")

    nombre = st.text_input("Nombre del proyecto", value="PROYECTO DE CONSTRUCCIÓN")
    cliente = st.text_input("Cliente / Empresa", value="CLIENTE, S.A. DE C.V.")
    fecha_proy = st.date_input("Fecha del presupuesto", value=date.today())

    colc1, colc2 = st.columns(2)
    with colc1:
        cotizacion = st.text_input("Cotización No.", value="COT-001")
    with colc2:
        revision = st.text_input("Revisión", value="R01")

    st.divider()
    st.subheader("Variables de precio")

    col1, col2 = st.columns(2)
    with col1:
        ind_campo = st.number_input("% Indirectos campo", min_value=0.0, max_value=1.0,
                                    value=0.14, step=0.01, format="%.2f")
        ind_oficina = st.number_input("% Indirectos oficina", min_value=0.0, max_value=1.0,
                                      value=0.05, step=0.01, format="%.2f")
        financiamiento = st.number_input("% Financiamiento", min_value=0.0, max_value=1.0,
                                         value=0.0135, step=0.001, format="%.4f")
    with col2:
        utilidad = st.number_input("% Utilidad", min_value=0.0, max_value=1.0,
                                   value=0.08, step=0.01, format="%.2f")
        iva = st.number_input("% IVA", min_value=0.0, max_value=1.0,
                              value=0.16, step=0.01, format="%.2f")

    st.caption(
        f"Regla fija de coincidencia: **≥{UMBRAL_CONFIRMADO} %** confirmado · "
        f"{UMBRAL_PREFERENTE}–{UMBRAL_CONFIRMADO} % preferente · "
        f"{PISO_BUSQUEDA} % piso. La IA parte de 60 % mínimo. "
        "No es configurable."
    )

    st.divider()
    st.subheader("🤖 IA (opcional)")
    try:
        from src.llm import ClienteLLM
        _llm_cfg = _cargar_llm_cfg_cached(str(SCRIPT_DIR / "config.yaml"))
        _llm = ClienteLLM(_llm_cfg)
        st.caption(_llm.estado())
        usar_ia = st.checkbox("Usar IA para dudosos / sin coincidencia", value=False,
                              disabled=not _llm.disponible,
                              help="Resuelve los conceptos dudosos con DeepSeek/OpenRouter. Requiere .env con API key.")
    except Exception:
        _llm_cfg, _llm, usar_ia = {}, None, False

    st.divider()
    st.subheader("📁 Catálogo PONTEM")

    repo_path = st.text_input(
        "Ruta del repo PONTEM",
        value=str(REPO_PONTEM_DEFAULT),
        help=("Carpeta del repo de costos. Se consume su BD canónica "
              "costos_canonico.db en modo read-only (modelo vivo): sin copias, "
              "sin snapshots. Si PONTEM_COSTOS_DB está definida, esa ruta "
              "manda."),
    )

    _snap = info_snapshot_costos(repo_path)
    if _snap:
        if _snap.get("modo") == "bd":
            st.success(
                "**Catálogo vivo (BD canónica)**"
                + (f" · esquema v{_snap.get('version')}" if _snap.get('version') else "")
                + (f" ({_snap.get('fecha_generado')})" if _snap.get('fecha_generado') else "")
            )
            st.caption(
                f"{_snap.get('apus', '?')} APUs · {_snap.get('conceptos', '?')} conceptos · "
                f"{_snap.get('moneda', 'MXN')} · read-only\n\n`{_snap.get('ruta', '')}`"
            )
        else:
            st.success(
                f"**Catálogo v{_snap.get('version', '?')}** (JSON)"
                + (f" ({_snap.get('fecha_generado')})" if _snap.get('fecha_generado') else "")
            )
            st.caption(
                f"{_snap.get('apus', '?')} APUs · {_snap.get('conceptos', '?')} conceptos · "
                f"{_snap.get('moneda', 'MXN')}\n\n`{_snap.get('ruta', '')}`"
            )
    else:
        st.error("Sin fuente de costos: falta la BD canónica "
                 "costos_canonico.db (o define PONTEM_COSTOS_DB) en la ruta indicada.")

    cotizar_apu = st.checkbox(
        "PU con fórmulas vivas (editar Insumos mueve el total)",
        value=True,
        help=("El PU nace del catálogo de costeo (semilla), pero en el libro "
              "queda ligado con fórmula a la hoja APU (que a su vez lee "
              "Insumos): si luego editas precios en Excel, el PU y el total "
              "se recalculan solos. Desactívalo solo si necesitas congelar "
              "el PU oficial del catálogo como valor fijo."),
    )
    usar_pu_oficial = not cotizar_apu

    st.divider()
    st.subheader("📂 Carpeta de salida")
    default_salida = SCRIPT_DIR / "salidas"
    salida_path = st.text_input(
        "Ruta de salida",
        value=str(default_salida),
        help="Carpeta donde se guardarán el presupuesto.xlsx y presupuesto.pdf finales."
    )
    carpeta_salida = Path(salida_path)
    st.caption(f"📁 Salida: `{carpeta_salida}`")

    st.divider()
    if st.button("🆕 Nueva sesión", width="stretch",
                 help="Descarta el análisis y las correcciones actuales."):
        nueva_sesion()


def proyecto_actual() -> dict:
    return {
        "nombre": nombre,
        "clave": (st.session_state.get("archivo_nombre") or "PROYECTO").replace(".xlsx", ""),
        "cliente": cliente,
        "fecha": str(fecha_proy),
        "cotizacion": cotizacion,
        "revision": revision,
        "indirectos_campo": float(ind_campo),
        "indirectos_oficina": float(ind_oficina),
        "financiamiento": float(financiamiento),
        "utilidad": float(utilidad),
        "iva": float(iva),
    }


# ---------------------------------------------------------------------------
# Fase 1: entrada + análisis
# ---------------------------------------------------------------------------

if st.session_state["fase"] != "workbench":
    st.header("📄 1. Archivo de entrada")
    st.markdown(
        "Sube tu archivo `.xlsx` con los conceptos a cotizar. "
        "Columnas esperadas: `id` | `partida` | `concepto` | `unidad` | `cantidad`"
    )

    archivo = st.file_uploader(
        "Selecciona el archivo de entrada",
        type=["xlsx"],
        help="También puedes arrastrar el archivo aquí",
    )

    if archivo is not None:
        try:
            df_preview = pd.read_excel(archivo)
            st.write(f"**{len(df_preview)} filas encontradas**")
            st.dataframe(df_preview, width="stretch", height=200)
        except Exception as e:
            st.error(f"Error al leer el archivo: {e}")

    st.divider()
    col_btn, col_space = st.columns([1, 3])
    with col_btn:
        analizar = st.button("🔎 Analizar y abrir workbench", type="primary",
                             width="stretch")

    if analizar:
        if archivo is None:
            st.error("Primero selecciona un archivo de entrada.")
        else:
            ruta_entrada = None
            try:
                with st.status("Analizando conceptos...", expanded=True) as status:
                    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
                        tmp.write(archivo.getvalue())
                        ruta_entrada = tmp.name

                    st.write("Leyendo archivo de entrada...")
                    conceptos = leer_entrada(ruta_entrada)
                    st.write(f"✓ {len(conceptos)} conceptos leídos")

                    st.write("Ubicando repo de costos PONTEM...")
                    cost_client = ClienteCosteo(repo_path) if repo_path else ClienteCosteo()
                    if not cost_client.disponible:
                        st.error(f"No se encontró la fuente de costos (BD canónica "
                                 f"costos_canonico.db o catálogo) en `{repo_path}`")
                        st.stop()
                    st.write(f"✓ {cost_client.descripcion_contrato()}")

                    st.write("Cargando APUs (BD canónica)...")
                    apu_prov = ProveedorAPU(repo=str(cost_client.repo) if cost_client.repo else None)
                    if apu_prov.disponible:
                        n_apus = apu_prov.cargar_indice()
                        stats_prov = apu_prov.stats().get("canonica", {})
                        st.write(f"✓ BD canónica: {n_apus:,} APUs "
                                 f"({stats_prov.get('conceptos', 0):,} conceptos)")
                    else:
                        st.warning("Sin BD canónica: los APUs/Insumos quedarán vacíos.")

                    st.write("Comparando conceptos...")
                    matcher = _matcher_con_locales(cost_client)
                    resultados = matcher.emparejar(conceptos)
                    corr_locales = _correcciones_precios_locales(resultados)
                    st.session_state["ia_stats"] = None

                    if usar_ia and _llm is not None:
                        pend = sum(1 for r in resultados
                                   if r["estado"] in ("dudoso", "sin_match"))
                        if pend:
                            st.write(f"Consultando IA ({pend} pendientes)...")
                            try:
                                from src.llm import CONFIANZA_MIN_IA, aplicar_sugerencias
                                ia_stats: dict = {}
                                prog_ia = st.progress(0.0, text="IA: iniciando...")

                                def _on_prog_ia(etapa: str, actual: int, total: int):
                                    frac = min(1.0, max(0.0, actual / max(1, total)))
                                    etq = "expansión" if etapa == "expansion" else "selección"
                                    prog_ia.progress(
                                        frac,
                                        text=f"IA ({etq}): lote {actual}/{total}",
                                    )

                                sugerencias = _llm.resolver(
                                    resultados, buscar=matcher.candidatos_para_ia,
                                    stats=ia_stats, on_progreso=_on_prog_ia)
                                prog_ia.empty()
                                aplicadas = aplicar_sugerencias(
                                    resultados, cost_client, sugerencias,
                                    auto_aplicar=_llm_cfg.get("auto_aplicar", True),
                                    confianza_minima=CONFIANZA_MIN_IA)
                                quedan = sum(1 for r in resultados
                                             if r["estado"] in ("dudoso", "sin_match"))
                                ia_stats.update(
                                    sugerencias=len(sugerencias),
                                    aplicadas=int(aplicadas),
                                    no_aplicadas=max(0, len(sugerencias) - int(aplicadas)),
                                    quedan=quedan,
                                )
                                st.session_state["ia_stats"] = ia_stats
                                st.write(
                                    f"✓ IA: {ia_stats['pendientes']} pendientes → "
                                    f"{ia_stats['enviados']} enviados → "
                                    f"{len(sugerencias)} sugerencias → "
                                    f"{aplicadas} aplicadas → quedan {quedan}")
                                if ia_stats.get("lotes_fallidos"):
                                    st.warning(
                                        f"{ia_stats['lotes_fallidos']} lote(s) de IA fallaron "
                                        f"parcialmente: {'; '.join(ia_stats.get('errores_lote') or [])[:250]}")
                                if ia_stats.get("tope_alcanzado"):
                                    st.warning(
                                        f"Se alcanzó el tope de {ia_stats['tope']} "
                                        f"por corrida; {ia_stats['sin_enviar']} "
                                        "pendientes no se enviaron.")
                            except Exception as eia:
                                st.warning(f"IA: {eia}")

                    stats = matcher.stats_matcheo(resultados)
                    status.update(label="Análisis completo", state="complete")

                st.session_state["conceptos"] = conceptos
                st.session_state["resultados"] = resultados
                st.session_state["tokens"] = tokens_resultados(resultados)
                st.session_state["correcciones"] = corr_locales
                st.session_state["archivo_nombre"] = archivo.name
                st.session_state["archivo_bytes"] = archivo.getvalue()
                st.session_state["stats"] = stats
                st.session_state["cost_client"] = cost_client
                st.session_state["apu_provider"] = apu_prov
                st.session_state["matcher"] = matcher
                st.session_state["repo_usado"] = repo_path
                st.session_state["fase"] = "workbench"
                _borrar_vista()
                st.session_state["export_xlsx"] = None
                st.session_state["export_pdf"] = None
                st.rerun()
            except Exception as e:
                st.error(f"Error: {e}")
                st.code(traceback.format_exc())
            finally:
                if ruta_entrada and os.path.exists(ruta_entrada):
                    try:
                        os.unlink(ruta_entrada)
                    except OSError:
                        pass

    st.divider()
    st.caption("Presupuestador PONTEM · Workbench de revisión · "
               "Catálogo de costos unitarios")
    st.stop()


# ---------------------------------------------------------------------------
# Fase 2: workbench
# ---------------------------------------------------------------------------

resultados_base = st.session_state["resultados"]
tokens = st.session_state["tokens"]
correcciones = st.session_state["correcciones"]
cost_client = st.session_state["cost_client"]
apu_prov = st.session_state["apu_provider"]
matcher = st.session_state["matcher"]
proyecto = proyecto_actual()

# Resultados con correcciones aplicadas (nunca se muta el original)
resultados = aplicar_correcciones(resultados_base, correcciones, tokens,
                                  cliente=cost_client, apu_provider=apu_prov)
apus_originales = cargar_apus(resultados, tokens, apu_prov)
apus = {
    tok: aplicar_lineas_apu(apu, (correcciones.get(tok) or {}).get("lineas"))
    for tok, apu in apus_originales.items()
}
resumen = resumen_estados(resultados)
# Precalcular tabla_presupuesto una sola vez por rerun (se usa en tab_pres y tab_exp: B-34)
df_pres_global, totales_global = tabla_presupuesto(
    resultados, tokens, proyecto=proyecto, apus=apus,
    usar_pu_oficial=usar_pu_oficial)

firma_actual = firma_sesion(resultados_base, correcciones, proyecto, usar_pu_oficial)
vista_path = st.session_state.get("vista_path")
al_dia = bool(vista_path) and st.session_state.get("vista_firma") == firma_actual


def actualizar_vista():
    _borrar_vista()
    carpeta = Path(tempfile.mkdtemp(prefix="pontem_workbench_"))
    with st.status("Generando vista previa del libro...", expanded=True) as status:
        st.write("Escribiendo hojas del Excel (sin exportarlo todavía)...")
        ruta = construir_vista_previa(
            resultados, proyecto,
            ruta_plantilla=str(SCRIPT_DIR / "plantillas" / "machote.xlsx"),
            carpeta=str(carpeta),
            apu_provider=apu_prov,
            correcciones=correcciones,
            tokens=tokens,
            usar_pu_oficial=usar_pu_oficial,
        )
        status.update(label="Vista previa lista", state="complete")
    st.session_state["vista_path"] = str(ruta)
    st.session_state["vista_carpeta"] = str(carpeta)
    st.session_state["vista_firma"] = firma_sesion(
        resultados_base, correcciones, proyecto, usar_pu_oficial)
    st.session_state["validacion"] = None


# ---------------------------------------------------------------------------
# Cabecera del workbench
# ---------------------------------------------------------------------------

st.header("🧭 Workbench de revisión")
st.caption(
    f"**{st.session_state.get('archivo_nombre')}** · {resumen['total']} conceptos · "
    f"{resumen['con_precio']} con precio ({resumen['pct_con_precio']}%) · "
    f"{resumen['pendientes']} pendientes · {resumen['resueltos']} resueltos"
)

m1, m2, m3, m4 = st.columns(4)
m1.metric("Conceptos", resumen["total"])
m2.metric("Con precio", resumen["con_precio"])
m3.metric("Dudosos", resumen["dudosos"])
m4.metric("Sin coincidencia", resumen["sin_match"])

# --- B-17: qué hizo la IA en el análisis (persistido, no solo en el spinner) ---
ia_stats = st.session_state.get("ia_stats")
if ia_stats:
    with st.expander(
            f"🤖 IA: {ia_stats.get('aplicadas', 0)} aplicadas de "
            f"{ia_stats.get('sugerencias', 0)} sugerencias · "
            f"{ia_stats.get('quedan', 0)} pendientes", expanded=False):
        c_ia1, c_ia2, c_ia3, c_ia4, c_ia5 = st.columns(5)
        c_ia1.metric("Pendientes", ia_stats.get("pendientes", 0))
        c_ia2.metric("Enviados a IA", ia_stats.get("enviados", 0))
        c_ia3.metric("Sugerencias", ia_stats.get("sugerencias", 0))
        c_ia4.metric("Aplicadas", ia_stats.get("aplicadas", 0))
        c_ia5.metric("Quedan", ia_stats.get("quedan", 0))
        st.caption(
            "La IA solo recibe conceptos **dudosos** o **sin coincidencia**. "
            "Primero genera consultas de búsqueda (expansión) y luego elige "
            "solo entre los candidatos recuperados de la BD. "
            f"Tope por corrida: **{ia_stats.get('tope', 200)}**. "
            "«Propuesto» (sugerencia con confianza baja) no es lo mismo que "
            "«aplicado»; lo no aplicado sigue en Pendientes."
        )
        if ia_stats.get("consultas"):
            st.caption(
                f"Consultas de búsqueda ejecutadas: **{ia_stats.get('consultas', 0)}** · "
                f"conceptos con expansión IA: **{ia_stats.get('expandidos', 0)}** · "
                f"conceptos con candidatos extra: **{ia_stats.get('candidatos_extra', 0)}**"
            )
        if ia_stats.get("lotes_fallidos"):
            st.warning(
                f"{ia_stats['lotes_fallidos']} lote(s) fallaron durante la corrida: "
                + "; ".join(ia_stats.get("errores_lote") or [])[:300])
        if ia_stats.get("tope_alcanzado"):
            st.warning(
                f"Se alcanzó el tope de {ia_stats.get('tope')} por corrida: "
                f"{ia_stats.get('sin_enviar', 0)} pendientes no se enviaron "
                "a la IA.")
        if ia_stats.get("omitidos_sin_candidatos"):
            st.info(
                f"{ia_stats['omitidos_sin_candidatos']} pendientes no tenían "
                "candidatos ni por búsqueda; hay que capturarlos a mano.")

col_a, col_b, col_c, col_d = st.columns([2, 1, 1, 1])
with col_a:
    if not vista_path:
        st.info("La vista previa del libro aún no se ha generado.")
    elif al_dia:
        st.success("✅ La vista previa está al día con tus correcciones.")
    else:
        st.warning("⚠️ Hay cambios sin reflejar en la vista previa.")
with col_b:
    if st.button("👁️ Actualizar vista", type="primary", width="stretch",
                 help="Regenera las hojas del libro con las correcciones actuales."):
        actualizar_vista()
        st.rerun()
with col_c:
    if st.button("🔄 Volver a comparar", width="stretch",
                 help="Vuelve a comparar los conceptos con la regla fija (75/65/35) (conserva correcciones)."):
        try:
            with st.spinner("Volviendo a comparar..."):
                matcher = _matcher_con_locales(matcher.cliente)
                nuevos = matcher.emparejar(st.session_state["conceptos"])
                corr_locales = _correcciones_precios_locales(nuevos)
            st.session_state["matcher"] = matcher
            st.session_state["resultados"] = nuevos
            st.session_state["tokens"] = tokens_resultados(nuevos)
            corr_actual = dict(st.session_state.get("correcciones") or {})
            for tok, corr in corr_locales.items():
                corr_actual.setdefault(tok, corr)
            st.session_state["correcciones"] = corr_actual
            st.session_state["stats"] = matcher.stats_matcheo(nuevos)
            st.session_state["ia_stats"] = None
            _borrar_vista()
            st.rerun()
        except Exception as e:
            st.error(f"No se pudo volver a comparar: {e}")
with col_d:
    if st.button("🆕 Nueva sesión", width="stretch"):
        nueva_sesion()

if not vista_path:
    # Primera entrada al workbench: la vista del libro es la pantalla base.
    actualizar_vista()
    st.rerun()


# ---------------------------------------------------------------------------
# B-21 (opción 2): abrir el APU del concepto seleccionado en un modal
# ---------------------------------------------------------------------------

def _guardar_apu_correccion(tok: str, lineas: dict, usar_pu: bool, pu: float):
    """Guarda desglose + PU local de un concepto en las correcciones de sesión."""
    corr = dict(st.session_state.get("correcciones") or {})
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
    st.session_state["correcciones"] = corr


def _lineas_desde_editor(df_edit, apu_original, lineas_actuales: dict) -> dict:
    """Traduce lo editado en la tabla de desglose a {linea: {cantidad, costo}} (B-34).

    Compara contra el APU ORIGINAL (sin overrides previos) para que restaurar
    un valor al original limpie el override en lugar de conservarlo.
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


@st.dialog("🧾 APU del concepto", width="large")
def dialogo_apu(tok: str, pu_ef: float = 0.0, importe_ef: float = 0.0):
    res = next((r for r in resultados if r.get("_token") == tok), None)
    if res is None:
        st.error("No se encontró el concepto.")
        return
    apu = apus.get(tok)
    apu_orig = apus_originales.get(tok) or apu
    st.markdown(f"**{res.get('id_entrada', '')}** · {res.get('concepto_entrada', '')}")
    st.caption(
        f"Clave `{res.get('clave_sugerida', '')}` · "
        f"Estado **{ETIQUETAS_ESTADO.get(res.get('estado', ''), res.get('estado', ''))}** · "
        f"Unidad {res.get('unidad_sugerida') or res.get('unidad_entrada', '')} · "
        f"Cantidad {float(res.get('cantidad') or 0):,.2f}")

    m1, m2, m3 = st.columns(3)
    m1.metric("PU catálogo", f"${float(res.get('pu_sugerido') or 0):,.2f}")
    m2.metric("PU efectivo", f"${float(pu_ef):,.2f}")
    m3.metric("Importe", f"${float(importe_ef):,.2f}")

    lineas_actuales = dict((correcciones.get(tok) or {}).get("lineas") or {})
    lineas_nuevas = lineas_actuales
    if apu:
        df_apu = tabla_desglose(apu, proyecto)
        df_edit = st.data_editor(
            df_apu, width="stretch", height=320, num_rows="fixed",
            key=f"dlg_apu_{tok}",
            disabled=["#", "Tipo", "Clave", "Descripción", "Unidad", "Importe",
                      "Origen"],
            column_config={
                "Cantidad": st.column_config.NumberColumn(format="%.4f",
                                                          min_value=0.0),
                "Costo unit.": st.column_config.NumberColumn(format="$%.2f",
                                                             min_value=0.0),
                "Importe": st.column_config.NumberColumn(format="$%.2f"),
            },
        )
        lineas_nuevas = _lineas_desde_editor(df_edit, apu_orig, lineas_actuales)
    else:
        st.info("Este concepto no tiene desglose de APU (concepto manual o sin "
                "coincidencia). Puedes ajustar el PU local aquí abajo.")

    tiene_pu = (correcciones.get(tok) or {}).get("pu_manual") is not None
    usar_pu = st.checkbox("Ajustar PU local (no cambia el catálogo)",
                          value=tiene_pu, key=f"dlg_usar_pu_{tok}")
    pu_actual = _num((correcciones.get(tok) or {}).get("pu_manual"))
    pu_local = st.number_input(
        "PU local ($)", min_value=0.0, value=pu_actual, step=1.0, format="%.2f",
        disabled=not usar_pu, key=f"dlg_pu_{tok}")

    clave_pu = str(res.get("clave_sugerida") or "")
    precio_guardado = indice_precios(cargar_precios()).get(clave_pu)
    recordar_pu = st.checkbox(
        "Recordar este PU para la clave en próximos presupuestos",
        value=False,
        disabled=not usar_pu or not clave_pu
        or clave_pu.upper().startswith(("LOCAL-", "MANUAL")),
        help="Se guarda en `datos_locales/precios.json` con vigencia. "
             "No modifica el catálogo oficial.",
        key=f"dlg_recordar_{tok}")
    vig_hasta = st.text_input(
        "Vigente hasta (AAAA-MM-DD, opcional)", value="",
        disabled=not recordar_pu, key=f"dlg_hasta_{tok}")
    motivo_pu = st.text_input(
        "Motivo del precio local (opcional)",
        value=str((precio_guardado or {}).get("motivo", "")),
        disabled=not recordar_pu, key=f"dlg_motivo_{tok}")
    if precio_guardado:
        st.caption(
            f"Precio local guardado: **${float(precio_guardado.get('pu', 0)):,.2f}** "
            f"· desde {precio_guardado.get('desde') or '—'} "
            f"· hasta {precio_guardado.get('hasta') or '—'}"
        )
        if st.button("🗑️ Quitar precio local guardado", key=f"dlg_quitar_pu_{tok}"):
            quitar_precio(clave_pu)
            st.toast("Precio local eliminado.")
            st.rerun()

    b1, b2 = st.columns(2)
    with b1:
        if st.button("💾 Guardar", type="primary", width="stretch",
                     key=f"dlg_guardar_{tok}"):
            _guardar_apu_correccion(tok, lineas_nuevas, usar_pu, pu_local)
            if (usar_pu and recordar_pu and clave_pu
                    and not clave_pu.upper().startswith(("LOCAL-", "MANUAL"))):
                guardar_precio(
                    clave_pu, pu_local,
                    desde=date.today().isoformat(),
                    hasta=vig_hasta.strip(),
                    motivo=motivo_pu,
                    presupuesto=st.session_state.get("archivo_nombre", ""),
                    proyecto=proyecto.get("nombre", ""),
                )
            st.toast("Cambios del APU guardados.")
            st.rerun()
    with b2:
        if st.button("Cerrar", width="stretch", key=f"dlg_cerrar_{tok}"):
            st.rerun()

    st.divider()
    with st.expander("📤 Proponer este concepto a la base general (borrador local)"):
        st.caption(
            "Falta el contrato v1.3 y el importador de costeo (R-6/R-7): "
            "**no se envía** a costeo. Se genera un JSON local para revisión."
        )
        if st.button("Generar borrador JSON", key=f"prop_gen_{tok}"):
            apus_base = cargar_apus(resultados_base, tokens, apu_prov)
            payload = construir_propuesta(
                resultados, tokens, correcciones=correcciones, apus=apus_base,
                proyecto=proyecto, origen="workbench",
                presupuesto=st.session_state.get("archivo_nombre", ""),
            )
            errores = validar_propuesta(payload)
            if errores:
                st.error("No se pudo generar: " + " | ".join(errores))
            else:
                ruta = exportar_propuesta(payload)
                st.session_state[f"prop_path_{tok}"] = str(ruta)
                st.success(f"Borrador generado: `{ruta.name}`")
                st.json(resumen_propuesta(payload))
        ruta_prop = st.session_state.get(f"prop_path_{tok}")
        if ruta_prop and Path(ruta_prop).exists():
            st.download_button(
                "⬇️ Descargar borrador JSON",
                data=Path(ruta_prop).read_bytes(),
                file_name=Path(ruta_prop).name,
                mime="application/json",
                key=f"prop_dl_{tok}",
            )
        st.button("🚫 Enviar a costeo (deshabilitado: falta contrato v1.3)",
                  disabled=True, key=f"prop_send_{tok}")


# ---------------------------------------------------------------------------
# Integración con Apu (PU_LAB via `apu_headless` CLI local, contrato v1.0)
# ---------------------------------------------------------------------------

_CAMPOS_COMP_APU = [
    "tipo", "clave", "id_temporal", "descripcion", "unidad", "modo_cantidad",
    "cantidad", "rendimiento", "factor_desperdicio", "es_porcentual",
    "es_estimado", "requiere_revision", "confianza", "nota",
]
_TIPOS_COMP_APU = ["material", "mano_obra", "equipo", "herramienta", "auxiliar"]
_ALCANCES_APU = {
    "ambiguo": "Ambiguo (asumir suministro + colocación)",
    "suministro": "Solo suministro",
    "suministro_colocacion": "Suministro + colocación",
}


def _apu_registro(tok: str) -> dict:
    mapa = st.session_state.get("apu_borradores") or {}
    return dict(mapa.get(tok) or {})


def _apu_guardar_registro(tok: str, **cambios):
    mapa = dict(st.session_state.get("apu_borradores") or {})
    reg = dict(mapa.get(tok) or {})
    for k, v in cambios.items():
        if v is None:
            reg.pop(k, None)
        else:
            reg[k] = v
    if reg:
        mapa[tok] = reg
    else:
        mapa.pop(tok, None)
    st.session_state["apu_borradores"] = mapa


def _apu_obtener_cached(codigo: str, *, forzar: bool = False) -> dict:
    """Cachea `apu_headless obtener` en sesión para no lanzar un subproceso en cada clic (B-34)."""
    cache = dict(st.session_state.get("apu_borradores_cache") or {})
    if not forzar and codigo in cache:
        return cache[codigo]
    resp = apu_headless_obtener(codigo)
    if resp.get("ok"):
        cache[codigo] = resp
        st.session_state["apu_borradores_cache"] = cache
    return resp


def _apu_invalidar_cache(codigo: str | None):
    if not codigo:
        return
    cache = dict(st.session_state.get("apu_borradores_cache") or {})
    if codigo in cache:
        cache.pop(codigo, None)
        st.session_state["apu_borradores_cache"] = cache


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


def _df_componentes_apu(componentes: list[dict]) -> pd.DataFrame:
    filas = []
    for comp in componentes or []:
        fila = {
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
        }
        filas.append(fila)
    return pd.DataFrame(filas, columns=_CAMPOS_COMP_APU)


def _componentes_desde_df(df_edit: pd.DataFrame, originales: list[dict]) -> list[dict]:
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
        for campo in _CAMPOS_COMP_APU:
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
        # Ignorar filas nuevas totalmente vacías del editor.
        if not base and not (comp.get("descripcion") or comp.get("clave") or comp.get("id_temporal")):
            continue
        salida.append(comp)
    return salida


@st.dialog("🧩 Completar con Apu (PU_LAB)", width="large")
def dialogo_completar_con_apu(tok: str):
    res = next((r for r in resultados if r.get("_token") == tok), None)
    if res is None:
        st.error("No se encontró el concepto.")
        return
    st.markdown(f"**{res.get('id_entrada', '')}** · {res.get('concepto_entrada', '')}")
    st.caption(
        "Apu usa el CLI local `apu_headless` de PU_LAB (sin Streamlit de PU_LAB, "
        "sin precios en la respuesta). La promoción a la canónica **no** se hace "
        "desde aquí; queda para el flujo staging/Costeo."
    )

    reg = _apu_registro(tok)
    codigo = reg.get("borrador_codigo")

    with st.expander("🤖 Generar borrador con Apu", expanded=not codigo):
        g1, g2, g3 = st.columns([3, 1, 1])
        with g1:
            concepto_apu = st.text_area(
                "Concepto para Apu",
                value=str(res.get("concepto_entrada") or ""),
                key=f"apu_gen_concepto_{tok}",
            )
        with g2:
            unidad_apu = st.text_input(
                "Unidad",
                value=str(res.get("unidad_entrada") or res.get("unidad_sugerida") or "m2"),
                key=f"apu_gen_unidad_{tok}",
            )
        with g3:
            alcance_apu = st.selectbox(
                "Alcance",
                options=list(_ALCANCES_APU.keys()),
                format_func=lambda k: _ALCANCES_APU[k],
                key=f"apu_gen_alcance_{tok}",
            )
        clave_apu = st.text_input(
            "Clave de concepto (opcional; vacío = Apu crea PRE-XXXX)",
            value="",
            key=f"apu_gen_clave_{tok}",
        )
        if st.button("🤖 Generar borrador con Apu", type="primary",
                     key=f"apu_gen_btn_{tok}"):
            if len(concepto_apu.strip()) < 3 or not unidad_apu.strip():
                st.warning("Escribe un concepto (mín. 3 caracteres) y una unidad.")
            else:
                try:
                    with st.spinner("Apu está trabajando (LLM + catálogo)... puede tardar unos segundos."):
                        resp = apu_headless_generar(
                            concepto_apu.strip(),
                            unidad_apu.strip(),
                            alcance=alcance_apu,
                            clave_concepto=clave_apu.strip() or None,
                            sesion_id=st.session_state.get("sesion_apu_id")
                            or f"presup-{st.session_state.get('archivo_nombre') or 'sesion'}",
                        )
                except ApuHeadlessError as exc:
                    st.error(f"No se pudo ejecutar Apu: {exc}")
                else:
                    if not resp.get("ok"):
                        st.error(f"Apu no pudo generar el borrador: {apu_headless_error(resp)}")
                    else:
                        data = resp.get("data") or {}
                        codigo = data.get("borrador_codigo")
                        _apu_invalidar_cache(codigo)
                        _apu_guardar_registro(
                            tok,
                            borrador_codigo=codigo,
                            clave_concepto=data.get("clave_concepto"),
                            estado=data.get("estado") or "borrador_ia",
                        )
                        st.success(
                            f"Borrador `{codigo}` generado · clave provisional "
                            f"`{data.get('clave_concepto', '')}` · estado `{data.get('estado', '')}`."
                        )

    if not codigo:
        return

    forzar_recarga = st.button("🔄 Recargar borrador desde PU_LAB", key=f"apu_reload_{tok}_{codigo}")
    try:
        resp_o = _apu_obtener_cached(codigo, forzar=forzar_recarga)
    except ApuHeadlessError as exc:
        st.error(f"No se pudo consultar el borrador: {exc}")
        return
    if not resp_o.get("ok"):
        st.error(f"No se pudo obtener el borrador: {apu_headless_error(resp_o)}")
        return

    datos = resp_o.get("data") or {}
    payload = datos.get("payload") or {}
    estado = datos.get("estado") or reg.get("estado") or ""
    _apu_guardar_registro(tok, estado=estado, clave_concepto=datos.get("clave_concepto"))

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Borrador", datos.get("borrador_codigo") or codigo)
    m2.metric("Estado", estado or "—")
    m3.metric("Clave", datos.get("clave_concepto") or "—")
    m4.metric("Confianza", f"{float(datos.get('confianza_global') or 0):.2f}")

    alertas = payload.get("alertas") or datos.get("alertas") or []
    supuestos = payload.get("supuestos") or datos.get("supuestos") or []
    if alertas:
        st.warning("Alertas de Apu:\n- " + "\n- ".join(str(a) for a in alertas))
    if supuestos:
        with st.expander("Supuestos de Apu"):
            for s in supuestos:
                st.write(f"- {s}")

    pendientes = datos.get("pendientes") or []
    if pendientes:
        with st.expander(f"Insumos pendientes ({len(pendientes)})"):
            st.dataframe(pd.DataFrame(pendientes), width="stretch", hide_index=True)

    componentes = payload.get("componentes") or []
    advertencias = resp_o.get("advertencias") or []
    if advertencias:
        st.info("Advertencias: " + " | ".join(str(a) for a in advertencias))

    actor = st.text_input("Actor (bitácora de revisión)", value="USUARIO",
                          key=f"apu_actor_{tok}")
    seq = int(st.session_state.get(f"apu_seq_{tok}_{codigo}", 0))

    st.subheader("Componentes de la matriz")
    if componentes:
        df_comp = _df_componentes_apu(componentes)
        df_edit = st.data_editor(
            df_comp,
            width="stretch",
            height=280,
            num_rows="dynamic",
            key=f"apu_comp_edit_{tok}_{codigo}_{seq}",
            column_config={
                "tipo": st.column_config.SelectboxColumn(options=_TIPOS_COMP_APU),
                "modo_cantidad": st.column_config.SelectboxColumn(options=["cantidad", "rendimiento"]),
                "cantidad": st.column_config.NumberColumn(format="%.4f", min_value=0.0),
                "rendimiento": st.column_config.NumberColumn(format="%.4f", min_value=0.0),
                "factor_desperdicio": st.column_config.NumberColumn(format="%.4f", min_value=0.0),
                "confianza": st.column_config.NumberColumn(format="%.2f", min_value=0.0, max_value=1.0),
            },
        )
        if st.button("💾 Guardar componentes", key=f"apu_save_{tok}"):
            nuevos = _componentes_desde_df(df_edit, componentes)
            try:
                resp_e = apu_headless_editar(codigo, nuevos, actor=actor)
            except ApuHeadlessError as exc:
                st.error(f"No se pudo guardar: {exc}")
            else:
                if not resp_e.get("ok"):
                    st.error(f"Apu rechazó los cambios: {apu_headless_error(resp_e)}")
                else:
                    _apu_invalidar_cache(codigo)
                    st.session_state[f"apu_seq_{tok}_{codigo}"] = seq + 1
                    st.success("Componentes guardados en el borrador (con diff registrado).")
                    st.rerun()
    else:
        st.info("El borrador no trae componentes todavía. Puedes capturarlos manualmente o regenerar.")

    with st.expander("🔎 Normalizar insumo contra el catálogo (sin precios)"):
        n1, n2 = st.columns([3, 1])
        with n1:
            texto_norm = st.text_input("Texto del insumo", key=f"apu_norm_txt_{tok}_{codigo}")
        with n2:
            tipo_norm = st.selectbox(
                "Tipo (opcional)",
                options=["", "material", "mano_obra", "equipo", "herramienta", "auxiliar"],
                format_func=lambda x: x or "(todos)",
                key=f"apu_norm_tipo_{tok}_{codigo}",
            )
        if st.button("Buscar candidatos", key=f"apu_norm_btn_{tok}_{codigo}"):
            if not texto_norm.strip():
                st.warning("Escribe el texto del insumo.")
            else:
                try:
                    resp_n = apu_headless_normalizar(
                        texto_norm.strip(), tipo=tipo_norm or None, limite=8)
                except ApuHeadlessError as exc:
                    st.error(str(exc))
                else:
                    if resp_n.get("ok"):
                        st.session_state[f"apu_norm_cands_{tok}_{codigo}"] = (
                            resp_n.get("data") or {}).get("candidatos") or []
                    else:
                        st.error(apu_headless_error(resp_n))
        cands = st.session_state.get(f"apu_norm_cands_{tok}_{codigo}") or []
        if cands:
            df_c = pd.DataFrame(cands)
            cols = [c for c in ("clave", "descripcion", "tipo", "unidad", "fuente", "coincidencia") if c in df_c.columns]
            st.dataframe(df_c[cols] if cols else df_c, width="stretch", hide_index=True)
            st.caption("Copia la clave elegida a la tabla de componentes y pulsa Guardar componentes.")

    with st.expander("➕ Crear insumo faltante (cola pendiente)"):
        f1, f2, f3 = st.columns([3, 1, 1])
        with f1:
            desc_f = st.text_input("Descripción del insumo", key=f"apu_ins_desc_{tok}_{codigo}")
        with f2:
            uni_f = st.text_input("Unidad", value="pza", key=f"apu_ins_uni_{tok}_{codigo}")
        with f3:
            tipo_f = st.selectbox("Tipo", _TIPOS_COMP_APU, key=f"apu_ins_tipo_{tok}_{codigo}")
        just_f = st.text_input("Justificación", key=f"apu_ins_just_{tok}_{codigo}")
        if st.button("Crear insumo pendiente", key=f"apu_ins_btn_{tok}_{codigo}"):
            if not desc_f.strip() or not uni_f.strip():
                st.warning("Descripción y unidad son obligatorias.")
            else:
                try:
                    resp_f = apu_headless_crear_insumo(
                        desc_f.strip(), uni_f.strip(), tipo=tipo_f,
                        borrador_codigo=codigo, justificacion=just_f.strip() or None,
                        actor=actor)
                except ApuHeadlessError as exc:
                    st.error(str(exc))
                else:
                    if resp_f.get("ok"):
                        _apu_invalidar_cache(codigo)
                        id_temp = (resp_f.get("data") or {}).get("id_temporal")
                        st.session_state[f"apu_ins_temp_{tok}_{codigo}"] = id_temp
                        st.success(f"Insumo pendiente creado: `{id_temp}`. Úsalo en la tabla de componentes con clave vacía.")
                    else:
                        st.error(apu_headless_error(resp_f))
        id_temp_guardado = st.session_state.get(f"apu_ins_temp_{tok}_{codigo}")
        if id_temp_guardado:
            st.caption(f"Último id_temporal creado: `{id_temp_guardado}`")

    st.subheader("Validación y decisión")
    v1, v2 = st.columns(2)
    with v1:
        if st.button("🧪 Validar borrador", key=f"apu_val_btn_{tok}"):
            try:
                resp_v = apu_headless_validar(codigo)
            except ApuHeadlessError as exc:
                st.error(str(exc))
            else:
                if not resp_v.get("ok"):
                    st.error(apu_headless_error(resp_v))
                else:
                    st.session_state[f"apu_val_{tok}_{codigo}"] = resp_v.get("data") or {}
    with v2:
        if st.button("📥 Exportar Excel", key=f"apu_xls_btn_{tok}"):
            try:
                resp_x = apu_headless_exportar(codigo)
            except ApuHeadlessError as exc:
                st.error(str(exc))
            else:
                if resp_x.get("ok"):
                    st.success(f"Excel exportado: `{(resp_x.get('data') or {}).get('archivo', '')}`")
                else:
                    st.error(apu_headless_error(resp_x))
    val_data = st.session_state.get(f"apu_val_{tok}_{codigo}")
    if val_data:
        if val_data.get("valido"):
            st.success("Apu: validación sin bloqueos.")
        else:
            st.error("Apu: el borrador tiene bloqueos.")
        for b in val_data.get("bloqueos") or []:
            st.write(f"- Bloqueo: {b}")
        for a in val_data.get("advertencias") or []:
            st.write(f"- Advertencia: {a}")
        pre = val_data.get("pre_promocion") or {}
        if pre:
            st.caption(
                f"Pre-promoción: puede_promover={pre.get('puede_promover')} · "
                f"errores={len(pre.get('errores') or [])} · "
                f"advertencias={len(pre.get('advertencias') or [])}"
            )
            for e in pre.get("errores") or []:
                st.write(f"- Pre-promoción: {e}")

    ap1, ap2 = st.columns(2)
    with ap1:
        revisado_por = st.text_input("Revisado por", value="USUARIO", key=f"apu_rev_{tok}")
        aprobado_por = st.text_input("Aprobado por", value="USUARIO", key=f"apu_apr_{tok}")
        if st.button("✅ Aprobar borrador", type="primary", key=f"apu_aprobar_{tok}"):
            try:
                resp_a = apu_headless_aprobar(
                    codigo, revisado_por=revisado_por.strip() or "USUARIO",
                    aprobado_por=aprobado_por.strip() or "USUARIO")
            except ApuHeadlessError as exc:
                st.error(str(exc))
            else:
                if resp_a.get("ok"):
                    _apu_invalidar_cache(codigo)
                    _apu_guardar_registro(tok, estado=(resp_a.get("data") or {}).get("estado") or "aprobado")
                    st.success("Borrador aprobado en PU_LAB.")
                    st.rerun()
                else:
                    st.error(f"No se pudo aprobar: {apu_headless_error(resp_a)}")
    with ap2:
        motivo_rech = st.text_input("Motivo de rechazo", value="", key=f"apu_motivo_{tok}")
        if st.button("🚫 Rechazar borrador", key=f"apu_rechazar_{tok}"):
            try:
                resp_r = apu_headless_rechazar(codigo, motivo=motivo_rech.strip(), actor=actor)
            except ApuHeadlessError as exc:
                st.error(str(exc))
            else:
                if resp_r.get("ok"):
                    _apu_invalidar_cache(codigo)
                    _apu_guardar_registro(tok, estado="rechazado")
                    st.warning("Borrador rechazado.")
                    st.rerun()
                else:
                    st.error(apu_headless_error(resp_r))

    st.divider()
    st.caption(
        "📤 La promoción a `costos_canonico.db` no se ejecuta desde Presupuestos. "
        "Este contrato v1.0 exige `--confirmar` y escribe directo a producción; "
        "la salida controlada a staging SQL y la importación por Costeo quedan "
        "para la siguiente fase."
    )
    st.button("📤 Promover a staging SQL (pendiente de contrato staging)",
              disabled=True, key=f"apu_promover_{tok}")


tab_rev, tab_pres, tab_apu, tab_hojas, tab_val, tab_exp = st.tabs([
    "📋 Revisión", "💰 Presupuesto", "🧾 APU", "📚 Hojas del libro",
    "✅ Validación", "📤 Exportar",
])

# ---------------------------------------------------------------------------
# TAB 1 — Revisión / correcciones
# ---------------------------------------------------------------------------
with tab_rev:
    st.subheader("Corrige aquí. Cada cambio se refleja al actualizar la vista.")
    df_rev = tabla_revision(resultados, tokens, apus=apus, proyecto=proyecto,
                            usar_pu_oficial=usar_pu_oficial)

    # --- B-16: cola con progreso (pendientes vs resueltos) ---
    total_rev = len(df_rev)
    pendientes_n = int(df_rev["estado"].isin(ESTADOS_PENDIENTES).sum())
    resueltos_n = int(total_rev - pendientes_n)
    sin_precio_n = int((df_rev["pu_efectivo"].fillna(0) <= 0).sum())

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("⏳ Pendientes", pendientes_n)
    k2.metric("✅ Resueltos", resueltos_n)
    k3.metric("📋 Total", total_rev)
    k4.metric("💲 Sin precio ($0)", sin_precio_n)

    segmento = st.radio(
        "Cola de revisión",
        ["⏳ Pendientes", "✅ Resueltos", "📋 Todos"],
        index=0, horizontal=True,
        key="segmento_revision", label_visibility="collapsed",
        help="Pendientes = dudosos y sin coincidencia. Al aceptar, la fila pasa a Resueltos.",
    )
    clave_segmento = {"⏳ Pendientes": "pend", "✅ Resueltos": "res",
                      "📋 Todos": "todos"}[segmento]
    if segmento == "⏳ Pendientes":
        df_seg = df_rev[df_rev["estado"].isin(ESTADOS_PENDIENTES)]
    elif segmento == "✅ Resueltos":
        df_seg = df_rev[~df_rev["estado"].isin(ESTADOS_PENDIENTES)]
    else:
        df_seg = df_rev

    if pendientes_n == 0 and segmento == "⏳ Pendientes":
        st.success("🎉 No quedan conceptos pendientes. Revisa **Resueltos** o "
                   "genera la vista y exporta.")

    f1, f2, f3 = st.columns([2, 2, 2])
    with f1:
        filtro_texto = st.text_input("Buscar", placeholder="id, concepto, clave...",
                                     key="filtro_texto")
    with f2:
        filtro_estado = st.multiselect("Estado", list(ESTADOS), default=[],
                                       format_func=lambda e: ETIQUETAS_ESTADO.get(e, e))
    with f3:
        partidas = sorted(df_seg["partida"].unique().tolist())
        filtro_partida = st.multiselect("Partida", partidas, default=[])

    df_filtrado = df_seg.copy()
    if filtro_texto:
        q = filtro_texto.strip().lower()
        mask = (
            df_filtrado["id"].astype(str).str.lower().str.contains(q, na=False)
            | df_filtrado["concepto"].astype(str).str.lower().str.contains(q, na=False)
            | df_filtrado["clave"].astype(str).str.lower().str.contains(q, na=False)
            | df_filtrado["descripcion"].astype(str).str.lower().str.contains(q, na=False)
        )
        df_filtrado = df_filtrado[mask]
    if filtro_estado:
        df_filtrado = df_filtrado[df_filtrado["estado"].isin(filtro_estado)]
    if filtro_partida:
        df_filtrado = df_filtrado[df_filtrado["partida"].isin(filtro_partida)]

    firma_editor = hashlib.md5(
        "|".join(map(str, df_filtrado.index)).encode("utf-8")).hexdigest()[:8]
    st.caption(
        f"{len(df_filtrado)} de {len(df_seg)} conceptos en «{segmento}» "
        f"({total_rev} en total). "
        "Edita **Estado**, **Cantidad**, **Descripción** o **PU manual**; "
        "deja el PU manual vacío para usar catálogo/APU."
    )

    df_editado = st.data_editor(
        df_filtrado,
        width="stretch",
        height=440,
        num_rows="fixed",
        key=f"editor_revision_{clave_segmento}_{firma_editor}",
        disabled=SOLO_LECTURA,
        column_config={
            "estado": st.column_config.SelectboxColumn(
                "Estado", options=list(ESTADOS), required=True,
                help="confirmado = confiable | dudoso = revisar | "
                     "sin_match = PU 0 | manual = concepto capturado"),
            "cantidad": st.column_config.NumberColumn("Cantidad", min_value=0.0,
                                                      format="%.2f"),
            "descripcion": st.column_config.TextColumn("Descripción (editable)",
                                                       width="large"),
            "pu_sugerido": st.column_config.NumberColumn("PU catálogo",
                                                          format="$%.2f"),
            "pu_manual": st.column_config.NumberColumn("PU manual",
                                                        min_value=0.0,
                                                        format="$%.2f"),
            "pu_efectivo": st.column_config.NumberColumn("PU efectivo",
                                                          format="$%.2f"),
            "importe": st.column_config.NumberColumn("Importe", format="$%.2f"),
            "score": st.column_config.ProgressColumn("Score", min_value=0,
                                                      max_value=100,
                                                      format="%.0f"),
        },
    )

    corr_nuevo, hubo = fusionar_edicion(resultados_base, correcciones, tokens, df_editado)
    if hubo:
        st.session_state["correcciones"] = corr_nuevo
        st.toast("Corrección guardada. Actualiza la vista para verla en el libro.")
        st.rerun()

    st.divider()
    st.subheader("🔎 Detalle del concepto")

    if not len(df_filtrado):
        st.info("No hay conceptos en esta vista. Cambia el segmento o el filtro.")
    else:
        opciones = list(df_filtrado.index)
        tok_sel = st.selectbox(
            "Concepto para revisar",
            opciones,
            format_func=lambda t: (f"{df_rev.loc[t, 'id']} · "
                                   f"{str(df_rev.loc[t, 'concepto'])[:70]}"),
            key="concepto_sel",
        )
        res_sel = next((r for r in resultados if r.get("_token") == tok_sel), None)
        if res_sel is not None:
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Estado", ETIQUETAS_ESTADO.get(res_sel.get("estado", ""),
                                                     res_sel.get("estado", "")))
            c2.metric("Score", f"{float(res_sel.get('score') or 0):.0f}")
            c3.metric("PU efectivo", f"${df_rev.loc[tok_sel, 'pu_efectivo']:,.2f}")
            c4.metric("Importe", f"${df_rev.loc[tok_sel, 'importe']:,.2f}")

            st.markdown(f"**Entrada:** {res_sel.get('concepto_entrada', '')}  \n"
                        f"**Sugerido:** {res_sel.get('descripcion_sugerida', '')}  \n"
                        f"**Clave:** `{res_sel.get('clave_sugerida', '')}` · "
                        f"**Método:** {res_sel.get('metodo', '')}")
            if res_sel.get("clave_ia"):
                _conf_ia = float(res_sel.get("confianza_ia") or 0)
                _aplicada = res_sel.get("estado") == "confirmado_ia"
                _etq_ia = "aplicada al presupuesto" if _aplicada else "solo propuesta (sin aplicar)"
                st.caption(
                    f"🤖 IA ({_etq_ia}): clave `{res_sel.get('clave_ia')}` · "
                    f"confianza {_conf_ia:.2f} · {res_sel.get('motivo_ia', '')}")
                _alts_ia = res_sel.get("alternativas_ia") or []
                if _alts_ia:
                    st.caption(
                        "Alternativas IA: " + "; ".join(
                            f"`{a.get('clave', '')}`"
                            + (f" — {a.get('motivo')}" if a.get("motivo") else "")
                            for a in _alts_ia if isinstance(a, dict)))
                _ajs_ia = res_sel.get("ajustes_ia") or []
                if _ajs_ia:
                    st.caption("Ajustes sugeridos por IA: " + " · ".join(
                        str(a) for a in _ajs_ia))
            if res_sel.get("aviso"):
                st.warning(res_sel["aviso"])

            if st.button("🧾 Abrir APU de este concepto", key=f"abrir_apu_{tok_sel}",
                         help="Abre el desglose del APU y el PU local en una ventana "
                              "para verlo y guardarlo."):
                dialogo_apu(
                    tok_sel,
                    pu_ef=_num(df_rev.loc[tok_sel, "pu_efectivo"]),
                    importe_ef=_num(df_rev.loc[tok_sel, "importe"]),
                )

            _pu_sel = _num(df_rev.loc[tok_sel, "pu_efectivo"])
            if st.button(
                "🧩 Completar con Apu",
                key=f"completar_apu_{tok_sel}",
                type="primary" if _pu_sel <= 0 else "secondary",
                help="Genera un borrador de APU con el agente Apu de PU_LAB "
                     "(CLI local, sin precios en la respuesta) para revisarlo, "
                     "validarlo y aprobarlo.",
            ):
                dialogo_completar_con_apu(tok_sel)
            _reg_apu = _apu_registro(tok_sel)
            if _reg_apu.get("borrador_codigo"):
                st.caption(
                    f"🧩 Borrador Apu: `{_reg_apu.get('borrador_codigo')}` · "
                    f"clave `{_reg_apu.get('clave_concepto') or '—'}` · "
                    f"estado **{_reg_apu.get('estado') or '—'}**"
                )

            with st.expander("🔗 Guardar este texto como alias local"):
                st.caption(
                    "La próxima vez que aparezca el **mismo texto y unidad** se "
                    "usará esta clave, sin fuzzy ni IA. Se guarda en "
                    "`datos_locales/aliases.json`; el catálogo **no** se modifica."
                )
                al1, al2 = st.columns([2, 1])
                with al1:
                    alias_clave = st.text_input(
                        "Clave destino (catálogo o LOCAL-xxxx)",
                        value=res_sel.get("clave_sugerida", ""),
                        key=f"alias_clave_{tok_sel}",
                    )
                with al2:
                    alias_motivo = st.text_input(
                        "Motivo (opcional)", key=f"alias_motivo_{tok_sel}")
                if st.button("Guardar alias", key=f"alias_btn_{tok_sel}"):
                    if not alias_clave.strip():
                        st.warning("Escribe una clave destino.")
                    else:
                        _, cambio = guardar_alias(
                            res_sel.get("concepto_entrada", ""),
                            res_sel.get("unidad_entrada", ""),
                            alias_clave.strip(),
                            descripcion=res_sel.get("descripcion_sugerida", ""),
                            motivo=alias_motivo,
                            presupuesto=st.session_state.get("archivo_nombre", ""),
                            proyecto=proyecto.get("nombre", ""),
                        )
                        st.toast("Alias guardado. Se aplicará en la próxima "
                                 "comparación." if cambio else
                                 "El alias ya existía con esos mismos datos.")

            candidatos = res_sel.get("candidatos") or []
            if candidatos:
                df_cand = pd.DataFrame(candidatos)
                st.dataframe(df_cand, width="stretch", hide_index=True,
                             column_config={
                                 "score": st.column_config.ProgressColumn(
                                     "Score", min_value=0, max_value=100,
                                     format="%.0f"),
                                 "precio_unitario": st.column_config.NumberColumn(
                                     "PU", format="$%.2f"),
                                 "dimensiones": st.column_config.TextColumn(
                                     "Dimensiones",
                                     help="iguales = la medida coincide "
                                          "numéricamente (aunque cambie m/cm/mm); "
                                          "distintas = es otra medida"),
                             })
                etiquetas = {
                    c["clave"]: f"{c['clave']} · {c.get('score', 0):.0f} · "
                                f"{str(c.get('descripcion', ''))[:60]}"
                                + (" ⚠ dimensión distinta"
                                   if c.get("dimensiones") == "distintas" else "")
                    for c in candidatos
                }
                cand_sel = st.radio(
                    "Candidato a aplicar",
                    options=list(etiquetas.keys()),
                    format_func=lambda k: etiquetas[k],
                    index=None,
                    horizontal=False,
                    key=f"cand_{tok_sel}",
                )
                if st.button("✅ Aplicar candidato", key=f"btn_cand_{tok_sel}",
                             disabled=cand_sel is None):
                    _set_correccion(tok_sel, clave=cand_sel, estado="confirmado",
                                    pu_manual=None, descripcion=None)
                    st.rerun()
            else:
                st.info("Sin candidatos automáticos. Puedes capturar una clave "
                        "del catálogo o crear un concepto manual.")

            act1, act2, act3, act4 = st.columns(4)
            with act1:
                if st.button("👍 Marcar confiable", key=f"ok_{tok_sel}",
                             width="stretch"):
                    _set_correccion(tok_sel, estado="confirmado")
                    st.rerun()
            with act2:
                if st.button("❌ Quitar match", key=f"quitar_{tok_sel}",
                             width="stretch",
                             help="Deja el concepto en $0 para capturarlo a mano."):
                    _set_correccion(tok_sel, clave="", pu_manual=None,
                                    estado="sin_match")
                    st.rerun()
            with act3:
                if st.button("💰 Quitar PU manual", key=f"nopu_{tok_sel}",
                             width="stretch"):
                    _set_correccion(tok_sel, pu_manual=None)
                    st.rerun()
            with act4:
                if st.button("↩️ Restaurar automático", key=f"reset_{tok_sel}",
                             width="stretch",
                             help="Borra todas las correcciones de este concepto."):
                    corr = dict(st.session_state.get("correcciones") or {})
                    corr.pop(tok_sel, None)
                    st.session_state["correcciones"] = corr
                    st.rerun()

            if res_sel.get("estado") not in ESTADOS_PENDIENTES:
                if st.button("⏳ Volver a pendientes", key=f"pend_{tok_sel}",
                             help="Regresa esta fila a Pendientes para revisarla otra vez."):
                    _set_correccion(tok_sel, estado="dudoso")
                    st.rerun()

            st.markdown("---")
            col_clave, col_pu = st.columns(2)
            with col_clave:
                clave_manual = st.text_input(
                    "Clave del catálogo (captura manual)",
                    value=res_sel.get("clave_sugerida", ""),
                    key=f"clave_manual_{tok_sel}",
                )
                if st.button("Aplicar clave manual", key=f"btn_clave_{tok_sel}"):
                    _set_correccion(tok_sel, clave=clave_manual.strip() or "",
                                    estado="confirmado", pu_manual=None,
                                    descripcion=None)
                    st.rerun()
            with col_pu:
                pu_manual_val = st.number_input(
                    "PU manual ($)",
                    min_value=0.0,
                    value=_num(df_rev.loc[tok_sel, "pu_manual"]),
                    step=1.0, format="%.2f",
                    key=f"pu_manual_{tok_sel}",
                )
                if st.button("Aplicar PU manual", key=f"btn_pu_{tok_sel}"):
                    _set_correccion(tok_sel, pu_manual=float(pu_manual_val))
                    st.rerun()

            with st.expander("➕ Capturar como concepto manual (sin catálogo)"):
                mc1, mc2, mc3 = st.columns([3, 1, 1])
                with mc1:
                    desc_manual = st.text_input(
                        "Descripción del concepto",
                        value=res_sel.get("concepto_entrada", ""),
                        key=f"desc_manual_{tok_sel}")
                with mc2:
                    uni_manual = st.text_input(
                        "Unidad",
                        value=res_sel.get("unidad_entrada", ""),
                        key=f"uni_manual_{tok_sel}")
                with mc3:
                    pu_mc = st.number_input(
                        "PU ($)", min_value=0.0,
                        value=_num(df_rev.loc[tok_sel, "pu_efectivo"]),
                        step=1.0, format="%.2f", key=f"pu_mc_{tok_sel}")
                if st.button("Guardar concepto manual", key=f"btn_mc_{tok_sel}"):
                    desc_txt = desc_manual.strip()
                    uni_txt = uni_manual.strip()
                    _, clave_local = guardar_concepto_local(
                        desc_txt, uni_txt, float(pu_mc),
                        origen="humano",
                        presupuesto=st.session_state.get("archivo_nombre", ""),
                        proyecto=proyecto.get("nombre", ""),
                    )
                    if clave_local:
                        guardar_alias(
                            res_sel.get("concepto_entrada", ""),
                            res_sel.get("unidad_entrada", ""),
                            clave_local,
                            descripcion=desc_txt,
                            presupuesto=st.session_state.get("archivo_nombre", ""),
                            proyecto=proyecto.get("nombre", ""),
                            motivo="concepto local reutilizable",
                        )
                    _set_correccion(
                        tok_sel,
                        clave=clave_local or "",
                        estado="manual",
                        descripcion=desc_txt,
                        unidad=uni_txt,
                        pu_manual=float(pu_mc),
                    )
                    st.toast(f"Concepto local {clave_local} guardado y reutilizable.")
                    st.rerun()

    st.divider()
    al_store = cargar_aliases()
    al_idx = indice_aliases(al_store)
    co_store = cargar_conceptos()
    co_idx = indice_conceptos(co_store)
    pr_store = cargar_precios()
    pr_idx = indice_precios(pr_store)
    with st.expander(
        f"🔗 Aprendizaje local · {len(al_idx)} aliases · "
        f"{len(co_idx)} conceptos locales · {len(pr_idx)} precios",
        expanded=False,
    ):
        st.caption(
            "Se guarda en `datos_locales/` de este repo. **Nunca** se escribe "
            "al catálogo canónico de costeo."
        )
        if al_idx:
            st.markdown("**Aliases: texto + unidad → clave**")
            df_al = pd.DataFrame([
                {"Texto": r.get("texto", ""), "Unidad": r.get("unidad", ""),
                 "Clave": r.get("clave", ""), "Origen": r.get("origen", ""),
                 "Actualizado": r.get("actualizado", "")}
                for r in al_idx.values()
            ])
            st.dataframe(df_al, width="stretch", hide_index=True,
                         height=180)
            sel_al = st.selectbox(
                "Alias a eliminar", options=list(al_idx.keys()),
                format_func=lambda k: (f"{str(al_idx[k].get('texto', ''))[:40]} "
                                       f"({al_idx[k].get('unidad', '')}) → "
                                       f"{al_idx[k].get('clave', '')}"),
                key="alias_del_sel")
            if st.button("🗑️ Eliminar alias", key="alias_del_btn"):
                reg = al_idx.get(sel_al) or {}
                _, ok = quitar_alias(reg.get("texto", ""), reg.get("unidad", ""))
                if ok:
                    st.rerun()
        else:
            st.caption("Sin aliases guardados.")

        if co_idx:
            st.markdown("**Conceptos locales (`LOCAL-xxxx`)**")
            df_co = pd.DataFrame([
                {"Clave": r.get("clave", ""), "Descripción": r.get("descripcion", ""),
                 "Unidad": r.get("unidad", ""), "PU": r.get("pu", 0),
                 "Actualizado": r.get("actualizado", "")}
                for r in co_idx.values()
            ])
            st.dataframe(df_co, width="stretch", hide_index=True,
                         height=180)
            sel_co = st.selectbox(
                "Concepto local a eliminar", options=list(co_idx.keys()),
                format_func=lambda k: (f"{k} · "
                                       f"{str(co_idx[k].get('descripcion', ''))[:50]}"),
                key="co_del_sel")
            if st.button("🗑️ Eliminar concepto local", key="co_del_btn"):
                _, ok = quitar_concepto_local(sel_co)
                for reg in list(al_idx.values()):
                    if str(reg.get("clave", "")) == sel_co:
                        quitar_alias(reg.get("texto", ""), reg.get("unidad", ""))
                if ok:
                    st.rerun()
        else:
            st.caption("Sin conceptos locales.")

        if pr_idx:
            st.markdown("**Precios locales (con vigencia)**")
            df_pr = pd.DataFrame([
                {"Clave": r.get("clave", ""), "PU": r.get("pu", 0),
                 "Desde": r.get("desde", ""), "Hasta": r.get("hasta", ""),
                 "Motivo": r.get("motivo", "")}
                for r in pr_idx.values()
            ])
            st.dataframe(df_pr, width="stretch", hide_index=True,
                         height=180)
            sel_pr = st.selectbox(
                "Precio local a eliminar", options=list(pr_idx.keys()),
                format_func=lambda k: (f"{k} · ${float(pr_idx[k].get('pu', 0)):,.2f}"),
                key="pr_del_sel")
            if st.button("🗑️ Eliminar precio local", key="pr_del_btn"):
                _, ok = quitar_precio(sel_pr)
                if ok:
                    st.rerun()
        else:
            st.caption("Sin precios locales.")

# ---------------------------------------------------------------------------
# TAB 2 — Presupuesto (vista calculada)
# ---------------------------------------------------------------------------
with tab_pres:
    st.subheader("Vista previa calculada de la hoja Presupuesto")
    st.caption(
        "Cada PU integra Costo Directo + Indirectos + Financiamiento + Utilidad; "
        "el Presupuesto suma los importes y aplica IVA una sola vez. "
        "La hoja literal generada está en **Hojas del libro**."
    )

    df_pres, totales = df_pres_global, totales_global

    def _money(v):
        return f"${v:,.2f}"

    k1, k2, k3 = st.columns(3)
    k1.metric("Subtotal (sin IVA)", _money(totales["sin_iva"]))
    k2.metric("IVA", _money(totales["iva"]))
    k3.metric("Gran total (IVA incl.)", _money(totales["gran_total"]))

    if totales["outliers"]:
        st.warning(f"⚠️ {totales['outliers']} concepto(s) marcados como outlier "
                   "(PU anómalo). Se cotizan en $0 salvo que captures un PU manual.")
    if totales["sin_precio"]:
        st.info(f"ℹ️ {totales['sin_precio']} concepto(s) en $0. Revísalos en la "
                "pestaña **Revisión**.")

    st.dataframe(
        df_pres, width="stretch", height=520, hide_index=True,
        column_config={
            "Cantidad": st.column_config.NumberColumn(format="%.2f"),
            "PU": st.column_config.NumberColumn(format="$%.2f"),
            "Importe": st.column_config.NumberColumn(format="$%.2f"),
        },
    )

    # --- B-19: ajustar el PU de TODOS los conceptos (no solo los resueltos) ---
    st.divider()
    st.subheader("💲 Ajustar PU de todos los conceptos")
    st.caption(
        "Edita el **PU local** de cualquier concepto, esté pendiente o resuelto. "
        "Vacío = usar el PU de catálogo/APU. El catálogo oficial **no** se modifica."
    )
    cols_pu = ["id", "concepto", "unidad", "clave",
               "pu_sugerido", "pu_manual", "pu_efectivo"]
    df_pu = df_rev[cols_pu].copy()
    # Key estable por índice (no por valores editados) para no perder scroll/foco (B-34)
    firma_pu = hashlib.md5(
        "|".join(map(str, df_pu.index)).encode("utf-8")).hexdigest()[:8]
    df_pu_edit = st.data_editor(
        df_pu,
        width="stretch",
        height=420,
        num_rows="fixed",
        key=f"editor_pu_todos_{firma_pu}",
        disabled=["id", "concepto", "unidad", "clave", "pu_sugerido", "pu_efectivo"],
        column_config={
            "id": st.column_config.TextColumn("Id", width="small"),
            "concepto": st.column_config.TextColumn("Concepto", width="large"),
            "unidad": st.column_config.TextColumn("Unidad", width="small"),
            "clave": st.column_config.TextColumn("Clave", width="small"),
            "pu_sugerido": st.column_config.NumberColumn("PU catálogo",
                                                         format="$%.2f"),
            "pu_manual": st.column_config.NumberColumn(
                "PU local (editable)", min_value=0.0, format="$%.2f",
                help="Déjalo vacío para volver al PU de catálogo/APU."),
            "pu_efectivo": st.column_config.NumberColumn("PU efectivo",
                                                         format="$%.2f"),
        },
    )
    corr_pu, hubo_pu = fusionar_pu(correcciones, tokens, df_pu_edit)
    if hubo_pu:
        st.session_state["correcciones"] = corr_pu
        st.toast("PU actualizado. Actualiza la vista para verlo en el libro.")
        st.rerun()

# ---------------------------------------------------------------------------
# TAB 3 — APU (desglose editable)
# ---------------------------------------------------------------------------
with tab_apu:
    st.subheader("Desglose del APU (editable antes de exportar)")
    if not apus:
        st.info("Ningún concepto tiene desglose de APU disponible.")
    else:
        tok_apu = st.selectbox(
            "Concepto con APU",
            options=list(apus.keys()),
            format_func=lambda t: (
                f"{next((r.get('id_entrada') for r in resultados if r.get('_token') == t), t)}"
                f" · {next((r.get('clave_sugerida') for r in resultados if r.get('_token') == t), '')}"
            ),
            key="apu_sel",
        )
        apu = apus[tok_apu]
        pu_of = float(apu.get("pu_oficial") or 0)
        pu_calc = float(tabla_desglose(apu, proyecto)["Importe"].sum() or 0)
        # El PU recalculado de la hoja incluye indirectos y utilidad.
        from src.workbench import calcular_pu_apu
        pu_venta = calcular_pu_apu(apu, proyecto)
        a1, a2, a3, a4 = st.columns(4)
        a1.metric("PU oficial", f"${pu_of:,.2f}")
        a2.metric("Costo directo", f"${pu_calc:,.2f}")
        a3.metric("PU recalculado", f"${pu_venta:,.2f}")
        if pu_of:
            a4.metric("Dif. %", f"{(pu_venta - pu_of) / pu_of:+.1%}")
        st.caption(f"Fuente del desglose: **{apu.get('fuente', '?')}** · "
                   f"Origen del precio: **{apu.get('origen_precio', '?')}**")

        df_apu = tabla_desglose(apu, proyecto)
        df_apu_edit = st.data_editor(
            df_apu,
            width="stretch",
            height=380,
            num_rows="fixed",
            key=f"apu_editor_{tok_apu}",
            disabled=["#", "Tipo", "Clave", "Descripción", "Unidad", "Importe",
                      "Origen"],
            column_config={
                "Cantidad": st.column_config.NumberColumn(format="%.4f",
                                                          min_value=0.0),
                "Costo unit.": st.column_config.NumberColumn(format="$%.2f",
                                                             min_value=0.0),
                "Importe": st.column_config.NumberColumn(format="$%.2f"),
            },
        )

        # Volcar ediciones comparando contra el APU ORIGINAL (sin overrides),
        # así revertir un valor al original limpia el override (B-34).
        lineas_actuales = dict((correcciones.get(tok_apu) or {}).get("lineas") or {})
        apu_orig_tab = apus_originales.get(tok_apu) or apu
        lineas_nuevas = _lineas_desde_editor(df_apu_edit, apu_orig_tab, lineas_actuales)

        if lineas_nuevas != lineas_actuales:
            corr = dict(correcciones)
            actual = dict(corr.get(tok_apu) or {})
            if lineas_nuevas:
                actual["lineas"] = lineas_nuevas
            else:
                actual.pop("lineas", None)
            if actual:
                corr[tok_apu] = actual
            else:
                corr.pop(tok_apu, None)
            st.session_state["correcciones"] = corr
            st.toast("Desglose actualizado. Actualiza la vista para verlo en el libro.")
            st.rerun()

        col_ap1, col_ap2 = st.columns(2)
        with col_ap1:
            if st.button("🏭 Restaurar desglose original", key=f"btn_rest_apu_{tok_apu}",
                         width="stretch"):
                corr = dict(correcciones)
                actual = dict(corr.get(tok_apu) or {})
                actual.pop("lineas", None)
                if actual:
                    corr[tok_apu] = actual
                else:
                    corr.pop(tok_apu, None)
                st.session_state["correcciones"] = corr
                st.rerun()
        with col_ap2:
            if st.button("👁️ Actualizar vista con este desglose",
                         key=f"btn_vista_apu_{tok_apu}", type="primary",
                         width="stretch"):
                actualizar_vista()
                st.rerun()

# ---------------------------------------------------------------------------
# TAB 4 — Hojas del libro (vista previa real)
# ---------------------------------------------------------------------------
with tab_hojas:
    st.subheader("Hojas del Excel tal como se exportarán")
    ruta_vista = st.session_state.get("vista_path")
    if not ruta_vista or not Path(ruta_vista).exists():
        st.info("Genera la vista previa con **Actualizar vista**.")
    else:
        st.caption("Vista textual del libro: las fórmulas se muestran como texto "
                   "y los valores calculados están en las pestañas Presupuesto y APU.")
        hojas = leer_hojas(ruta_vista)
        hoja_sel = st.selectbox("Hoja", list(hojas.keys()), key="hoja_sel")
        df_hoja = hojas[hoja_sel]
        if df_hoja.empty:
            st.info("Hoja vacía.")
        else:
            st.dataframe(df_hoja, width="stretch", height=540,
                         hide_index=True)
        with open(ruta_vista, "rb") as f:
            st.download_button(
                "📥 Descargar vista previa (.xlsx)",
                data=f,
                file_name=f"vista_previa_{st.session_state.get('archivo_nombre', 'presupuesto.xlsx')}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

# ---------------------------------------------------------------------------
# TAB 5 — Validación
# ---------------------------------------------------------------------------
with tab_val:
    st.subheader("Validación del libro")
    st.caption("Ejecuta el validador (src/validador.py) sobre la vista previa, "
               "sin recálculo de Excel, para detectar errores antes de exportar.")
    ruta_vista = st.session_state.get("vista_path")
    if not ruta_vista or not Path(ruta_vista).exists():
        st.info("Primero genera la vista previa.")
    else:
        if st.button("✅ Validar vista previa", type="primary"):
            try:
                from src.validador import validar_libro, formatear_reporte
                with st.spinner("Validando..."):
                    reporte = validar_libro(str(ruta_vista), recalcular=False)
                st.session_state["validacion"] = reporte
            except Exception as e:
                st.error(f"No se pudo validar: {e}")
        reporte = st.session_state.get("validacion")
        if reporte:
            if reporte.get("ok"):
                st.success("Sin errores.")
            else:
                st.error(f"{len(reporte.get('errores', []))} error(es) detectados.")
            from src.validador import formatear_reporte
            st.code(formatear_reporte(reporte), language=None)
        else:
            st.info("Aún no se ha ejecutado la validación de esta vista.")

# ---------------------------------------------------------------------------
# TAB 6 — Exportar
# ---------------------------------------------------------------------------
with tab_exp:
    st.subheader("📤 Generar el resultado final")
    st.markdown(
        "El **Excel** es el entregable vivo (fórmulas encadenadas Insumos → APU → "
        "Presupuesto) y el **PDF** es el entregable formal. Se generan **juntos** "
        "con las correcciones y el desglose actuales."
    )
    df_pres_exp, totales_exp = df_pres_global, totales_global
    e1, e2, e3 = st.columns(3)
    e1.metric("Subtotal (sin IVA)", f"${totales_exp['sin_iva']:,.2f}")
    e2.metric("IVA", f"${totales_exp['iva']:,.2f}")
    e3.metric("Gran total (IVA incl.)", f"${totales_exp['gran_total']:,.2f}")

    if st.button("📦 Generar Excel + PDF finales", type="primary",
                 width="stretch"):
        try:
            with st.status("Exportando resultado final...", expanded=True) as status:
                carpeta_salida.mkdir(parents=True, exist_ok=True)
                st.write("Construyendo libro con fórmulas...")
                overrides = overrides_apu(correcciones, resultados, tokens)
                ruta_xlsx = construir_presupuesto(
                    ruta_plantilla=str(SCRIPT_DIR / "plantillas" / "machote.xlsx"),
                    proyecto=proyecto,
                    resultados_matcheo=resultados,
                    carpeta_salida=str(carpeta_salida),
                    usar_timestamp=True,
                    apu_provider=apu_prov,
                    incluir_revision=True,
                    validar=True,
                    recalcular=False,
                    usar_pu_oficial=usar_pu_oficial,
                    apu_overrides=overrides,
                )
                st.write(f"✓ Excel: {ruta_xlsx}")

                st.write("Generando PDF (Presupuesto + APUs)...")
                try:
                    from src.pdf_export import exportar_pdf
                    ruta_pdf = exportar_pdf(str(ruta_xlsx))
                    st.write(f"✓ PDF: {ruta_pdf}")
                except Exception as epdf:
                    ruta_pdf = None
                    st.warning(f"No se pudo generar el PDF: {epdf}")

                status.update(label="Exportación completa", state="complete")

            st.session_state["export_xlsx"] = str(ruta_xlsx)
            st.session_state["export_pdf"] = str(ruta_pdf) if ruta_pdf else None
        except Exception as e:
            st.error(f"Error al exportar: {e}")
            st.code(traceback.format_exc())

    ruta_xlsx = st.session_state.get("export_xlsx")
    ruta_pdf = st.session_state.get("export_pdf")
    if ruta_xlsx and Path(ruta_xlsx).exists():
        st.success(f"📁 Excel guardado en: `{ruta_xlsx}`")
        with open(ruta_xlsx, "rb") as f:
            st.download_button(
                "📥 Descargar presupuesto.xlsx",
                data=f,
                file_name=f"presupuesto_{st.session_state.get('archivo_nombre', 'proyecto.xlsx')}",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                width="stretch",
            )
    if ruta_pdf and Path(ruta_pdf).exists():
        st.success(f"📄 PDF guardado en: `{ruta_pdf}`")
        with open(ruta_pdf, "rb") as f:
            st.download_button(
                "🖨️ Descargar PDF (Presupuesto + APUs)",
                data=f,
                file_name=(f"presupuesto_"
                           f"{str(st.session_state.get('archivo_nombre', 'proyecto')).replace('.xlsx', '')}.pdf"),
                mime="application/pdf",
                width="stretch",
            )

    st.divider()
    st.subheader("📤 Propuestas a la base general (borrador local)")
    st.caption(
        "El contrato v1.3 y el importador de costeo (R-6/R-7) todavía no "
        "existen, así que **no se envía nada**. Se genera un JSON en "
        "`datos_locales/propuestas/` con lo corregido para que costeo lo revise "
        "cuando publique el contrato."
    )
    if st.button("Generar borrador de propuesta", key="gen_propuesta_global"):
        apus_base = cargar_apus(resultados_base, tokens, apu_prov)
        payload = construir_propuesta(
            resultados, tokens, correcciones=correcciones, apus=apus_base,
            proyecto=proyecto, origen="workbench",
            presupuesto=st.session_state.get("archivo_nombre", ""),
        )
        errores = validar_propuesta(payload)
        if errores:
            st.error("No se pudo generar: " + " | ".join(errores))
        else:
            ruta = exportar_propuesta(payload)
            st.session_state["propuesta_global_path"] = str(ruta)
            st.success(f"Borrador generado: `{ruta}`")
            st.json(resumen_propuesta(payload))
    ruta_prop_global = st.session_state.get("propuesta_global_path")
    if ruta_prop_global and Path(ruta_prop_global).exists():
        st.download_button(
            "⬇️ Descargar propuesta JSON",
            data=Path(ruta_prop_global).read_bytes(),
            file_name=Path(ruta_prop_global).name,
            mime="application/json",
            key="dl_propuesta_global",
        )
    st.button("🚫 Enviar a costeo (deshabilitado: falta contrato v1.3)",
              disabled=True, key="send_propuesta_global")

# ---------------------------------------------------------------------------
# Pie
# ---------------------------------------------------------------------------

st.divider()
st.caption("Presupuestador PONTEM · Workbench de revisión · "
           "Fórmulas FASAR (RLOPSRM art. 190-192) · Catálogo de costos unitarios")
