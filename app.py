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
    """Resuelve EN VIVO el snapshot publicado más reciente del repo de costos."""
    try:
        from src.costeo_client import ruta_indice
        indice = ruta_indice(Path(repo).resolve()) if repo else None
        if not indice or not Path(indice).exists():
            return None
        info = {"indice": str(indice), "version": Path(indice).parent.name}
        manifest = Path(indice).parent / "manifest.json"
        if manifest.exists():
            contrato = json.loads(manifest.read_text(encoding="utf-8")).get("contrato", {})
            info.update({k: contrato.get(k) for k in
                         ("version", "fecha_generado", "conceptos", "apus", "moneda")})
        return info
    except Exception:
        return None


REPO_PONTEM_DEFAULT = detectar_repo_pontem()

import streamlit as st
import pandas as pd

from src.lector_entrada import leer_entrada
from src.matcher import Matcher
from src.constructor import construir_presupuesto
from src.apu_db import ProveedorAPU
from src.costeo_client import ClienteCosteo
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
}


def init_estado():
    for k, v in _DEFAULTS.items():
        if k not in st.session_state:
            st.session_state[k] = v


def nueva_sesion():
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
        umbral = st.slider("Umbral de match", min_value=30, max_value=90,
                           value=55, help="Score mínimo para marcar una coincidencia como 'confirmada'. 55-70 recomendado.")

    st.divider()
    st.subheader("🤖 IA (opcional)")
    try:
        from src.llm import cargar_config_llm, ClienteLLM
        _llm_cfg = cargar_config_llm(str(SCRIPT_DIR / "config.yaml"))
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
        help="Carpeta del repo de costos. Se consume el snapshot publicado más "
             "reciente (dist/contrato_costos/<versión>/), nunca el interior del repo."
    )

    _snap = info_snapshot_costos(repo_path)
    if _snap:
        st.success(
            f"**Catálogo v{_snap.get('version', '?')}**"
            + (f" ({_snap.get('fecha_generado')})" if _snap.get('fecha_generado') else "")
        )
        st.caption(
            f"{_snap.get('apus', '?')} APUs · {_snap.get('conceptos', '?')} conceptos · "
            f"{_snap.get('moneda', 'MXN')}\n\n`{_snap['indice']}`"
        )
    else:
        st.error("Sin catálogo publicado: falta dist/contrato_costos/<versión>/ "
                 "en la ruta indicada.")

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
    if st.button("🆕 Nueva sesión", use_container_width=True,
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
            st.dataframe(df_preview, use_container_width=True, height=200)
        except Exception as e:
            st.error(f"Error al leer el archivo: {e}")

    st.divider()
    col_btn, col_space = st.columns([1, 3])
    with col_btn:
        analizar = st.button("🔎 Analizar y abrir workbench", type="primary",
                             use_container_width=True)

    if analizar:
        if archivo is None:
            st.error("Primero selecciona un archivo de entrada.")
        else:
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
                    if not cost_client.disponible or cost_client.indice_path is None:
                        st.error(f"No se encontró el catálogo de costos en `{repo_path}`")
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
                    matcher = Matcher(cliente=cost_client, umbral=umbral)
                    resultados = matcher.emparejar(conceptos)
                    st.session_state["ia_stats"] = None

                    if usar_ia and _llm is not None:
                        pend = sum(1 for r in resultados
                                   if r["estado"] in ("dudoso", "sin_match"))
                        if pend:
                            st.write(f"Consultando IA ({pend} pendientes)...")
                            try:
                                from src.llm import aplicar_sugerencias
                                ia_stats: dict = {}
                                sugerencias = _llm.resolver(
                                    resultados, buscar=matcher.candidatos_para_ia,
                                    stats=ia_stats)
                                aplicadas = aplicar_sugerencias(
                                    resultados, cost_client, sugerencias,
                                    auto_aplicar=_llm_cfg.get("auto_aplicar", True),
                                    confianza_minima=_llm_cfg.get("confianza_minima", 0.85))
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
                                if ia_stats.get("tope_alcanzado"):
                                    st.warning(
                                        f"Se alcanzó el tope de {ia_stats['tope']} "
                                        f"por corrida; {ia_stats['sin_enviar']} "
                                        "pendientes no se enviaron.")
                            except Exception as eia:
                                st.warning(f"IA: {eia}")

                    stats = matcher.stats_matcheo(resultados)
                    status.update(label="Análisis completo", state="complete")

                os.unlink(ruta_entrada)
                st.session_state["conceptos"] = conceptos
                st.session_state["resultados"] = resultados
                st.session_state["tokens"] = tokens_resultados(resultados)
                st.session_state["correcciones"] = {}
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
apus = cargar_apus(resultados, tokens, apu_prov, correcciones)
resumen = resumen_estados(resultados)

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
            f"Tope por corrida: **{ia_stats.get('tope', 200)}**. "
            "«Propuesto» (sugerencia con confianza baja) no es lo mismo que "
            "«aplicado»; lo no aplicado sigue en Pendientes."
        )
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
    if st.button("👁️ Actualizar vista", type="primary", use_container_width=True,
                 help="Regenera las hojas del libro con las correcciones actuales."):
        actualizar_vista()
        st.rerun()
with col_c:
    if st.button("🔄 Volver a comparar", use_container_width=True,
                 help="Vuelve a comparar los conceptos con el umbral actual (conserva correcciones)."):
        try:
            with st.spinner("Volviendo a comparar..."):
                nuevos = matcher.emparejar(st.session_state["conceptos"])
            st.session_state["resultados"] = nuevos
            st.session_state["tokens"] = tokens_resultados(nuevos)
            st.session_state["stats"] = matcher.stats_matcheo(nuevos)
            st.session_state["ia_stats"] = None
            _borrar_vista()
            st.rerun()
        except Exception as e:
            st.error(f"No se pudo volver a comparar: {e}")
with col_d:
    if st.button("🆕 Nueva sesión", use_container_width=True):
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


def _lineas_desde_editor(df_edit, apu, lineas_actuales: dict) -> dict:
    """Traduce lo editado en la tabla de desglose a {linea: {cantidad, costo}}."""
    lineas_nuevas = {k: dict(v) for k, v in (lineas_actuales or {}).items()}
    insumos = apu.get("insumos") or []
    for _, fila in df_edit.iterrows():
        try:
            i = int(fila["#"])
        except (TypeError, ValueError):
            continue
        base = insumos[i] if 0 <= i < len(insumos) else {}
        clave_linea = str(i)
        actual_linea = dict(lineas_nuevas.get(clave_linea) or {})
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
def dialogo_apu(tok: str):
    res = next((r for r in resultados if r.get("_token") == tok), None)
    if res is None:
        st.error("No se encontró el concepto.")
        return
    apu = apus.get(tok)
    st.markdown(f"**{res.get('id_entrada', '')}** · {res.get('concepto_entrada', '')}")
    st.caption(
        f"Clave `{res.get('clave_sugerida', '')}` · "
        f"Estado **{ETIQUETAS_ESTADO.get(res.get('estado', ''), res.get('estado', ''))}** · "
        f"Unidad {res.get('unidad_sugerida') or res.get('unidad_entrada', '')} · "
        f"Cantidad {float(res.get('cantidad') or 0):,.2f}")

    m1, m2, m3 = st.columns(3)
    m1.metric("PU catálogo", f"${float(res.get('pu_sugerido') or 0):,.2f}")
    m2.metric("PU efectivo", f"${_num(df_rev.loc[tok, 'pu_efectivo']):,.2f}")
    m3.metric("Importe", f"${_num(df_rev.loc[tok, 'importe']):,.2f}")

    lineas_actuales = dict((correcciones.get(tok) or {}).get("lineas") or {})
    lineas_nuevas = lineas_actuales
    if apu:
        df_apu = tabla_desglose(apu, proyecto)
        df_edit = st.data_editor(
            df_apu, use_container_width=True, height=320, num_rows="fixed",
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
        lineas_nuevas = _lineas_desde_editor(df_edit, apu, lineas_actuales)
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

    b1, b2 = st.columns(2)
    with b1:
        if st.button("💾 Guardar", type="primary", use_container_width=True,
                     key=f"dlg_guardar_{tok}"):
            _guardar_apu_correccion(tok, lineas_nuevas, usar_pu, pu_local)
            st.toast("Cambios del APU guardados.")
            st.rerun()
    with b2:
        if st.button("Cerrar", use_container_width=True, key=f"dlg_cerrar_{tok}"):
            st.rerun()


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
        use_container_width=True,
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
            if res_sel.get("aviso"):
                st.warning(res_sel["aviso"])

            if st.button("🧾 Abrir APU de este concepto", key=f"abrir_apu_{tok_sel}",
                         help="Abre el desglose del APU y el PU local en una ventana "
                              "para verlo y guardarlo."):
                dialogo_apu(tok_sel)

            candidatos = res_sel.get("candidatos") or []
            if candidatos:
                df_cand = pd.DataFrame(candidatos)
                st.dataframe(df_cand, use_container_width=True, hide_index=True,
                             column_config={
                                 "score": st.column_config.ProgressColumn(
                                     "Score", min_value=0, max_value=100,
                                     format="%.0f"),
                                 "precio_unitario": st.column_config.NumberColumn(
                                     "PU", format="$%.2f"),
                             })
                etiquetas = {
                    c["clave"]: f"{c['clave']} · {c.get('score', 0):.0f} · "
                                f"{str(c.get('descripcion', ''))[:60]}"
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
                             use_container_width=True):
                    _set_correccion(tok_sel, estado="confirmado")
                    st.rerun()
            with act2:
                if st.button("❌ Quitar match", key=f"quitar_{tok_sel}",
                             use_container_width=True,
                             help="Deja el concepto en $0 para capturarlo a mano."):
                    _set_correccion(tok_sel, clave="", pu_manual=None,
                                    estado="sin_match")
                    st.rerun()
            with act3:
                if st.button("💰 Quitar PU manual", key=f"nopu_{tok_sel}",
                             use_container_width=True):
                    _set_correccion(tok_sel, pu_manual=None)
                    st.rerun()
            with act4:
                if st.button("↩️ Restaurar automático", key=f"reset_{tok_sel}",
                             use_container_width=True,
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
                    _set_correccion(
                        tok_sel,
                        clave="",
                        estado="manual",
                        descripcion=desc_manual.strip(),
                        unidad=uni_manual.strip(),
                        pu_manual=float(pu_mc),
                    )
                    st.rerun()

# ---------------------------------------------------------------------------
# TAB 2 — Presupuesto (vista calculada)
# ---------------------------------------------------------------------------
with tab_pres:
    st.subheader("Vista previa calculada de la hoja Presupuesto")
    st.caption("Reproduce las fórmulas del libro (CD → indirectos → utilidad → IVA). "
               "La hoja literal generada está en **Hojas del libro**.")

    df_pres, totales = tabla_presupuesto(
        resultados, tokens, proyecto=proyecto, apus=apus,
        usar_pu_oficial=usar_pu_oficial)

    def _money(v):
        return f"${v:,.2f}"

    k1, k2, k3, k4, k5, k6 = st.columns(6)
    k1.metric("Costo directo", _money(totales["costo_directo"]))
    k2.metric("Indirectos", _money(totales["indirectos"]))
    k3.metric("Utilidad", _money(totales["utilidad"]))
    k4.metric("Total sin IVA", _money(totales["sin_iva"]))
    k5.metric("IVA", _money(totales["iva"]))
    k6.metric("Gran total", _money(totales["gran_total"]))

    if totales["outliers"]:
        st.warning(f"⚠️ {totales['outliers']} concepto(s) marcados como outlier "
                   "(PU anómalo). Se cotizan en $0 salvo que captures un PU manual.")
    if totales["sin_precio"]:
        st.info(f"ℹ️ {totales['sin_precio']} concepto(s) en $0. Revísalos en la "
                "pestaña **Revisión**.")

    st.dataframe(
        df_pres, use_container_width=True, height=520, hide_index=True,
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
    firma_pu = hashlib.md5(
        ("|".join(map(str, df_pu.index)) + "::"
         + "|".join("" if pd.isna(v) else str(v) for v in df_pu["pu_manual"])
         ).encode("utf-8")).hexdigest()[:8]
    df_pu_edit = st.data_editor(
        df_pu,
        use_container_width=True,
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
            use_container_width=True,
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

        # Volcar ediciones al dict de correcciones. Se compara contra el APU
        # YA corregido que se está mostrando: si el valor no cambió, se
        # conserva la corrección existente (no se borra ni se reescribe).
        lineas_actuales = dict((correcciones.get(tok_apu) or {}).get("lineas") or {})
        lineas_nuevas: dict[str, dict] = {k: dict(v) for k, v in lineas_actuales.items()}
        insumos = apu.get("insumos") or []
        for _, fila in df_apu_edit.iterrows():
            try:
                i = int(fila["#"])
            except (TypeError, ValueError):
                continue
            base = insumos[i] if 0 <= i < len(insumos) else {}
            clave_linea = str(i)
            actual_linea = dict(lineas_nuevas.get(clave_linea) or {})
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
                         use_container_width=True):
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
                         use_container_width=True):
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
            st.dataframe(df_hoja, use_container_width=True, height=540,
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
    df_pres_exp, totales_exp = tabla_presupuesto(
        resultados, tokens, proyecto=proyecto, apus=apus,
        usar_pu_oficial=usar_pu_oficial)
    e1, e2 = st.columns(2)
    e1.metric("Costo directo", f"${totales_exp['costo_directo']:,.2f}")
    e2.metric("Gran total (IVA incl.)", f"${totales_exp['gran_total']:,.2f}")

    if st.button("📦 Generar Excel + PDF finales", type="primary",
                 use_container_width=True):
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
                use_container_width=True,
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
                use_container_width=True,
            )

# ---------------------------------------------------------------------------
# Pie
# ---------------------------------------------------------------------------

st.divider()
st.caption("Presupuestador PONTEM · Workbench de revisión · "
           "Fórmulas FASAR (RLOPSRM art. 190-192) · Catálogo de costos unitarios")
