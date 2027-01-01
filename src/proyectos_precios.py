"""
proyectos_precios.py
====================
Registro local de precios pactados por proyecto para trazabilidad y prioridad
en **Órdenes de Cambio** (B-46).

Reglas de arquitectura (invariantes):
- Vive en `datos_locales/proyectos_precios.db` (SQLite local, ignorado por git;
  **nunca** escribe en `costos_canonico.db` ni exige variables de Windows).
- Guarda únicamente lo necesario por proyecto:
    * Metadatos del proyecto (`nombre`, `cliente`, `cotizacion`, `revision`,
      `sobrecostos_json`).
    * `proyecto_insumos`: IDs canónicos de insumos/cuadrillas usados en la obra
      + su costo unitario pactado y unidad.
    * `proyecto_conceptos`: IDs canónicos de conceptos usados + PU pactado y
      unidad.
- Al cotizar una **Orden de cambio** del mismo proyecto, la jerarquía es:
    1) Edición manual explícita de la sesión actual (`pu_manual` / `lineas`).
    2) Precio pactado en el proyecto base (validando siempre misma unidad).
    3) Precio vivo actual de `costos_canonico.db` (para insumos/conceptos nuevos).
- Lecturas siempre en modo read-only (`?mode=ro`) para que `costeo` o futuros
  repos puedan consultar en qué proyectos se usó un insumo sin bloqueos.
"""

from __future__ import annotations

import copy
from contextlib import closing
from datetime import datetime
import json
import os
import sqlite3
from pathlib import Path
from typing import Any, Optional

from src.matcher import normalizar_unidad

DEFAULT_PROYECTOS_DB = (
    Path(__file__).resolve().parents[1] / "datos_locales" / "proyectos_precios.db"
)

_DDL_PROYECTOS = """
CREATE TABLE IF NOT EXISTS proyectos (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    nombre              TEXT NOT NULL,
    cliente             TEXT NOT NULL DEFAULT '',
    cotizacion          TEXT NOT NULL DEFAULT '',
    revision            TEXT NOT NULL DEFAULT '',
    fecha_registro      TEXT NOT NULL,
    sobrecostos_json    TEXT NOT NULL DEFAULT '{}',
    presupuesto_archivo TEXT NOT NULL DEFAULT '',
    notas               TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS proyecto_insumos (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    proyecto_id     INTEGER NOT NULL REFERENCES proyectos(id) ON DELETE CASCADE,
    clave_canonica  TEXT NOT NULL,
    unidad          TEXT NOT NULL DEFAULT '',
    unidad_norm     TEXT NOT NULL DEFAULT '',
    costo_unitario  REAL NOT NULL,
    tipo            TEXT NOT NULL DEFAULT 'material',
    fuente          TEXT NOT NULL DEFAULT 'canonica',
    actualizado_en  TEXT NOT NULL,
    UNIQUE (proyecto_id, clave_canonica, unidad_norm)
);

CREATE TABLE IF NOT EXISTS proyecto_conceptos (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    proyecto_id     INTEGER NOT NULL REFERENCES proyectos(id) ON DELETE CASCADE,
    clave_canonica  TEXT NOT NULL,
    unidad          TEXT NOT NULL DEFAULT '',
    unidad_norm     TEXT NOT NULL DEFAULT '',
    pu_pactado      REAL NOT NULL,
    origen          TEXT NOT NULL DEFAULT 'apu',
    actualizado_en  TEXT NOT NULL,
    UNIQUE (proyecto_id, clave_canonica, unidad_norm)
);

CREATE INDEX IF NOT EXISTS idx_proy_ins_clave ON proyecto_insumos (clave_canonica);
CREATE INDEX IF NOT EXISTS idx_proy_con_clave ON proyecto_conceptos (clave_canonica);
"""


class ProyectosPreciosError(Exception):
    """Error de validación o acceso a `proyectos_precios.db`."""


def ruta_proyectos_db(ruta: Optional[str | Path] = None) -> Path:
    if ruta is not None and str(ruta).strip():
        return Path(str(ruta).strip()).expanduser().resolve()
    return DEFAULT_PROYECTOS_DB.resolve()


def _validar_destino(db_path: Path) -> None:
    if db_path.name.lower() == "costos_canonico.db":
        raise ProyectosPreciosError(
            "Prohibido escribir en costos_canonico.db: el historial de proyectos "
            "vive exclusivamente en datos_locales/proyectos_precios.db."
        )
    canon_env = os.environ.get("PONTEM_COSTOS_DB")
    if canon_env:
        try:
            if db_path.resolve() == Path(canon_env).expanduser().resolve():
                raise ProyectosPreciosError(
                    "proyectos_precios.db no puede apuntar al mismo archivo que PONTEM_COSTOS_DB."
                )
        except OSError:
            pass


def _asegurar_esquema(ruta: Optional[str | Path] = None) -> Path:
    db_path = ruta_proyectos_db(ruta)
    _validar_destino(db_path)
    db_path.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(str(db_path))) as conn:
        conn.execute("PRAGMA foreign_keys = ON")
        conn.executescript(_DDL_PROYECTOS)
        conn.commit()
    return db_path


def _es_linea_pct(ins: dict) -> bool:
    return "%" in str(ins.get("unidad", "")).upper()


def _extraer_sobrecostos(proyecto: Optional[dict]) -> dict[str, float]:
    p = proyecto or {}
    return {
        "indirectos_campo": float(p.get("indirectos_campo", 0.14) or 0.0),
        "indirectos_oficina": float(p.get("indirectos_oficina", 0.05) or 0.0),
        "financiamiento": float(p.get("financiamiento", 0.0135) or 0.0),
        "utilidad": float(p.get("utilidad", 0.08) or 0.0),
        "iva": float(p.get("iva", 0.16) or 0.0),
    }


def registrar_proyecto_precios(
    *,
    proyecto: dict[str, Any],
    resultados: list[dict],
    apus: Optional[dict[str, dict]] = None,
    tokens: Optional[list[str]] = None,
    usar_pu_oficial: bool = False,
    presupuesto_archivo: str = "",
    notas: str = "",
    ruta: Optional[str | Path] = None,
) -> dict[str, Any]:
    """Congela en `proyectos_precios.db` los IDs canónicos y costos usados en un proyecto.

    Solo guarda:
    - Nombre/metadatos y sobrecostos del proyecto.
    - IDs canónicos de insumos/cuadrillas usados en sus APUs con su costo unitario.
    - IDs canónicos de conceptos cotizados con su PU efectivo pactado.
    """
    from src.workbench import ESTADOS_CON_PRECIO, pu_efectivo, tokens_resultados

    nombre = str((proyecto or {}).get("nombre") or "").strip()
    if not nombre:
        raise ProyectosPreciosError("El nombre del proyecto es obligatorio para registrar sus precios.")

    db_path = _asegurar_esquema(ruta)
    ahora = datetime.now().isoformat(timespec="seconds")
    toks = tokens or tokens_resultados(resultados)
    apus = apus or {}

    insumos_unicos: dict[tuple[str, str], dict[str, Any]] = {}
    conceptos_unicos: dict[tuple[str, str], dict[str, Any]] = {}

    for tok, res in zip(toks, resultados):
        if res.get("estado") not in ESTADOS_CON_PRECIO:
            continue
        clave_con = str(res.get("clave_sugerida") or "").strip()
        apu = apus.get(tok)

        # 1) Concepto cotizado (solo claves reales, excluyendo genérico MANUAL)
        if clave_con and clave_con.upper() != "MANUAL":
            uni_con = str(res.get("unidad_sugerida") or res.get("unidad_entrada") or "").strip()
            uni_norm = normalizar_unidad(uni_con)
            pu_val = pu_efectivo(res, apu, proyecto, usar_pu_oficial)
            if pu_val > 0:
                origen = (
                    "manual"
                    if res.get("pu_manual") is not None
                    else ("oficial" if usar_pu_oficial else ("apu" if apu and apu.get("insumos") else "catalogo"))
                )
                conceptos_unicos[(clave_con, uni_norm)] = {
                    "clave_canonica": clave_con,
                    "unidad": uni_con,
                    "unidad_norm": uni_norm,
                    "pu_pactado": round(float(pu_val), 4),
                    "origen": origen,
                }

        # 2) Insumos y cuadrillas usados dentro de su APU
        if apu and apu.get("insumos"):
            fuente_apu = str(apu.get("fuente") or "canonica")
            for ins in apu["insumos"]:
                if _es_linea_pct(ins):
                    continue
                clave_ins = str(ins.get("clave") or "").strip()
                if not clave_ins:
                    continue
                costo = float(ins.get("costo") or 0.0)
                if costo <= 0:
                    continue
                uni_ins = str(ins.get("unidad") or "").strip()
                uni_norm = normalizar_unidad(uni_ins)
                fuente = (
                    "override_obra"
                    if ins.get("costo_override")
                    else str(ins.get("origen_costo") or fuente_apu)
                )
                llave = (clave_ins, uni_norm)
                prev = insumos_unicos.get(llave)
                # Un override manual de la obra tiene prioridad sobre el costo base
                if prev is None or ins.get("costo_override"):
                    insumos_unicos[llave] = {
                        "clave_canonica": clave_ins,
                        "unidad": uni_ins,
                        "unidad_norm": uni_norm,
                        "costo_unitario": round(costo, 4),
                        "tipo": str(ins.get("tipo") or "material").strip().lower(),
                        "fuente": fuente,
                    }

    sobrecostos = _extraer_sobrecostos(proyecto)
    with closing(sqlite3.connect(str(db_path))) as conn:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.execute(
            """
            INSERT INTO proyectos (
                nombre, cliente, cotizacion, revision, fecha_registro,
                sobrecostos_json, presupuesto_archivo, notas
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                nombre,
                str((proyecto or {}).get("cliente") or ""),
                str((proyecto or {}).get("cotizacion") or ""),
                str((proyecto or {}).get("revision") or ""),
                ahora,
                json.dumps(sobrecostos, sort_keys=True),
                str(presupuesto_archivo or ""),
                str(notas or ""),
            ),
        )
        proyecto_id = int(cur.lastrowid)

        for reg in insumos_unicos.values():
            conn.execute(
                """
                INSERT OR REPLACE INTO proyecto_insumos (
                    proyecto_id, clave_canonica, unidad, unidad_norm,
                    costo_unitario, tipo, fuente, actualizado_en
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    proyecto_id,
                    reg["clave_canonica"],
                    reg["unidad"],
                    reg["unidad_norm"],
                    reg["costo_unitario"],
                    reg["tipo"],
                    reg["fuente"],
                    ahora,
                ),
            )

        for reg in conceptos_unicos.values():
            conn.execute(
                """
                INSERT OR REPLACE INTO proyecto_conceptos (
                    proyecto_id, clave_canonica, unidad, unidad_norm,
                    pu_pactado, origen, actualizado_en
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    proyecto_id,
                    reg["clave_canonica"],
                    reg["unidad"],
                    reg["unidad_norm"],
                    reg["pu_pactado"],
                    reg["origen"],
                    ahora,
                ),
            )
        conn.commit()

    return {
        "ok": True,
        "proyecto_id": proyecto_id,
        "nombre": nombre,
        "insumos": len(insumos_unicos),
        "conceptos": len(conceptos_unicos),
        "fecha_registro": ahora,
        "db": str(db_path),
    }


def _conectar_ro(db_path: Path) -> Optional[sqlite3.Connection]:
    if not db_path.is_file():
        return None
    conn = sqlite3.connect(db_path.as_uri() + "?mode=ro", uri=True)
    conn.row_factory = sqlite3.Row
    return conn


def listar_proyectos_registrados(
    ruta: Optional[str | Path] = None, limite: int = 100
) -> list[dict[str, Any]]:
    """Lista los proyectos congelados (más recientes primero) en modo read-only."""
    db_path = ruta_proyectos_db(ruta)
    conn = _conectar_ro(db_path)
    if conn is None:
        return []
    try:
        with closing(conn):
            rows = conn.execute(
                """
                SELECT
                    p.id, p.nombre, p.cliente, p.cotizacion, p.revision,
                    p.fecha_registro, p.sobrecostos_json, p.presupuesto_archivo, p.notas,
                    (SELECT COUNT(*) FROM proyecto_insumos i WHERE i.proyecto_id = p.id) AS n_insumos,
                    (SELECT COUNT(*) FROM proyecto_conceptos c WHERE c.proyecto_id = p.id) AS n_conceptos
                FROM proyectos p
                ORDER BY p.id DESC
                LIMIT ?
                """,
                (int(limite),),
            ).fetchall()
            salida = []
            for r in rows:
                d = dict(r)
                try:
                    d["sobrecostos"] = json.loads(d.pop("sobrecostos_json") or "{}")
                except ValueError:
                    d["sobrecostos"] = {}
                salida.append(d)
            return salida
    except Exception:
        return []


def obtener_precios_proyecto(
    proyecto_id: int, ruta: Optional[str | Path] = None
) -> Optional[dict[str, Any]]:
    """Carga en modo read-only los precios pactados de un proyecto base."""
    db_path = ruta_proyectos_db(ruta)
    conn = _conectar_ro(db_path)
    if conn is None:
        return None
    try:
        with closing(conn):
            proy = conn.execute(
                "SELECT * FROM proyectos WHERE id = ?", (int(proyecto_id),)
            ).fetchone()
            if proy is None:
                return None
            pdict = dict(proy)
            try:
                sobrecostos = json.loads(pdict.pop("sobrecostos_json") or "{}")
            except ValueError:
                sobrecostos = {}

            ins_rows = conn.execute(
                "SELECT clave_canonica, unidad, unidad_norm, costo_unitario, tipo, fuente, actualizado_en "
                "FROM proyecto_insumos WHERE proyecto_id = ?",
                (int(proyecto_id),),
            ).fetchall()
            con_rows = conn.execute(
                "SELECT clave_canonica, unidad, unidad_norm, pu_pactado, origen, actualizado_en "
                "FROM proyecto_conceptos WHERE proyecto_id = ?",
                (int(proyecto_id),),
            ).fetchall()

            insumos = {
                (str(r["clave_canonica"]), str(r["unidad_norm"])): dict(r)
                for r in ins_rows
            }
            conceptos = {
                (str(r["clave_canonica"]), str(r["unidad_norm"])): dict(r)
                for r in con_rows
            }
            return {
                "proyecto": pdict,
                "sobrecostos": sobrecostos,
                "insumos": insumos,
                "conceptos": conceptos,
            }
    except Exception:
        return None


def eliminar_proyecto_registrado(
    proyecto_id: int, ruta: Optional[str | Path] = None
) -> bool:
    """Elimina un registro de proyecto (y en cascada sus insumos y conceptos)."""
    db_path = ruta_proyectos_db(ruta)
    _validar_destino(db_path)
    if not db_path.is_file():
        return False
    with closing(sqlite3.connect(str(db_path))) as conn:
        conn.execute("PRAGMA foreign_keys = ON")
        cur = conn.execute("DELETE FROM proyectos WHERE id = ?", (int(proyecto_id),))
        conn.commit()
        return cur.rowcount > 0


def donde_se_uso_insumo(
    clave_canonica: str, ruta: Optional[str | Path] = None
) -> list[dict[str, Any]]:
    """Consulta read-only: en qué proyectos se usó un insumo y con qué costo."""
    db_path = ruta_proyectos_db(ruta)
    conn = _conectar_ro(db_path)
    if conn is None or not str(clave_canonica or "").strip():
        return []
    try:
        with closing(conn):
            rows = conn.execute(
                """
                SELECT
                    p.id AS proyecto_id, p.nombre AS proyecto, p.cliente,
                    p.cotizacion, p.revision, p.fecha_registro,
                    i.clave_canonica, i.unidad, i.costo_unitario, i.tipo, i.fuente
                FROM proyecto_insumos i
                JOIN proyectos p ON p.id = i.proyecto_id
                WHERE i.clave_canonica = ?
                ORDER BY p.id DESC
                """,
                (str(clave_canonica).strip(),),
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception:
        return []


def donde_se_uso_concepto(
    clave_canonica: str, ruta: Optional[str | Path] = None
) -> list[dict[str, Any]]:
    """Consulta read-only: en qué proyectos se usó un concepto y con qué PU."""
    db_path = ruta_proyectos_db(ruta)
    conn = _conectar_ro(db_path)
    if conn is None or not str(clave_canonica or "").strip():
        return []
    try:
        with closing(conn):
            rows = conn.execute(
                """
                SELECT
                    p.id AS proyecto_id, p.nombre AS proyecto, p.cliente,
                    p.cotizacion, p.revision, p.fecha_registro,
                    c.clave_canonica, c.unidad, c.pu_pactado, c.origen
                FROM proyecto_conceptos c
                JOIN proyectos p ON p.id = c.proyecto_id
                WHERE c.clave_canonica = ?
                ORDER BY p.id DESC
                """,
                (str(clave_canonica).strip(),),
            ).fetchall()
            return [dict(r) for r in rows]
    except Exception:
        return []


# ---------------------------------------------------------------------------
# Aplicación de prioridad en Órdenes de Cambio (misma unidad obligatoria)
# ---------------------------------------------------------------------------

def aplicar_precios_base_a_apu(
    apu: Optional[dict], precios_proyecto: Optional[dict]
) -> Optional[dict]:
    """Inyecta costos pactados del proyecto base en los insumos de un APU.

    - Valida coincidencia exacta de `(clave_canonica, unidad_norm)` (nunca
      cruza unidades distintas como KG vs TON).
    - No pisa líneas que ya tengan `costo_override` manual de la sesión actual.
    - Marca `costo_override = True` y `origen_costo = "proyecto_base"` para que
      el constructor y el workbench respeten el precio pactado.
    """
    if not apu:
        return apu
    ins_map = (precios_proyecto or {}).get("insumos") or {}
    if not ins_map:
        return apu

    copia = copy.deepcopy(apu)
    insumos = copia.get("insumos") or []
    aplicados = 0
    for ins in insumos:
        if _es_linea_pct(ins) or ins.get("costo_override"):
            continue
        clave = str(ins.get("clave") or "").strip()
        if not clave:
            continue
        uni_norm = normalizar_unidad(ins.get("unidad"))
        reg = ins_map.get((clave, uni_norm))
        if not reg:
            continue
        costo_pactado = float(reg.get("costo_unitario") or 0.0)
        if costo_pactado <= 0:
            continue
        ins["costo_catalogo_actual"] = float(ins.get("costo") or 0.0)
        ins["costo"] = round(costo_pactado, 4)
        ins["costo_override"] = True
        ins["origen_costo"] = "proyecto_base"
        ins["total"] = round(float(ins.get("cantidad") or 0.0) * costo_pactado, 4)
        aplicados += 1

    if aplicados:
        copia["insumos"] = insumos
        copia["insumos_desde_proyecto_base"] = aplicados
    return copia


def aplicar_precios_base_a_resultados(
    resultados: list[dict],
    tokens: list[str],
    precios_proyecto: Optional[dict],
    *,
    apus: Optional[dict[str, dict]] = None,
    usar_pu_oficial: bool = False,
) -> tuple[list[dict], int]:
    """Aplica PUs pactados del proyecto base a conceptos sin APU (o en modo oficial).

    Respeta siempre:
    - `pu_manual` explícito del usuario en la sesión actual (máxima prioridad).
    - Misma unidad normalizada (`KG` != `TON`).
    - Si un concepto tiene APU con insumos y `usar_pu_oficial=False`, sus
      insumos ya recibieron prioridad vía `aplicar_precios_base_a_apu` para
      conservar recálculo vivo en Excel.
    """
    con_map = (precios_proyecto or {}).get("conceptos") or {}
    if not con_map:
        return resultados, 0

    apus = apus or {}
    proy_nombre = str(((precios_proyecto or {}).get("proyecto") or {}).get("nombre") or "proyecto base")
    salida = copy.deepcopy(resultados)
    aplicados = 0

    for tok, res in zip(tokens, salida):
        if res.get("pu_manual") is not None:
            continue
        clave = str(res.get("clave_sugerida") or "").strip()
        if not clave or clave.upper() == "MANUAL":
            continue
        apu = apus.get(tok)
        tiene_apu_vivo = bool(apu and apu.get("insumos") and not usar_pu_oficial)
        if tiene_apu_vivo:
            continue
        uni_norm = normalizar_unidad(res.get("unidad_sugerida") or res.get("unidad_entrada"))
        reg = con_map.get((clave, uni_norm))
        if not reg:
            continue
        pu_pactado = float(reg.get("pu_pactado") or 0.0)
        if pu_pactado <= 0:
            continue
        res["pu_manual"] = round(pu_pactado, 4)
        res["origen_precio_proyecto"] = proy_nombre
        aviso_prev = str(res.get("aviso") or "").strip()
        nota = f"PU pactado tomado de '{proy_nombre}'."
        if nota not in aviso_prev:
            res["aviso"] = f"{aviso_prev} {nota}".strip()
        aplicados += 1

    return salida, aplicados


def overrides_desde_apus_proyecto_base(
    apus: dict[str, dict], resultados: list[dict], tokens: list[str]
) -> dict[str, dict]:
    """Construye overrides `{tok: {idx: {costo}}}` para propagar costos de
    `proyecto_base` al constructor de Excel cuando se exporta una Orden de Cambio."""
    out: dict[str, dict] = {}
    for tok, _res in zip(tokens, resultados):
        apu = apus.get(tok)
        if not apu:
            continue
        lineas: dict[str, dict] = {}
        for i, ins in enumerate(apu.get("insumos") or []):
            if ins.get("origen_costo") == "proyecto_base":
                lineas[str(i)] = {"costo": round(float(ins.get("costo") or 0.0), 4)}
        if lineas:
            out[tok] = lineas
    return out
