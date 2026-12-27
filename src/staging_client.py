"""
staging_client.py
=================
Cliente local para la bandeja de propuestas `costos_staging.db` (Fase 2).

Reglas de arquitectura (invariantes):
- `costos_staging.db` es una bandeja de propuestas, NUNCA la fuente de verdad.
- **NUNCA** escribe en `costos_canonico.db`: se valida explícitamente que la
  ruta destino no coincida con la BD canónica ni lleve el nombre
  `costos_canonico.db`.
- **Solo borradores en estado `aprobado`** pueden registrarse en staging.
- Escritura atómica e idempotente por `(borrador_codigo, payload_hash)`.
- Lecturas de estado en modo read-only (`?mode=ro`).

Variable de entorno:
- `PONTEM_STAGING_DB`: ruta a `costos_staging.db`.
"""

from __future__ import annotations

from contextlib import closing
from datetime import datetime
import hashlib
import json
import os
import sqlite3
from pathlib import Path
from typing import Any, Optional

ESTADOS_COSTEO = ("pendiente", "aprobada", "rechazada", "importada")
DEFAULT_STAGING_DB = (
    Path(__file__).resolve().parents[1] / "datos_locales" / "costos_staging.db"
)

_DDL_PROPUESTA_COSTEO = """
CREATE TABLE IF NOT EXISTS propuesta_costeo (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    borrador_codigo  TEXT NOT NULL,
    clave_concepto   TEXT NOT NULL,
    accion           TEXT NOT NULL DEFAULT 'alta_apu',
    estado_costeo    TEXT NOT NULL DEFAULT 'pendiente'
                     CHECK (estado_costeo IN ('pendiente','aprobada','rechazada','importada')),
    aprobado_por_lab TEXT NOT NULL DEFAULT '',
    payload_json     TEXT NOT NULL,
    payload_hash     TEXT NOT NULL,
    creado_en        TEXT NOT NULL,
    actualizado_en   TEXT NOT NULL,
    notas            TEXT NOT NULL DEFAULT '',
    UNIQUE (borrador_codigo, payload_hash)
);
CREATE INDEX IF NOT EXISTS idx_propuesta_costeo_estado
    ON propuesta_costeo (estado_costeo);
CREATE INDEX IF NOT EXISTS idx_propuesta_costeo_borrador
    ON propuesta_costeo (borrador_codigo);
"""


class StagingError(Exception):
    """Error de validación o acceso a `costos_staging.db`."""


def ruta_staging_db(ruta: Optional[str | Path] = None) -> Path:
    """Resuelve la ruta de `costos_staging.db`.

    Por defecto vive dentro de este repo en `datos_locales/costos_staging.db`
    (ignorado por git; `costeo` lo consulta para revisar e importar). No exige
    variables de entorno de Windows; `PONTEM_STAGING_DB` queda solo como
    override opcional.
    """
    raw = ruta if ruta is not None else os.environ.get("PONTEM_STAGING_DB")
    if raw and str(raw).strip():
        return Path(str(raw).strip()).expanduser().resolve()
    return DEFAULT_STAGING_DB.resolve()


def _validar_destino_staging(db_path: Path) -> None:
    """Guardrail absoluto: prohíbe escribir sobre `costos_canonico.db`."""
    if db_path.name.lower() == "costos_canonico.db":
        raise StagingError(
            "Prohibido escribir en costos_canonico.db: la promoción desde "
            "Presupuestos solo puede apuntar a costos_staging.db."
        )
    canon_env = os.environ.get("PONTEM_COSTOS_DB")
    if canon_env:
        try:
            if db_path.resolve() == Path(canon_env).expanduser().resolve():
                raise StagingError(
                    "PONTEM_STAGING_DB no puede apuntar al mismo archivo que PONTEM_COSTOS_DB."
                )
        except OSError:
            pass


def _hash_payload(payload: dict[str, Any]) -> str:
    blob = json.dumps(payload or {}, sort_keys=True, ensure_ascii=False, default=str)
    return hashlib.sha256(blob.encode("utf-8")).hexdigest()


def asegurar_esquema_staging(ruta: Optional[str | Path] = None) -> Path:
    """Crea la tabla de control `propuesta_costeo` en `costos_staging.db`."""
    db_path = ruta_staging_db(ruta)
    if db_path is None:
        raise StagingError("Define PONTEM_STAGING_DB para usar la bandeja de staging SQL.")
    _validar_destino_staging(db_path)
    db_path.parent.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(str(db_path))) as conn:
        conn.executescript(_DDL_PROPUESTA_COSTEO)
        conn.commit()
    return db_path


def registrar_propuesta_staging(
    *,
    borrador_codigo: str,
    clave_concepto: str,
    estado_borrador: str,
    payload: dict[str, Any],
    aprobado_por_lab: str = "",
    accion: str = "alta_apu",
    notas: str = "",
    ruta: Optional[str | Path] = None,
) -> dict[str, Any]:
    """Inserta un borrador `aprobado` en `costos_staging.db` de forma atómica e idempotente.

    Devuelve `{ok, duplicado, id, borrador_codigo, clave_concepto, estado_costeo,
    payload_hash, db}`.
    """
    codigo = str(borrador_codigo or "").strip()
    clave = str(clave_concepto or "").strip()
    estado = str(estado_borrador or "").strip().lower()
    if not codigo:
        raise StagingError("borrador_codigo es obligatorio.")
    if not clave:
        raise StagingError("clave_concepto es obligatoria.")
    if estado != "aprobado":
        raise StagingError(
            f"Solo borradores en estado 'aprobado' pueden promoverse a staging "
            f"(estado actual: {estado_borrador!r})."
        )
    if not isinstance(payload, dict):
        raise StagingError("payload debe ser un diccionario serializable.")

    db_path = asegurar_esquema_staging(ruta)
    payload_json = json.dumps(payload, sort_keys=True, ensure_ascii=False, default=str)
    payload_hash = _hash_payload(payload)
    ahora = datetime.now().isoformat(timespec="seconds")

    with closing(sqlite3.connect(str(db_path))) as conn:
        conn.row_factory = sqlite3.Row
        existente = conn.execute(
            "SELECT id, estado_costeo FROM propuesta_costeo "
            "WHERE borrador_codigo = ? AND payload_hash = ?",
            (codigo, payload_hash),
        ).fetchone()
        if existente is not None:
            return {
                "ok": True,
                "duplicado": True,
                "id": int(existente["id"]),
                "borrador_codigo": codigo,
                "clave_concepto": clave,
                "estado_costeo": str(existente["estado_costeo"]),
                "payload_hash": payload_hash,
                "db": str(db_path),
            }

        cur = conn.execute(
            """
            INSERT INTO propuesta_costeo (
                borrador_codigo, clave_concepto, accion, estado_costeo,
                aprobado_por_lab, payload_json, payload_hash,
                creado_en, actualizado_en, notas
            ) VALUES (?, ?, ?, 'pendiente', ?, ?, ?, ?, ?, ?)
            """,
            (
                codigo, clave, str(accion or "alta_apu"),
                str(aprobado_por_lab or ""), payload_json, payload_hash,
                ahora, ahora, str(notas or ""),
            ),
        )
        conn.commit()
        row_id = int(cur.lastrowid)

    return {
        "ok": True,
        "duplicado": False,
        "id": row_id,
        "borrador_codigo": codigo,
        "clave_concepto": clave,
        "estado_costeo": "pendiente",
        "payload_hash": payload_hash,
        "db": str(db_path),
    }


def listar_propuestas_staging(
    ruta: Optional[str | Path] = None,
    estado: Optional[str] = None,
    limite: int = 100,
) -> list[dict[str, Any]]:
    """Consulta propuestas en `costos_staging.db` en modo read-only (`?mode=ro`)."""
    db_path = ruta_staging_db(ruta)
    if db_path is None or not db_path.is_file():
        return []
    try:
        with closing(sqlite3.connect(db_path.as_uri() + "?mode=ro", uri=True)) as conn:
            conn.row_factory = sqlite3.Row
            if estado:
                rows = conn.execute(
                    """
                    SELECT id, borrador_codigo, clave_concepto, accion, estado_costeo,
                           aprobado_por_lab, payload_hash, creado_en, actualizado_en, notas
                    FROM propuesta_costeo
                    WHERE estado_costeo = ?
                    ORDER BY id DESC
                    LIMIT ?
                    """,
                    (estado, int(limite)),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT id, borrador_codigo, clave_concepto, accion, estado_costeo,
                           aprobado_por_lab, payload_hash, creado_en, actualizado_en, notas
                    FROM propuesta_costeo
                    ORDER BY id DESC
                    LIMIT ?
                    """,
                    (int(limite),),
                ).fetchall()
            return [dict(r) for r in rows]
    except Exception:
        return []


def obtener_estado_staging(
    borrador_codigo: str,
    ruta: Optional[str | Path] = None,
) -> Optional[dict[str, Any]]:
    """Último registro de staging para un `borrador_codigo` (read-only)."""
    db_path = ruta_staging_db(ruta)
    if db_path is None or not db_path.is_file() or not borrador_codigo:
        return None
    try:
        with closing(sqlite3.connect(db_path.as_uri() + "?mode=ro", uri=True)) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                """
                SELECT id, borrador_codigo, clave_concepto, accion, estado_costeo,
                       aprobado_por_lab, payload_hash, creado_en, actualizado_en, notas
                FROM propuesta_costeo
                WHERE borrador_codigo = ?
                ORDER BY id DESC
                LIMIT 1
                """,
                (str(borrador_codigo).strip(),),
            ).fetchone()
            return dict(row) if row is not None else None
    except Exception:
        return None
