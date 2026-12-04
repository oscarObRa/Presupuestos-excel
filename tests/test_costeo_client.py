"""
test_costeo_client.py
=====================
Pruebas del **modelo vivo** de la fuente de costos (B-25, 2026-12-03):

- La BD canónica de Costeo es la fuente de verdad (read-only).
- `PONTEM_COSTOS_DB` manda sobre cualquier snapshot.
- El catálogo se lee de `v_concepto_publicado` (misma vista que usa Costeo).
- `info_fuente_costos()` describe la fuente resuelta (modo bd / json).
- Si no hay BD viva, se conserva el camino JSON (legacy).

No toca la BD real: construye una SQLite temporal con la vista pública mínima.

Ejecutar:  python tests\\test_costeo_client.py
"""

import os
import sqlite3
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.costeo_client import (  # noqa: E402
    ClienteCosteo,
    info_fuente_costos,
    ruta_bd_canonica,
)

FALLOS = []


def check(cond, msg):
    if cond:
        print(f"  [OK]   {msg}")
    else:
        print(f"  [FALLA] {msg}")
        FALLOS.append(msg)


COLS = ("concepto_id", "paquete", "nivel_1", "nivel_2", "nivel_3", "nivel_4",
        "clave", "descripcion", "unidad", "precio_unitario", "aplicacion",
        "procedencia", "origen_precio", "apu_id", "region")


def _crear_bd(ruta: Path, conceptos):
    """SQLite mínima con la vista pública `v_concepto_publicado`."""
    con = sqlite3.connect(ruta)
    con.execute("""
        CREATE TABLE conceptos (
            concepto_id INTEGER PRIMARY KEY, paquete TEXT,
            nivel_1 TEXT, nivel_2 TEXT, nivel_3 TEXT, nivel_4 TEXT,
            clave TEXT, descripcion TEXT, unidad TEXT,
            precio_unitario REAL, aplicacion TEXT, procedencia TEXT,
            origen_precio TEXT, apu_id INTEGER, region TEXT
        )
    """)
    con.execute("""
        CREATE VIEW v_concepto_publicado AS
        SELECT concepto_id, paquete, nivel_1, nivel_2, nivel_3, nivel_4,
               clave, descripcion, unidad, precio_unitario, aplicacion,
               procedencia, origen_precio, apu_id, region
        FROM conceptos
    """)
    con.execute("""
        CREATE TABLE esquema_meta (clave TEXT PRIMARY KEY, valor TEXT)
    """)
    con.executemany(
        "INSERT INTO esquema_meta (clave, valor) VALUES (?, ?)",
        [("version_esquema", "1.2"), ("fecha_esquema", "2026-12-03"),
         ("moneda", "MXN"), ("region", "CHIHUAHUA")],
    )
    for i, c in enumerate(conceptos, 1):
        con.execute(
            f"INSERT INTO conceptos ({', '.join(COLS)}) "
            f"VALUES ({', '.join('?' * len(COLS))})",
            (i, "PAQUETE", "CIM", "ESTRUCTURA", "", "",
             c["clave"], c["descripcion"], c["unidad"],
             c["precio_unitario"], "OBRA", "manual", "manual",
             None, "CHIHUAHUA"),
        )
    con.commit()
    con.close()


CONCEPTOS = [
    {"clave": "CIM-001", "descripcion": "Trazo y nivelacion de terreno",
     "unidad": "M2", "precio_unitario": 12.5},
    {"clave": "CIM-002", "descripcion": "Excavacion en material comun",
     "unidad": "M3", "precio_unitario": 95.0},
    {"clave": "CIM-003", "descripcion": "Muro de block de 15 cm",
     "unidad": "M2", "precio_unitario": 320.0},
]


def test_modo_bd(tmp):
    print("\n1. Modo vivo: el catálogo sale de la BD canónica")
    db = Path(tmp) / "costos_canonico.db"
    _crear_bd(db, CONCEPTOS)
    previo = os.environ.get("PONTEM_COSTOS_DB")
    os.environ["PONTEM_COSTOS_DB"] = str(db)
    try:
        cli = ClienteCosteo(repo=tmp)
        check(cli.es_bd_viva, "el cliente está en modo BD viva")
        check(cli.db_path == db.resolve(), f"usa la BD de PONTEM_COSTOS_DB: {cli.db_path}")
        check(len(cli.todos()) == 3, f"lee los 3 conceptos de la vista ({len(cli.todos())})")
        check("BD canónica viva" in cli.descripcion_contrato(),
              f"descripción: {cli.descripcion_contrato()}")

        c = cli.por_clave("CIM-003")
        check(c is not None and abs(c["precio_unitario"] - 320.0) < 1e-9,
              f"por_clave trae el PU: {c}")

        # Sin API de Costeo importable, buscar cae al barrido en memoria.
        res = cli.buscar("muro de block", limite=5)
        claves = {r.get("clave") for r in res}
        check("CIM-003" in claves, f"buscar encuentra el concepto: {claves}")

        info = info_fuente_costos(tmp)
        check(info.get("modo") == "bd", f"info: modo bd ({info.get('modo')})")
        check(info.get("conceptos") == 3, f"info: 3 conceptos ({info.get('conceptos')})")
        check(info.get("version") == "1.2", f"info: esquema 1.2 ({info.get('version')})")
    finally:
        if previo is None:
            os.environ.pop("PONTEM_COSTOS_DB", None)
        else:
            os.environ["PONTEM_COSTOS_DB"] = previo


def test_env_manda(tmp):
    print("\n2. PONTEM_COSTOS_DB manda sobre el snapshot del repo")
    db = Path(tmp) / "viva.db"
    _crear_bd(db, CONCEPTOS)
    repo = Path(tmp) / "costeo_fake"
    (repo / "dist" / "contrato_costos" / "1.2.0").mkdir(parents=True)
    (repo / "dist" / "contrato_costos" / "1.2.0" / "catalogo_costos.json").write_text(
        '{"conceptos": [{"clave": "VIEJO", "descripcion": "snapshot viejo",'
        ' "unidad": "M2", "precio_unitario": 1.0}]}', encoding="utf-8")
    previo = os.environ.get("PONTEM_COSTOS_DB")
    os.environ["PONTEM_COSTOS_DB"] = str(db)
    try:
        cli = ClienteCosteo(repo=repo)
        check(cli.es_bd_viva, "con la variable definida gana la BD viva")
        check(len(cli.todos()) == 3, f"lee la BD, no el snapshot ({len(cli.todos())})")
    finally:
        if previo is None:
            os.environ.pop("PONTEM_COSTOS_DB", None)
        else:
            os.environ["PONTEM_COSTOS_DB"] = previo


def test_repo_vivo_sin_env(tmp):
    print("\n3. Sin variable: se usa <repo>/costos_canonico.db")
    repo = Path(tmp) / "costeo_repo"
    repo.mkdir()
    _crear_bd(repo / "costos_canonico.db", CONCEPTOS)
    previo = os.environ.pop("PONTEM_COSTOS_DB", None)
    try:
        check(ruta_bd_canonica(repo) == (repo / "costos_canonico.db").resolve(),
              "ruta_bd_canonica encuentra la BD viva del repo")
        cli = ClienteCosteo(repo=repo)
        check(cli.es_bd_viva, "modo BD viva sin variable de entorno")
        check(len(cli.todos()) == 3, f"conceptos: {len(cli.todos())}")
    finally:
        if previo is not None:
            os.environ["PONTEM_COSTOS_DB"] = previo


def test_sin_fuente(tmp):
    print("\n4. Sin BD y sin JSON: no disponible (no inventa catálogo)")
    previo = os.environ.pop("PONTEM_COSTOS_DB", None)
    try:
        vacio = Path(tmp) / "vacio"
        vacio.mkdir()
        cli = ClienteCosteo(repo=vacio)
        check(not cli.es_bd_viva, "no entra en modo BD")
        check(cli.todos() == [], "todos() vacío")
        check(info_fuente_costos(vacio) == {}, "info_fuente_costos vacío")
    finally:
        if previo is not None:
            os.environ["PONTEM_COSTOS_DB"] = previo


def main():
    print("=== PRUEBAS DEL MODELO VIVO DE COSTOS (B-25) ===")
    with tempfile.TemporaryDirectory() as tmp:
        test_modo_bd(tmp)
        test_env_manda(tmp)
        test_repo_vivo_sin_env(tmp)
        test_sin_fuente(tmp)

    print("\n" + "=" * 50)
    if FALLOS:
        print(f"FALLARON {len(FALLOS)} pruebas:")
        for f in FALLOS:
            print(f"  - {f}")
        return 1
    print("TODAS LAS PRUEBAS PASARON")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
