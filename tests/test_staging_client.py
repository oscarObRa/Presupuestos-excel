"""
test_staging_client.py
======================
Pruebas del cliente de staging SQL (`src/staging_client.py`, Fase 2).

Verifica:
- Creación de `propuesta_costeo` en `costos_staging.db`.
- Bloqueo absoluto de escritura sobre `costos_canonico.db`.
- Rechazo de borradores que no estén en estado `aprobado`.
- Idempotencia por `(borrador_codigo, payload_hash)`.
- Lectura read-only (`listar_propuestas_staging`, `obtener_estado_staging`).
- Integración vía `sesion_service.promover_borrador_a_staging`.

Ejecutar:  python tests\\test_staging_client.py
"""

import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.staging_client import (  # noqa: E402
    DEFAULT_STAGING_DB,
    StagingError,
    listar_propuestas_staging,
    obtener_estado_staging,
    registrar_propuesta_staging,
    ruta_staging_db,
)
from src.sesion_service import promover_borrador_a_staging  # noqa: E402

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def test_staging_basico_e_idempotencia(tmp):
    print("\n1. Registro atómico, idempotencia y lectura read-only")
    db = Path(tmp) / "costos_staging.db"
    payload = {
        "concepto": "Muro de tablaroca 1/2 pulg",
        "unidad": "m2",
        "componentes": [{"tipo": "material", "clave": "MAT-1", "cantidad": 1.05}],
    }
    r1 = registrar_propuesta_staging(
        borrador_codigo="BR-001",
        clave_concepto="PRE-0001",
        estado_borrador="aprobado",
        payload=payload,
        aprobado_por_lab="Ing. Test",
        ruta=db,
    )
    check(r1["ok"] and not r1["duplicado"] and r1["estado_costeo"] == "pendiente",
          f"primer registro insertado: {r1}")

    r2 = registrar_propuesta_staging(
        borrador_codigo="BR-001",
        clave_concepto="PRE-0001",
        estado_borrador="aprobado",
        payload=payload,
        aprobado_por_lab="Ing. Test",
        ruta=db,
    )
    check(r2["ok"] and r2["duplicado"] and r2["id"] == r1["id"],
          f"mismo payload es idempotente (no duplica): {r2}")

    lista = listar_propuestas_staging(ruta=db, estado="pendiente")
    check(len(lista) == 1 and lista[0]["borrador_codigo"] == "BR-001",
          f"listar_propuestas_staging devuelve 1 fila: {lista}")

    est = obtener_estado_staging("BR-001", ruta=db)
    check(est is not None and est["clave_concepto"] == "PRE-0001",
          f"obtener_estado_staging resuelve BR-001: {est}")


def test_guardrails_staging(tmp):
    print("\n2. Guardrails: bloquea no aprobados y bloquea costos_canonico.db")
    db_staging = Path(tmp) / "costos_staging.db"
    db_canonica = Path(tmp) / "costos_canonico.db"

    bloqueo_estado = False
    try:
        registrar_propuesta_staging(
            borrador_codigo="BR-002",
            clave_concepto="PRE-0002",
            estado_borrador="borrador_ia",
            payload={"componentes": []},
            ruta=db_staging,
        )
    except StagingError:
        bloqueo_estado = True
    check(bloqueo_estado, "rechaza borradores en estado borrador_ia")

    bloqueo_canonica = False
    try:
        registrar_propuesta_staging(
            borrador_codigo="BR-003",
            clave_concepto="PRE-0003",
            estado_borrador="aprobado",
            payload={"componentes": []},
            ruta=db_canonica,
        )
    except StagingError:
        bloqueo_canonica = True
    check(bloqueo_canonica, "prohíbe escribir en costos_canonico.db")
    check(not db_canonica.exists(), "no crea archivo costos_canonico.db")


def test_promover_desde_sesion_service(tmp):
    print("\n3. Integración con sesion_service.promover_borrador_a_staging")
    db = Path(tmp) / "costos_staging.db"
    datos = {
        "borrador_codigo": "BR-010",
        "clave_concepto": "PRE-0010",
        "estado": "aprobado",
        "payload": {"componentes": [{"tipo": "material", "clave": "M-1", "cantidad": 2}]},
    }
    res = promover_borrador_a_staging(
        datos, aprobado_por="Ing. Obra", staging_db=db, usar_cli_apu=False
    )
    check(res["ok"] and res["estado_staging"] == "en_staging",
          f"promueve aprobado vía staging_client: {res}")

    datos_no = dict(datos, estado="en_revision")
    res_no = promover_borrador_a_staging(
        datos_no, aprobado_por="Ing. Obra", staging_db=db, usar_cli_apu=False
    )
    check(not res_no["ok"], f"rechaza borrador en_revision: {res_no}")


def test_ruta_default_en_este_repo():
    print("\n0. Ruta por defecto en datos_locales/costos_staging.db (sin variable de Windows)")
    previo = os.environ.pop("PONTEM_STAGING_DB", None)
    try:
        r = ruta_staging_db()
        check(r == DEFAULT_STAGING_DB.resolve(), f"usa datos_locales/costos_staging.db: {r}")
        check(r.parent.name == "datos_locales" and r.name == "costos_staging.db",
              f"vive en datos_locales/ del repo: {r}")
    finally:
        if previo is not None:
            os.environ["PONTEM_STAGING_DB"] = previo


def main():
    print("=== PRUEBAS DE STAGING SQL (Fase 2) ===")
    test_ruta_default_en_este_repo()
    with tempfile.TemporaryDirectory() as tmp:
        test_staging_basico_e_idempotencia(tmp)
        test_guardrails_staging(tmp)
        test_promover_desde_sesion_service(tmp)
    print("\n" + "=" * 50)
    if FALLOS:
        print(f"FALLARON {len(FALLOS)} pruebas:")
        for f in FALLOS:
            print(" -", f)
        return 1
    print("TODAS LAS PRUEBAS PASARON")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
