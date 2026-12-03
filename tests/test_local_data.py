"""
test_local_data.py
==================
Pruebas del aprendizaje local (B-18): aliases, conceptos LOCAL-xxxx y
precios locales con vigencia. No tocan el catálogo canónico.

Ejecutar:  python tests\\test_local_data.py
"""

import sys
import tempfile
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.local_data import (  # noqa: E402
    cargar_aliases,
    cargar_conceptos,
    cargar_precios,
    guardar_alias,
    guardar_concepto_local,
    guardar_precio,
    indice_aliases,
    indice_conceptos,
    precio_vigente,
    precios_vigentes,
    quitar_alias,
    resolver_alias,
)
from tests.fixtures import ClienteFake, matcher_de_prueba  # noqa: E402

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def test_alias_store(tmp):
    print("\n1. Guardar, resolver y borrar alias")
    archivo = Path(tmp) / "aliases.json"
    store, ok = guardar_alias("Muro de block", "M2", "CAT-001",
                              descripcion="Muro", ruta=archivo)
    check(ok, "el primer alias reporta cambio")
    check(len(indice_aliases(store)) == 1, "queda 1 alias")
    reg = resolver_alias(store, "  MURO de block ", "m²")
    check(reg and reg["clave"] == "CAT-001",
          f"resuelve texto/unidad normalizados: {reg}")

    _, ok2 = guardar_alias("Muro de block", "M2", "CAT-001", ruta=archivo)
    check(ok2, "actualizar el mismo alias vuelve a escribir (updated)")

    _, ok3 = quitar_alias("Muro de block", "M2", ruta=archivo)
    check(ok3 and not indice_aliases(cargar_aliases(archivo)),
          "borrar el alias deja el almacén vacío")


def test_alias_por_unidad(tmp):
    print("\n2. El mismo texto en otra unidad NO comparte alias")
    archivo = Path(tmp) / "aliases_unidad.json"
    guardar_alias("Acero de refuerzo", "KG", "CAT-001", ruta=archivo)
    store = cargar_aliases(archivo)
    check(resolver_alias(store, "Acero de refuerzo", "KG") is not None,
          "KG resuelve el alias")
    check(resolver_alias(store, "Acero de refuerzo", "TON") is None,
          "TON no toma el alias de KG")


def test_conceptos_locales(tmp):
    print("\n3. Conceptos locales LOCAL-xxxx persistentes")
    archivo = Path(tmp) / "conceptos.json"
    store, clave1 = guardar_concepto_local("Concreto hecho en obra", "M3",
                                           2500.0, ruta=archivo)
    check(clave1 == "LOCAL-0001", f"primer id local: {clave1}")
    _, clave2 = guardar_concepto_local("Acero estructural", "KG", 30.0,
                                       ruta=archivo)
    check(clave2 == "LOCAL-0002", f"segundo id local: {clave2}")

    _, clave1b = guardar_concepto_local("Concreto hecho en obra", "M3",
                                        2600.0, ruta=archivo)
    check(clave1b == clave1, "misma descripción+unidad actualiza el mismo LOCAL")
    reg = indice_conceptos(cargar_conceptos(archivo))[clave1]
    check(abs(reg["pu"] - 2600.0) < 1e-9, f"PU actualizado: {reg['pu']}")
    check(len(indice_conceptos(cargar_conceptos(archivo))) == 2,
          "no duplica conceptos locales")


def test_precios_vigencia(tmp):
    print("\n4. Precios locales con vigencia")
    archivo = Path(tmp) / "precios.json"
    hoy = date.today()
    guardar_precio("CAT-001", 555.0, desde=hoy.isoformat(), ruta=archivo)
    vigentes = precios_vigentes(cargar_precios(archivo), hoy)
    check(abs(vigentes.get("CAT-001", 0) - 555.0) < 1e-9,
          f"precio vigente aplicado: {vigentes}")

    ayer = (hoy - timedelta(days=1)).isoformat()
    manana = (hoy + timedelta(days=1)).isoformat()
    guardar_precio("CAT-002", 10.0, desde=manana, ruta=archivo)
    check("CAT-002" not in precios_vigentes(cargar_precios(archivo), hoy),
          "un precio que empieza mañana no está vigente hoy")

    guardar_precio("CAT-003", 20.0, hasta=ayer, ruta=archivo)
    check("CAT-003" not in precios_vigentes(cargar_precios(archivo), hoy),
          "un precio vencido ayer no está vigente hoy")
    check(precio_vigente({"desde": "", "hasta": ""}, hoy),
          "sin fechas se considera vigente")


def test_matcher_usa_alias(tmp):
    print("\n5. El Matcher usa el alias antes del fuzzy/IA")
    archivo = Path(tmp) / "aliases_match.json"
    guardar_alias("Trazo y nivelacion de terreno", "M2", "CAT-007",
                  ruta=archivo)
    m = matcher_de_prueba(umbral=55, piso=40,
                          aliases=indice_aliases(cargar_aliases(archivo)))
    r = m.emparejar([{"id": "A1", "concepto": "Trazo y nivelacion de terreno",
                      "unidad": "M2", "cantidad": 10}])[0]
    check(r["metodo"] == "alias", f"metodo alias (fue {r['metodo']})")
    check(r["clave_sugerida"] == "CAT-007",
          f"usa la clave del alias (fue {r['clave_sugerida']})")
    check(abs(r["pu_sugerido"] - 95.0) < 0.01,
          f"toma el PU del catálogo destino (fue {r['pu_sugerido']})")
    check(r["estado"] == "confirmado", f"estado confirmado (fue {r['estado']})")

    # Un alias con clave inexistente se ignora y deja aviso.
    archivo2 = Path(tmp) / "aliases_obsoleto.json"
    guardar_alias("Muro de block", "M2", "CAT-999", ruta=archivo2)
    m2 = matcher_de_prueba(umbral=55, piso=40,
                           aliases=indice_aliases(cargar_aliases(archivo2)))
    r2 = m2.emparejar([{"id": "A2", "concepto": "Muro de block",
                        "unidad": "M2", "cantidad": 1}])[0]
    check(r2["metodo"] != "alias", f"no aplica alias obsoleto (fue {r2['metodo']})")
    check("CAT-999" in (r2.get("aviso") or ""),
          f"avisa del alias obsoleto: {r2.get('aviso')}")


def test_matcher_usa_concepto_local(tmp):
    print("\n6. El Matcher reutiliza un concepto LOCAL-xxxx")
    archivo_c = Path(tmp) / "conceptos_match.json"
    archivo_a = Path(tmp) / "aliases_local.json"
    _, clave = guardar_concepto_local("Andamio tubular renta mensual", "M2",
                                      120.0, ruta=archivo_c)
    guardar_alias("Andamio tubular renta mensual", "M2", clave,
                  ruta=archivo_a)
    m = matcher_de_prueba(
        umbral=55, piso=40,
        aliases=indice_aliases(cargar_aliases(archivo_a)),
        locales=indice_conceptos(cargar_conceptos(archivo_c)),
    )
    r = m.emparejar([{"id": "L1", "concepto": "Andamio tubular renta mensual",
                      "unidad": "M2", "cantidad": 5}])[0]
    check(r["clave_sugerida"] == clave, f"clave local {clave} (fue {r['clave_sugerida']})")
    check(abs(r["pu_sugerido"] - 120.0) < 1e-9,
          f"PU del concepto local (fue {r['pu_sugerido']})")
    check(r["metodo"] == "alias", f"metodo alias (fue {r['metodo']})")


def test_alias_no_cambia_unidad(tmp):
    print("\n7. Un alias no aplica el precio de otra unidad")
    archivo = Path(tmp) / "aliases_unidad_destino.json"
    # Se guarda el alias para KG, pero apunta a CAT-004 (TON): debe ignorarse.
    guardar_alias("Acero de refuerzo fy=4200", "KG", "CAT-004", ruta=archivo)
    m = matcher_de_prueba(umbral=55, piso=40,
                          aliases=indice_aliases(cargar_aliases(archivo)))
    r = m.emparejar([{"id": "U1", "concepto": "Acero de refuerzo fy=4200",
                      "unidad": "KG", "cantidad": 100}])[0]
    check(r["metodo"] != "alias", f"no aplica alias entre unidades (fue {r['metodo']})")
    check(r.get("clave_sugerida") != "CAT-004",
          f"no toma el precio de TON: {r.get('clave_sugerida')}")
    check("otra unidad" in (r.get("aviso") or ""),
          f"avisa del conflicto de unidad: {r.get('aviso')}")


def main():
    print("=== PRUEBAS DE APRENDIZAJE LOCAL (B-18) ===")
    with tempfile.TemporaryDirectory() as tmp:
        test_alias_store(tmp)
        test_alias_por_unidad(tmp)
        test_conceptos_locales(tmp)
        test_precios_vigencia(tmp)
        test_matcher_usa_alias(tmp)
        test_matcher_usa_concepto_local(tmp)
        test_alias_no_cambia_unidad(tmp)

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
