"""
test_retorno_costeo.py
======================
Pruebas del exportador de propuestas (B-13/B-20). Verifican que el borrador
local se arma y valida, y que jamás escribe fuera de la carpeta indicada.

Ejecutar:  python tests\\test_retorno_costeo.py
"""

import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.retorno_costeo import (  # noqa: E402
    construir_propuesta,
    exportar_propuesta,
    leer_propuesta_desde_xlsx,
    resumen_propuesta,
    validar_propuesta,
)
from src.workbench import tokens_resultados  # noqa: E402
from tests.fixtures import (  # noqa: E402
    APU_CAT002,
    ENTRADA,
    PROYECTO,
    matcher_de_prueba,
)

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def _caso():
    resultados = matcher_de_prueba(umbral=55, piso=40).emparejar(ENTRADA)
    tokens = tokens_resultados(resultados)
    apus = {tokens[1]: APU_CAT002}
    correcciones = {
        tokens[0]: {"pu_manual": 600.0},
        tokens[1]: {"lineas": {"0": {"cantidad": 60.0, "costo": 21.0},
                               "2": {"costo": 2500.0}}},
        tokens[2]: {"clave": "LOCAL-0001", "estado": "manual",
                    "descripcion": "Excavacion especial con acarreo",
                    "unidad": "M3", "pu_manual": 250.0},
    }
    return resultados, tokens, apus, correcciones


def test_construir():
    print("\n1. Construir el payload de propuesta")
    resultados, tokens, apus, correcciones = _caso()
    payload = construir_propuesta(resultados, tokens, correcciones, apus,
                                  PROYECTO, origen="test",
                                  presupuesto="entrada.xlsx")
    check(payload["meta"]["estado"] == "borrador", "estado borrador")
    check(payload["meta"]["formato"] == "pontem-propuesta-costeo",
          f"formato: {payload['meta']['formato']}")
    check("v1.3" in payload["meta"]["contrato_destino"],
          f"declara contrato destino: {payload['meta']['contrato_destino']}")

    tipos = {(c["tipo"], c["clave"]) for c in payload["conceptos"]}
    check(("actualizacion_precio", "CAT-001") in tipos,
          f"incluye actualización de precio: {tipos}")
    check(("actualizacion_apu", "CAT-002") in tipos,
          f"incluye actualización de APU: {tipos}")
    check(("alta", "LOCAL-0001") in tipos,
          f"incluye alta del concepto local: {tipos}")

    ins = {i["clave"]: i for i in payload["insumos"]}
    check("MAT-001" in ins, f"incluye insumo corregido: {list(ins)}")
    check(abs(ins["MAT-001"]["costo_propuesto"] - 21.0) < 1e-9,
          f"costo propuesto del insumo: {ins.get('MAT-001')}")

    cuad = {c["clave"]: c for c in payload["cuadrillas"]}
    check("1A1P" in cuad, f"incluye cuadrilla corregida: {list(cuad)}")
    check(abs(cuad["1A1P"]["jornal_propuesto"] - 2500.0) < 1e-9,
          f"jornal propuesto: {cuad.get('1A1P')}")

    errores = validar_propuesta(payload)
    check(not errores, f"payload válido: {errores}")


def test_exportar_idempotente(tmp):
    print("\n2. Exportar es idempotente y local")
    resultados, tokens, apus, correcciones = _caso()
    payload = construir_propuesta(resultados, tokens, correcciones, apus,
                                  PROYECTO, origen="test")
    destino = Path(tmp) / "propuestas"
    ruta1 = exportar_propuesta(payload, destino)
    ruta2 = exportar_propuesta(payload, destino)
    check(ruta1 == ruta2, f"mismo payload -> mismo archivo: {ruta1.name}")
    check(ruta1.exists(), "el JSON existe")
    data = json.loads(ruta1.read_text(encoding="utf-8"))
    check(data["meta"]["estado"] == "borrador", "el JSON conserva el estado")
    check(len(list(destino.glob("*.json"))) == 1, "no duplica archivos")

    resumen = resumen_propuesta(data)
    check(resumen["conceptos"] == 3, f"resumen de conceptos: {resumen}")
    check(resumen["insumos"] >= 1, f"resumen de insumos: {resumen}")
    check(resumen["cuadrillas"] >= 1, f"resumen de cuadrillas: {resumen}")


def test_validacion(tmp):
    print("\n3. Validación antes de escribir")
    malo = {"meta": {"formato": "", "version": "", "estado": "", "fecha": "",
                     "origen": ""},
            "conceptos": [{"tipo": "raro", "clave": "", "descripcion": "",
                           "unidad": "", "pu_propuesto": -1}]}
    errores = validar_propuesta(malo)
    check(len(errores) >= 6, f"acumula errores: {len(errores)}")
    try:
        exportar_propuesta(malo, Path(tmp) / "no_debe_crearse")
        creado = True
    except ValueError:
        creado = False
    check(not creado, "un payload inválido no se escribe")
    check(not (Path(tmp) / "no_debe_crearse").exists(),
          "no se crea la carpeta para un payload inválido")


def test_leer_desde_xlsx(tmp):
    print("\n4. Leer la propuesta desde el .xlsx ya editado")
    from tests.fixtures import construir_de_prueba

    carpeta = Path(tmp) / "salida"
    carpeta.mkdir(parents=True, exist_ok=True)
    ruta, _res, _m = construir_de_prueba(carpeta, incluir_revision=True)
    check(Path(ruta).exists(), f"se construyó el libro: {ruta}")

    payload = leer_propuesta_desde_xlsx(
        ruta, proyecto={"nombre": "OBRA TEST"}, origen="xlsx",
        presupuesto="presupuesto.xlsx")
    errores = validar_propuesta(payload)
    check(not errores, f"payload válido: {errores}")

    claves = {c["clave"] for c in payload["conceptos"]}
    check("CAT-002" in claves, f"incluye el concepto con APU: {claves}")

    ins = {i["clave"]: i for i in payload["insumos"]}
    check("MAT-001" in ins, f"incluye insumos: {list(ins)}")
    check(abs(ins.get("MAT-001", {}).get("costo_propuesto", 0) - 20.48) < 1e-6,
          f"costo del insumo: {ins.get('MAT-001')}")

    cuad = {c["clave"]: c for c in payload["cuadrillas"]}
    check("1A1P" in cuad, f"incluye cuadrillas: {list(cuad)}")
    check(abs(cuad.get("1A1P", {}).get("jornal_propuesto", 0) - 2317.42) < 1e-6,
          f"jornal de la cuadrilla: {cuad.get('1A1P')}")

    check(payload["meta"]["origen"] == "xlsx", f"procedencia: {payload['meta']}")
    check(payload["meta"]["estado"] == "borrador", "estado borrador")

    destino = exportar_propuesta(payload, ruta_destino=Path(tmp) / "prop.json")
    check(destino.exists(), f"se exportó a la ruta pedida: {destino}")
    check(destino.suffix == ".json", "la ruta conserva la extensión .json")


def main():
    print("=== PRUEBAS DE PROPUESTAS A COSTEO (B-13/B-20) ===")
    test_construir()
    with tempfile.TemporaryDirectory() as tmp:
        test_exportar_idempotente(tmp)
        test_validacion(tmp)
        test_leer_desde_xlsx(tmp)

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
