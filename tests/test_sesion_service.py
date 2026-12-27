"""
test_sesion_service.py
======================
Pruebas de la capa de servicios UI-agnóstica (`src/sesion_service.py`, B-40).

Verifica que el flujo completo (análisis, re-comparación, correcciones,
edición de APU, propuestas locales y exportación) funcione sin Streamlit.

Ejecutar:  python tests\\test_sesion_service.py
"""

import sys
import tempfile
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.sesion_service import (  # noqa: E402
    actualizar_correccion,
    analizar_bytes_entrada,
    calcular_estado_sesion,
    cargar_sesion_proyecto,
    componentes_desde_df,
    df_componentes_apu,
    eliminar_proyecto_reciente,
    exportar_entregables,
    generar_borrador_propuesta,
    guardar_apu_en_correcciones,
    guardar_sesion_proyecto,
    limpiar_proyectos_recientes,
    lineas_desde_tabla_apu,
    listar_proyectos_recientes,
    recomparar_sesion,
    registrar_proyecto_reciente,
)
from tests.fixtures import APUFake, ClienteFake, ENTRADA, PROYECTO, RAIZ  # noqa: E402

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def _crear_xlsx_bytes() -> bytes:
    with tempfile.TemporaryDirectory() as tmp:
        ruta = Path(tmp) / "entrada.xlsx"
        pd.DataFrame(ENTRADA).to_excel(ruta, index=False)
        return ruta.read_bytes()


def test_flujo_completo_sin_streamlit():
    print("\n1. Análisis, estado derivado, correcciones y exportación vía sesion_service")
    pasos = []
    res = analizar_bytes_entrada(
        _crear_xlsx_bytes(),
        cost_client=ClienteFake(),
        apu_provider=APUFake(),
        on_paso=pasos.append,
    )
    check(len(res["conceptos"]) == 3, f"3 conceptos leídos: {len(res['conceptos'])}")
    check(len(res["tokens"]) == 3, f"3 tokens: {res['tokens']}")
    check(bool(pasos), f"reporta pasos de avance: {len(pasos)}")

    # Corrección inmutable + estado derivado
    corr = actualizar_correccion(res["correcciones"], "CIM-01", pu_manual=600.0)
    check("CIM-01" not in res["correcciones"], "no muta el dict de correcciones previo")
    estado = calcular_estado_sesion(
        res["resultados"], corr, res["tokens"],
        cost_client=res["cost_client"], apu_provider=res["apu_provider"],
        proyecto=PROYECTO, usar_pu_oficial=False,
    )
    check(estado["totales"]["gran_total"] > 0,
          f"totales calculados: {estado['totales']['gran_total']:.2f}")
    check("CIM-02" in estado["apus_originales"] and "CIM-02" in estado["apus"],
          "conserva apus_originales separados de apus con overrides")

    # Edición y reversión de líneas APU contra el APU original
    apu_orig = estado["apus_originales"]["CIM-02"]
    from src.workbench import tabla_desglose
    df_apu = tabla_desglose(apu_orig, PROYECTO)
    df_apu.loc[0, "Costo unit."] = 99.0
    lineas = lineas_desde_tabla_apu(df_apu, apu_orig)
    check("0" in lineas and lineas["0"]["costo"] == 99.0, f"detecta override: {lineas}")
    # Revertir al costo original limpia el override
    df_apu.loc[0, "Costo unit."] = float(apu_orig["insumos"][0]["costo"])
    lineas_rev = lineas_desde_tabla_apu(df_apu, apu_orig)
    check(lineas_rev == {}, f"revertir al original limpia el override: {lineas_rev}")

    corr2 = guardar_apu_en_correcciones(corr, "CIM-02", lineas, usar_pu=False, pu=0.0)
    check(corr2["CIM-02"]["lineas"] == lineas, "guarda lineas en correcciones")

    # Re-comparar conserva correcciones
    recomp = recomparar_sesion(res["conceptos"], res["cost_client"], corr2)
    check(recomp["correcciones"].get("CIM-01", {}).get("pu_manual") == 600.0,
          "recomparar conserva correcciones previas")

    # Propuesta local y exportación Excel (sin PDF COM)
    with tempfile.TemporaryDirectory() as tmp:
        prop = generar_borrador_propuesta(
            resultados=estado["resultados"],
            resultados_base=res["resultados"],
            tokens=res["tokens"],
            correcciones=corr2,
            apu_provider=res["apu_provider"],
            proyecto=PROYECTO,
            presupuesto="entrada.xlsx",
            carpeta=Path(tmp) / "propuestas",
        )
        check(prop["ok"] and Path(prop["ruta"]).exists(),
              f"borrador JSON generado: {prop}")

        exp = exportar_entregables(
            ruta_plantilla=RAIZ / "plantillas" / "machote.xlsx",
            proyecto=PROYECTO,
            resultados=estado["resultados"],
            correcciones=corr2,
            tokens=res["tokens"],
            carpeta_salida=Path(tmp) / "salidas",
            apu_provider=res["apu_provider"],
            usar_pu_oficial=False,
            generar_pdf=False,
        )
        check(Path(exp["xlsx"]).exists(), f"Excel exportado: {exp['xlsx']}")


def test_conversion_componentes_apu():
    print("\n2. Conversión tabular de componentes PU_LAB (sin Streamlit)")
    orig = [
        {"tipo": "material", "clave": "MAT-1", "descripcion": "Cemento",
         "unidad": "kg", "modo_cantidad": "cantidad", "cantidad": 10.0,
         "rendimiento": None, "factor_desperdicio": 0.03, "confianza": 0.9},
        {"tipo": "mano_obra", "clave": "MO-1", "descripcion": "Cuadrilla",
         "unidad": "jor", "modo_cantidad": "rendimiento", "cantidad": None,
         "rendimiento": 12.0, "factor_desperdicio": 0.0, "confianza": 0.85},
    ]
    df = df_componentes_apu(orig)
    check(len(df) == 2, f"DataFrame con 2 filas: {len(df)}")
    df.loc[0, "cantidad"] = 12.5
    vuelta = componentes_desde_df(df, orig)
    check(len(vuelta) == 2 and vuelta[0]["cantidad"] == 12.5
          and vuelta[0]["rendimiento"] is None,
          f"componente cantidad convertido: {vuelta[0]}")
    check(vuelta[1]["cantidad"] is None and vuelta[1]["rendimiento"] == 12.0,
          f"componente rendimiento convertido: {vuelta[1]}")


def test_persistencia_sesion_y_recientes():
    print("\n3. Guardar / cargar sesión de proyecto (.pontem.json) y recientes")
    res = analizar_bytes_entrada(
        _crear_xlsx_bytes(),
        cost_client=ClienteFake(),
        apu_provider=APUFake(),
    )
    corr = actualizar_correccion(res["correcciones"], "CIM-01", pu_manual=777.0)
    with tempfile.TemporaryDirectory() as tmp:
        ruta_ses = Path(tmp) / "obra_demo"
        guardada = guardar_sesion_proyecto(
            ruta_ses,
            proyecto=PROYECTO,
            archivo_entrada=Path(tmp) / "entrada.xlsx",
            usar_pu_oficial=True,
            conceptos=res["conceptos"],
            resultados_base=res["resultados"],
            tokens=res["tokens"],
            correcciones=corr,
            apu_borradores={"CIM-01": {"borrador_codigo": "BR-1", "estado": "aprobado"}},
        )
        check(str(guardada).endswith(".pontem.json") and guardada.exists(),
              f"sesión guardada con extensión .pontem.json: {guardada.name}")
        cargada = cargar_sesion_proyecto(guardada)
        check(cargada["proyecto"]["nombre"] == PROYECTO["nombre"],
              "restaura datos del proyecto")
        check(cargada["correcciones"]["CIM-01"]["pu_manual"] == 777.0,
              "restaura correcciones de sesión")
        check(cargada["usar_pu_oficial"] is True,
              "restaura modo de PU")
        check(cargada["apu_borradores"]["CIM-01"]["borrador_codigo"] == "BR-1",
              "restaura borradores Apu")

        idx = Path(tmp) / "recientes.json"
        registrar_proyecto_reciente(guardada, nombre="Obra Demo", cliente="ACME", ruta_indice=idx)
        registrar_proyecto_reciente(guardada, nombre="Obra Demo v2", cliente="ACME", ruta_indice=idx)
        recs = listar_proyectos_recientes(ruta_indice=idx)
        check(len(recs) == 1 and recs[0]["nombre"] == "Obra Demo v2",
              f"recientes deduplica por ruta y promueve el más reciente: {recs}")
        eliminar_proyecto_reciente(guardada, ruta_indice=idx)
        check(listar_proyectos_recientes(ruta_indice=idx) == [],
              "eliminar_proyecto_reciente quita el elemento")
        registrar_proyecto_reciente(guardada, nombre="Obra Demo", ruta_indice=idx)
        limpiar_proyectos_recientes(ruta_indice=idx)
        check(listar_proyectos_recientes(ruta_indice=idx) == [],
              "limpiar_proyectos_recientes vacía el historial")


def main():
    print("=== PRUEBAS DE SESION_SERVICE (B-40) ===")
    test_flujo_completo_sin_streamlit()
    test_conversion_componentes_apu()
    test_persistencia_sesion_y_recientes()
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
