"""
test_proyectos_precios.py
=========================
Pruebas del registro de precios por proyecto y prioridad en Órdenes de Cambio
(`src/proyectos_precios.py`, B-46):

1. Registro compacto en `proyectos_precios.db` (nombre del proyecto + IDs
   canónicos de insumos/cuadrillas y conceptos usados con su costo pactado).
2. Consultas read-only `donde_se_uso_insumo` y `donde_se_uso_concepto`.
3. Guardrail absoluto: prohibido apuntar a `costos_canonico.db`.
4. Prioridad en Orden de Cambio:
   - Si en la BD canónica subió un insumo (`MAT-002` de $3.50 a $5.20) o un
     concepto (`CAT-001` de $500 a $650), la Orden de Cambio prioriza el precio
     pactado del proyecto base tanto en el workbench como en el `.xlsx` final.
   - Insumos nuevos no usados antes toman el precio actual de la BD canónica.
   - Una edición manual hecha hoy tiene máxima prioridad sobre el proyecto base.
   - Nunca se aplica precio de otra unidad (`KG` vs `TON`).
5. Encabezado de hoja `APU_*` imprime `Clave canónica:` en `C2:D2` y `Clave origen`
   en columna `G`.

Ejecutar:  python tests\\test_proyectos_precios.py
"""

from __future__ import annotations

import copy
import sys
import tempfile
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parents[1]
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))

from src.matcher import Matcher
from src.proyectos_precios import (
    DEFAULT_PROYECTOS_DB,
    ProyectosPreciosError,
    aplicar_precios_base_a_apu,
    donde_se_uso_concepto,
    donde_se_uso_insumo,
    eliminar_proyecto_registrado,
    listar_proyectos_registrados,
    obtener_precios_proyecto,
    registrar_proyecto_precios,
    ruta_proyectos_db,
)
from src.sesion_service import (
    actualizar_correccion,
    calcular_estado_sesion,
    exportar_entregables,
)
from src.validador import validar_libro
from src.workbench import tokens_resultados
from tests.fixtures import APU_CAT002, APUFake, CATALOGO, ClienteFake, ENTRADA, PROYECTO

FALLOS: list[str] = []


def check(cond: bool, msg: str):
    if cond:
        print(f"  [OK]   {msg}")
    else:
        print(f"  [FALLA] {msg}")
        FALLOS.append(msg)


def test_registro_trazabilidad_y_guardrail():
    print("\n1. Registro por proyecto, dónde se usó un insumo/concepto y guardrail")
    check(ruta_proyectos_db() == DEFAULT_PROYECTOS_DB.resolve(),
          f"ruta por defecto en datos_locales/proyectos_precios.db: {ruta_proyectos_db()}")

    cliente = ClienteFake()
    apu_prov = APUFake()
    resultados = Matcher(cliente=cliente).emparejar(ENTRADA)
    tokens = tokens_resultados(resultados)
    estado = calcular_estado_sesion(
        resultados, {}, tokens,
        cost_client=cliente, apu_provider=apu_prov, proyecto=PROYECTO,
    )

    with tempfile.TemporaryDirectory() as tmp:
        db = Path(tmp) / "proyectos_precios.db"
        reg = registrar_proyecto_precios(
            proyecto=PROYECTO,
            resultados=estado["resultados"],
            apus=estado["apus"],
            tokens=tokens,
            presupuesto_archivo="presupuesto_base.xlsx",
            ruta=db,
        )
        check(reg["ok"] and reg["proyecto_id"] == 1, f"proyecto registrado: {reg}")
        check(reg["insumos"] == 3, f"3 insumos/cuadrillas canónicos guardados: {reg['insumos']}")
        check(reg["conceptos"] == 3, f"3 conceptos canónicos guardados: {reg['conceptos']}")

        lista = listar_proyectos_registrados(db)
        check(len(lista) == 1 and lista[0]["nombre"] == PROYECTO["nombre"],
              f"listar_proyectos_registrados devuelve 1 obra: {lista}")

        usos_ins = donde_se_uso_insumo("MAT-002", db)
        check(len(usos_ins) == 1 and usos_ins[0]["costo_unitario"] == 3.5
              and usos_ins[0]["proyecto"] == PROYECTO["nombre"],
              f"donde_se_uso_insumo('MAT-002') resuelve obra y costo: {usos_ins}")

        usos_con = donde_se_uso_concepto("CAT-001", db)
        check(len(usos_con) == 1 and usos_con[0]["pu_pactado"] == 500.0,
              f"donde_se_uso_concepto('CAT-001') resuelve obra y PU: {usos_con}")

        # Guardrail: prohibido escribir en costos_canonico.db
        bloqueado = False
        try:
            registrar_proyecto_precios(
                proyecto=PROYECTO,
                resultados=estado["resultados"],
                apus=estado["apus"],
                tokens=tokens,
                ruta=Path(tmp) / "costos_canonico.db",
            )
        except ProyectosPreciosError:
            bloqueado = True
        check(bloqueado and not (Path(tmp) / "costos_canonico.db").exists(),
              "guardrail prohíbe escribir en costos_canonico.db")

        check(eliminar_proyecto_registrado(reg["proyecto_id"], db) is True,
              "eliminar_proyecto_registrado limpia el registro")
        check(listar_proyectos_registrados(db) == [], "lista queda vacía tras eliminar")


def test_orden_de_cambio_prioridad_y_unidad():
    print("\n2. Orden de Cambio: prioridad proyecto base > BD canónica, manual > proyecto base, misma unidad")
    with tempfile.TemporaryDirectory() as tmp:
        db = Path(tmp) / "proyectos_precios.db"

        # Obra original: MAT-002 = $3.50, MAT-001 = $20.48, CAT-001 = $500.00
        cliente_v1 = ClienteFake()
        apu_v1 = APUFake()
        res_v1 = Matcher(cliente=cliente_v1).emparejar(ENTRADA)
        toks_v1 = tokens_resultados(res_v1)
        est_v1 = calcular_estado_sesion(
            res_v1, {}, toks_v1,
            cost_client=cliente_v1, apu_provider=apu_v1, proyecto=PROYECTO,
        )
        reg = registrar_proyecto_precios(
            proyecto=PROYECTO,
            resultados=est_v1["resultados"],
            apus=est_v1["apus"],
            tokens=toks_v1,
            ruta=db,
        )
        precios_base = obtener_precios_proyecto(reg["proyecto_id"], db)

        # 3 meses después: suben precios en catálogo/canónica y aparece un insumo nuevo MAT-NEW
        cat_v2 = copy.deepcopy(CATALOGO)
        cat_v2[0]["precio_unitario"] = 650.0  # CAT-001 subió de $500 a $650
        apu_cat2_v2 = copy.deepcopy(APU_CAT002)
        apu_cat2_v2["insumos"][1]["costo"] = 5.20  # MAT-002 (cemento) subió de $3.50 a $5.20
        apu_cat2_v2["insumos"].append({
            "tipo": "material", "clave": "MAT-NEW",
            "descripcion": "Aditivo nuevo", "unidad": "LT",
            "cantidad": 2.0, "costo": 40.0, "total": 80.0,
        })
        cliente_v2 = ClienteFake(cat_v2)
        apu_v2 = APUFake({"CAT-002": apu_cat2_v2})

        res_v2 = Matcher(cliente=cliente_v2).emparejar(ENTRADA)
        toks_v2 = tokens_resultados(res_v2)

        # Orden de cambio SIN edición manual: hereda $3.50 en MAT-002, $500 en CAT-001, $40 en MAT-NEW
        est_oc = calcular_estado_sesion(
            res_v2, {}, toks_v2,
            cost_client=cliente_v2, apu_provider=apu_v2,
            proyecto=PROYECTO, precios_proyecto=precios_base,
        )
        ins_oc = est_oc["apus"]["CIM-02"]["insumos"]
        cemento = next(i for i in ins_oc if i["clave"] == "MAT-002")
        aditivo = next(i for i in ins_oc if i["clave"] == "MAT-NEW")
        check(abs(cemento["costo"] - 3.50) < 1e-6 and cemento.get("origen_costo") == "proyecto_base",
              f"MAT-002 conserva $3.50 pactado (no $5.20): {cemento}")
        check(abs(aditivo["costo"] - 40.0) < 1e-6 and aditivo.get("origen_costo") != "proyecto_base",
              f"MAT-NEW (nuevo) usa $40.00 de canónica: {aditivo}")
        res_cat1 = next(r for r in est_oc["resultados"] if r["clave_sugerida"] == "CAT-001")
        check(abs(float(res_cat1["pu_manual"]) - 500.0) < 1e-6,
              f"CAT-001 (sin APU) conserva $500 pactado (no $650): {res_cat1.get('pu_manual')}")

        # Edición manual de hoy ($4.00 en MAT-002) gana sobre proyecto base ($3.50)
        corr_hoy = actualizar_correccion({}, "CIM-02", lineas={"1": {"costo": 4.0}})
        est_manual = calcular_estado_sesion(
            res_v2, corr_hoy, toks_v2,
            cost_client=cliente_v2, apu_provider=apu_v2,
            proyecto=PROYECTO, precios_proyecto=precios_base,
        )
        cemento_man = next(i for i in est_manual["apus"]["CIM-02"]["insumos"] if i["clave"] == "MAT-002")
        check(abs(cemento_man["costo"] - 4.0) < 1e-6,
              f"edición manual de hoy ($4.00) gana sobre proyecto base: {cemento_man['costo']}")

        # Unidad distinta NO aplica precio del proyecto base (MAT-002 en TON != KG)
        apu_otra_uni = copy.deepcopy(APU_CAT002)
        apu_otra_uni["insumos"][1]["unidad"] = "TON"
        apu_otra_uni["insumos"][1]["costo"] = 3500.0
        apu_res_u = aplicar_precios_base_a_apu(apu_otra_uni, precios_base)
        check(abs(apu_res_u["insumos"][1]["costo"] - 3500.0) < 1e-6,
              "no cruza unidades distintas (TON vs KG)")

        # Exportar libro de Orden de Cambio y verificar:
        #   a) Insumos!E tiene $3.50 para MAT-002 (no $5.20),
        #   b) Hoja APU CIM-02 muestra Clave canónica = CAT-002 en C2:D2,
        #   c) Validador pasa con 0 errores.
        ent = exportar_entregables(
            ruta_plantilla=RAIZ / "plantillas" / "machote.xlsx",
            proyecto=PROYECTO,
            resultados=est_oc["resultados"],
            correcciones={},
            tokens=toks_v2,
            carpeta_salida=Path(tmp) / "salidas",
            apu_provider=apu_v2,
            usar_pu_oficial=False,
            generar_pdf=False,
            overrides_proyecto_base=est_oc["overrides_proyecto_base"],
            apus_efectivos=est_oc["apus"],
            registrar_proyecto=True,
            ruta_proyectos_db=db,
        )
        ruta_xlsx = Path(ent["xlsx"])
        check(ruta_xlsx.exists(), f"Excel de Orden de Cambio generado: {ruta_xlsx.name}")
        check(ent["proyecto_registrado"] is not None and ent["proyecto_registrado"]["proyecto_id"] == 2,
              f"Orden de Cambio registrada como revisión #2: {ent['proyecto_registrado']}")

        rep = validar_libro(str(ruta_xlsx), recalcular=False)
        check(rep["ok"], f"validador 0 errores en Orden de Cambio: {rep['errores']}")

        wb = openpyxl.load_workbook(ruta_xlsx)
        ws_ins = wb["Insumos"]
        costo_mat2_xlsx = next(
            (ws_ins.cell(row=r, column=5).value for r in range(5, ws_ins.max_row + 1)
             if str(ws_ins.cell(row=r, column=9).value or "").strip() == "MAT-002"),
            None,
        )
        check(costo_mat2_xlsx is not None and abs(float(costo_mat2_xlsx) - 3.50) < 1e-4,
              f"Insumos!E en Excel conserva $3.50 pactado para MAT-002: {costo_mat2_xlsx}")

        ws_apu = wb["CIM-02"]
        check(ws_apu["C2"].value == "Clave canónica:" and ws_apu["D2"].value == "CAT-002",
              f"Hoja APU escribe Clave canónica en C2:D2: {ws_apu['C2'].value!r} / {ws_apu['D2'].value!r}")
        wb.close()


def main():
    print("=== PRUEBAS DE PRECIOS POR PROYECTO / ÓRDENES DE CAMBIO (B-46) ===")
    test_registro_trazabilidad_y_guardrail()
    test_orden_de_cambio_prioridad_y_unidad()
    print("\n" + "=" * 55)
    if FALLOS:
        print(f"FALLARON {len(FALLOS)} pruebas:")
        for f in FALLOS:
            print(" -", f)
        return 1
    print("TODAS LAS PRUEBAS PASARON")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
