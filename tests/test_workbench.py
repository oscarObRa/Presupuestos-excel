"""
test_workbench.py
=================
Pruebas del workbench de revisión (rama feature/workbench-revision):

- Correcciones de clave / cantidad / descripción / estado / PU manual.
- Fusión de lo editado en la tabla al dict de correcciones.
- Cálculo del PU que verá el Presupuesto (oficial vs APU vivo).
- Overrides del desglose de APU y su propagación al Excel.
- Vista previa del libro (sin exportarlo) y lectura de sus hojas.

Ejecutar:  python tests\\test_workbench.py
"""

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl  # noqa: E402

from tests.fixtures import (  # noqa: E402
    APUFake,
    PROYECTO,
    ClienteFake,
    ENTRADA,
    matcher_de_prueba,
)
from src.workbench import (  # noqa: E402
    aplicar_correcciones,
    aplicar_lineas_apu,
    cargar_apus,
    calcular_pu_apu,
    construir_vista_previa,
    es_pendiente,
    estado_grupo,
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
from src.llm import ClienteLLM  # noqa: E402

RAIZ = Path(__file__).resolve().parents[1]
PLANTILLA = RAIZ / "plantillas" / "machote.xlsx"

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def _base():
    resultados = matcher_de_prueba(ClienteFake()).emparejar(ENTRADA)
    tokens = tokens_resultados(resultados)
    apus = cargar_apus(resultados, tokens, APUFake())
    return resultados, tokens, apus


# ---------------------------------------------------------------------------
# 1. Correcciones
# ---------------------------------------------------------------------------

def test_correcciones_basicas():
    print("\n1. Las correcciones modifican la copia, no el resultado original")
    resultados, tokens, _ = _base()
    original = resultados[0]["clave_sugerida"]

    correcciones = {
        "CIM-01": {"clave": "CAT-005", "estado": "confirmado"},
        "CIM-02": {"cantidad": 250},
        "CIM-03": {"clave": "", "estado": "manual", "pu_manual": 1000.0,
                   "descripcion": "Concepto capturado a mano",
                   "unidad": "PZA"},
    }
    corregidos = aplicar_correcciones(resultados, correcciones, tokens,
                                      cliente=ClienteFake(), apu_provider=APUFake())
    r1 = next(r for r in corregidos if r["id_entrada"] == "CIM-01")
    r2 = next(r for r in corregidos if r["id_entrada"] == "CIM-02")
    r3 = next(r for r in corregidos if r["id_entrada"] == "CIM-03")

    check(resultados[0]["clave_sugerida"] == original,
          "el resultado original conserva su clave (no se muta)")
    check(r1["clave_sugerida"] == "CAT-005", f"CIM-01 cambia a CAT-005: {r1['clave_sugerida']}")
    check(r1["unidad_sugerida"] == "M3", f"CIM-01 toma la unidad del catálogo: {r1['unidad_sugerida']}")
    check(abs(r1["pu_sugerido"] - 149.69) < 0.01,
          f"CIM-01 toma el PU del catálogo: {r1['pu_sugerido']}")
    check(abs(r2["cantidad"] - 250) < 1e-9, f"CIM-02 cambia cantidad: {r2['cantidad']}")
    check(r3["estado"] == "manual", f"CIM-03 queda manual: {r3['estado']}")
    check(r3["clave_sugerida"] == "MANUAL",
          f"un concepto manual recibe la clave MANUAL: {r3['clave_sugerida']}")
    check(abs(r3["pu_manual"] - 1000.0) < 1e-9, f"PU manual aplicado: {r3['pu_manual']}")
    check(r3["descripcion_sugerida"] == "Concepto capturado a mano",
          f"descripción manual aplicada: {r3['descripcion_sugerida']}")

    resumen = resumen_estados(corregidos)
    check(resumen["total"] == 3, f"el resumen cuenta 3 conceptos: {resumen}")
    check(resumen["por_estado"]["manual"] == 1,
          f"el resumen cuenta 1 manual: {resumen['por_estado']}")


def test_quitar_match():
    print("\n2. 'Quitar match' deja el concepto sin clave y en $0")
    resultados, tokens, apus = _base()
    correcciones = {"CIM-02": {"clave": "", "estado": "sin_match"}}
    corregidos = aplicar_correcciones(resultados, correcciones, tokens,
                                      cliente=ClienteFake(), apu_provider=APUFake())
    r2 = next(r for r in corregidos if r["id_entrada"] == "CIM-02")
    check(r2["clave_sugerida"] == "", f"clave vacía: {r2['clave_sugerida']!r}")
    check(r2["estado"] == "sin_match", f"estado sin_match: {r2['estado']}")
    apus2 = cargar_apus(corregidos, tokens, APUFake())
    check("CIM-02" not in apus2, "sin match no carga APU")
    df, totales = tabla_presupuesto(corregidos, tokens, PROYECTO, apus2)
    fila = df[df["Id"] == "CIM-02"].iloc[0]
    check(fila["PU"] == 0, f"PU $0: {fila['PU']}")


# ---------------------------------------------------------------------------
# 3. Fusión de la edición del data_editor
# ---------------------------------------------------------------------------

def test_fusionar_edicion():
    print("\n3. Lo editado en la tabla se vuelca al dict de correcciones")
    resultados, tokens, apus = _base()
    df = tabla_revision(resultados, tokens, apus, PROYECTO)

    df.loc["CIM-01", "cantidad"] = 123.0
    df.loc["CIM-01", "estado"] = "dudoso"
    df.loc["CIM-02", "pu_manual"] = 99.5
    df.loc["CIM-03", "descripcion"] = "Texto corregido en el workbench"

    correcciones, hubo = fusionar_edicion(resultados, {}, tokens, df)
    check(hubo, "se detectaron cambios")
    check(abs(correcciones["CIM-01"]["cantidad"] - 123.0) < 1e-9,
          f"cantidad guardada: {correcciones.get('CIM-01')}")
    check(abs(correcciones["CIM-02"]["pu_manual"] - 99.5) < 1e-9,
          f"PU manual guardado: {correcciones.get('CIM-02')}")
    check(correcciones["CIM-01"]["estado"] == "dudoso",
          f"estado guardado: {correcciones.get('CIM-01')}")
    check(correcciones["CIM-03"]["descripcion"] == "Texto corregido en el workbench",
          f"descripción guardada: {correcciones.get('CIM-03')}")

    # Volver a fusionar la misma tabla no debe acumular cambios.
    correcciones2, hubo2 = fusionar_edicion(resultados, correcciones, tokens, df)
    check(not hubo2, "una segunda pasada no reporta cambios (idempotente)")
    check(correcciones2 == correcciones, "las correcciones no se duplican")


# ---------------------------------------------------------------------------
# 4. PU efectivo: oficial vs APU vivo
# ---------------------------------------------------------------------------

def test_pu_efectivo():
    print("\n4. El PU de la vista respeta el modo oficial / APU vivo")
    resultados, tokens, apus = _base()

    df_of, _ = tabla_presupuesto(resultados, tokens, PROYECTO, apus,
                                 usar_pu_oficial=True)
    fila = df_of[df_of["Id"] == "CIM-02"].iloc[0]
    check(abs(fila["PU"] - 350.0) < 0.01,
          f"modo oficial cotiza 350: {fila['PU']}")

    df_apu, _ = tabla_presupuesto(resultados, tokens, PROYECTO, apus,
                                  usar_pu_oficial=False)
    fila = df_apu[df_apu["Id"] == "CIM-02"].iloc[0]
    esperado = calcular_pu_apu(apus["CIM-02"], PROYECTO)
    check(abs(fila["PU"] - esperado) < 0.01,
          f"modo APU cotiza el recalculado ({esperado:.2f}): {fila['PU']}")
    check(abs(esperado - 350.0) > 1,
          "el PU recalculado difiere del oficial (es el caso que motiva el workbench)")

    # Un PU manual manda en ambos modos.
    corregidos = aplicar_correcciones(resultados, {"CIM-02": {"pu_manual": 777.0}},
                                      tokens, cliente=ClienteFake(), apu_provider=APUFake())
    df_m, _ = tabla_presupuesto(corregidos, tokens, PROYECTO, apus, usar_pu_oficial=True)
    check(abs(df_m[df_m["Id"] == "CIM-02"].iloc[0]["PU"] - 777.0) < 0.01,
          "el PU manual manda sobre el oficial")


def test_totales():
    print("\n5. B-28: APU incluye Financiamiento y Presupuesto solo suma Subtotal -> IVA -> Gran Total")
    resultados, tokens, apus = _base()
    # Verificar que calcular_pu_apu integra CD + Ind + Fin + Util
    from src.workbench import calcular_cd_apu
    apu = apus["CIM-02"]
    cd_apu = calcular_cd_apu(apu, PROYECTO)
    ci_apu = cd_apu * (PROYECTO["indirectos_campo"] + PROYECTO["indirectos_oficina"])
    fin_apu = (cd_apu + ci_apu) * PROYECTO.get("financiamiento", 0.0135)
    util_apu = (cd_apu + ci_apu + fin_apu) * PROYECTO["utilidad"]
    pu_esperado = cd_apu + ci_apu + fin_apu + util_apu
    pu_real = calcular_pu_apu(apu, PROYECTO)
    check(abs(pu_real - pu_esperado) < 0.01,
          f"PU APU integra CD+CI+Fin+Util: {pu_real:.4f} vs {pu_esperado:.4f}")

    # En Presupuesto no se duplican indirectos ni utilidad: solo Subtotal + IVA
    df, t = tabla_presupuesto(resultados, tokens, PROYECTO, apus,
                              usar_pu_oficial=True)
    sin_iva = float(df["Importe"].sum())
    iva = sin_iva * PROYECTO["iva"]
    check(abs(t["sin_iva"] - sin_iva) < 0.01, f"Subtotal sin IVA: {t['sin_iva']} vs {sin_iva}")
    check(abs(t["iva"] - iva) < 0.01, f"IVA: {t['iva']} vs {iva}")
    check(abs(t["gran_total"] - (sin_iva + iva)) < 0.01,
          f"gran total: {t['gran_total']}")


# ---------------------------------------------------------------------------
# 6. Desglose de APU editable
# ---------------------------------------------------------------------------

def test_desglose_editable():
    print("\n6. El desglose del APU es editable y recalcula los importes")
    _, _, apus = _base()
    apu = apus["CIM-02"]
    original = aplicar_lineas_apu(apu, {})  # copia sin cambios

    df = tabla_desglose(apu, PROYECTO)
    check(len(df) == 3, f"el APU de prueba tiene 3 líneas: {len(df)}")
    check("Cantidad" in df.columns and "Costo unit." in df.columns,
          "la tabla expone cantidad y costo editables")

    modificado = aplicar_lineas_apu(apu, {"0": {"cantidad": 10.0, "costo": 25.0}})
    df_mod = tabla_desglose(modificado, PROYECTO)
    check(abs(df_mod.iloc[0]["Importe"] - 250.0) < 0.01,
          f"importe recalculado de la línea 0: {df_mod.iloc[0]['Importe']}")
    check(abs(original["insumos"][0]["cantidad"] - 52.5) < 1e-9,
          "el APU original no se muta")
    check(float(modificado["insumos"][0]["costo"]) == 25.0,
          "el costo corregido queda en el APU")
    check(modificado["insumos"][0].get("costo_override") is True,
          "se marca el costo capturado para que Insumos lo respete")
    check(calcular_pu_apu(modificado, PROYECTO) < calcular_pu_apu(apu, PROYECTO),
          "bajar el costo baja el PU recalculado")


def test_overrides_para_constructor():
    print("\n7. Los overrides se indexan por id de entrada para el constructor")
    resultados, tokens, _ = _base()
    correcciones = {"CIM-02": {"lineas": {"0": {"costo": 25.0}}}}
    ov = overrides_apu(correcciones, resultados, tokens)
    check("CIM-02" in ov, f"el override usa id_entrada: {list(ov)}")
    check(ov["CIM-02"]["0"]["costo"] == 25.0, f"contenido: {ov}")


# ---------------------------------------------------------------------------
# 8. Vista previa del libro
# ---------------------------------------------------------------------------

def test_vista_previa_y_hojas():
    print("\n8. La vista previa genera las hojas reales del libro (sin exportar)")
    resultados, tokens, _ = _base()
    correcciones = {
        "CIM-03": {"clave": "", "estado": "manual", "pu_manual": 1000.0,
                   "descripcion": "Concepto manual", "unidad": "PZA"},
        "CIM-02": {"lineas": {"0": {"costo": 25.0}}},
    }
    corregidos = aplicar_correcciones(resultados, correcciones, tokens,
                                      cliente=ClienteFake(), apu_provider=APUFake())

    with tempfile.TemporaryDirectory() as tmp:
        ruta = construir_vista_previa(
            corregidos, PROYECTO, PLANTILLA, tmp,
            apu_provider=APUFake(), correcciones=correcciones,
            tokens=tokens, usar_pu_oficial=False,
        )
        check(Path(ruta).exists(), f"se creó el .xlsx de vista previa: {ruta}")

        wb = openpyxl.load_workbook(ruta)
        for hoja in ("Presupuesto", "Insumos", "Cuadrillas", "Variables",
                     "Revision", "CIM-02"):
            check(hoja in wb.sheetnames, f"existe la hoja '{hoja}'")

        # El PU manual llega al Presupuesto como valor (no fórmula).
        ws = wb["Presupuesto"]
        fila = next((r for r in range(1, ws.max_row + 1)
                     if ws.cell(row=r, column=1).value == "CIM-03"), None)
        check(fila is not None, "CIM-03 aparece en el Presupuesto")
        if fila:
            pu = ws.cell(row=fila, column=6).value
            check(isinstance(pu, (int, float)) and abs(float(pu) - 1000.0) < 0.01,
                  f"el PU manual se escribe como valor: {pu!r}")

        # El costo corregido del desglose llega a Insumos.
        ws_ins = wb["Insumos"]
        fila_mat = next((r for r in range(5, ws_ins.max_row + 1)
                         if ws_ins.cell(row=r, column=9).value == "MAT-001"), None)
        check(fila_mat is not None, "MAT-001 está en Insumos")
        if fila_mat:
            costo = ws_ins.cell(row=fila_mat, column=5).value
            check(isinstance(costo, (int, float)) and abs(float(costo) - 25.0) < 0.01,
                  f"el costo corregido llega a Insumos: {costo!r}")
        wb.close()

        hojas = leer_hojas(ruta)
        check("Presupuesto" in hojas and "Insumos" in hojas,
              f"leer_hojas devuelve las hojas: {list(hojas)[:6]}")
        check(not hojas["Presupuesto"].empty, "la hoja Presupuesto no está vacía")


# ---------------------------------------------------------------------------
# 9. B-16: cola de revisión (pendientes vs resueltos)
# ---------------------------------------------------------------------------

def test_cola_revision():
    print("\n9. B-16: la cola separa pendientes de resueltos")
    check(es_pendiente("dudoso"), "dudoso es pendiente")
    check(es_pendiente("sin_match"), "sin_match es pendiente")
    check(not es_pendiente("confirmado"), "confirmado no es pendiente")
    check(not es_pendiente("confirmado_ia"), "confirmado_ia no es pendiente")
    check(not es_pendiente("manual"), "manual no es pendiente")
    check(estado_grupo("dudoso") == "pendiente"
          and estado_grupo("confirmado") == "resuelto",
          "estado_grupo clasifica pendiente/resuelto")

    resultados, tokens, _ = _base()
    corregidos = aplicar_correcciones(
        resultados,
        {"CIM-01": {"estado": "confirmado"}, "CIM-02": {"estado": "sin_match"}},
        tokens, cliente=ClienteFake(), apu_provider=APUFake())
    resumen = resumen_estados(corregidos)
    check(resumen["pendientes"] + resumen["resueltos"] == resumen["total"],
          f"pendientes + resueltos = total: {resumen}")
    check(resumen["pendientes"] == resumen["dudosos"] + resumen["sin_match"],
          f"pendientes = dudosos + sin_match: {resumen}")
    check(resumen["resueltos"] == (resumen["por_estado"]["confirmado"]
                                   + resumen["por_estado"]["confirmado_ia"]
                                   + resumen["por_estado"]["manual"]),
          f"resueltos = confirmado + confirmado_ia + manual: {resumen}")
    check(resumen["pendientes"] == 1,
          f"solo CIM-02 queda pendiente: {resumen['pendientes']}")


# ---------------------------------------------------------------------------
# 10. B-17: contadores de la corrida de IA
# ---------------------------------------------------------------------------

class _LLMFake(ClienteLLM):
    """Cliente sin red: una sugerencia por item enviado."""

    def __init__(self, max_items=200):
        self.cfg = {"max_items": max_items, "lote": 8, "max_candidatos": 8}
        self.provider = "fake"
        self.model = "fake"
        self.base_url = "http://fake"
        self.api_key = "fake"
        self.ultimo_error = ""

    def _llamar(self, items):
        return [{"id": it["id"], "clave": None, "confianza": 0.1,
                 "motivo": "prueba"} for it in items]


def _fila_ia(id_, estado, cands):
    return {"id_entrada": id_, "concepto_entrada": "x",
            "unidad_entrada": "M2", "cantidad": 1,
            "estado": estado, "candidatos": cands}


def test_ia_stats():
    print("\n10. B-17: la IA reporta pendientes, enviados y sin enviar")
    filas = [
        _fila_ia("A", "dudoso", [{"clave": "C1"}]),
        _fila_ia("B", "dudoso", [{"clave": "C1"}]),
        _fila_ia("C", "sin_match", [{"clave": "C1"}]),
        _fila_ia("D", "confirmado", [{"clave": "C1"}]),
    ]
    llm = _LLMFake(max_items=2)
    stats: dict = {}
    sug = llm.resolver(filas, stats=stats)
    check(stats["pendientes"] == 3, f"pendientes = A,B,C: {stats}")
    check(stats["enviados"] == 2, f"enviados = 2 (tope): {stats}")
    check(stats["sin_enviar"] == 1, f"sin_enviar = 1: {stats}")
    check(stats["tope_alcanzado"] is True, f"tope alcanzado: {stats}")
    check(len(sug) == 2, f"una sugerencia por enviado: {len(sug)}")

    filas2 = [
        _fila_ia("A", "dudoso", [{"clave": "C1"}]),
        _fila_ia("E", "sin_match", []),
        _fila_ia("F", "confirmado", [{"clave": "C1"}]),
    ]
    llm2 = _LLMFake(max_items=200)
    stats2: dict = {}
    llm2.resolver(filas2, stats=stats2)
    check(stats2["pendientes"] == 2, f"pendientes = A,E: {stats2}")
    check(stats2["enviados"] == 1, f"enviados solo A: {stats2}")
    check(stats2["omitidos_sin_candidatos"] == 1,
          f"E omitido por falta de candidatos: {stats2}")
    check(stats2["tope_alcanzado"] is False, f"sin tope: {stats2}")


# ---------------------------------------------------------------------------
# 10b. B-23: piso fijo de la IA (60 %) y objetivo (75 %)
# ---------------------------------------------------------------------------

def test_politica_ia():
    print("\n10b. B-23: la IA aplica desde 60 % y solo confirma desde 75 %")
    from src.llm import CONFIANZA_MIN_IA, aplicar_sugerencias

    def _fila(id_):
        return {"id_entrada": id_, "concepto_entrada": "x",
                "unidad_entrada": "M2", "cantidad": 1,
                "estado": "dudoso", "clave_sugerida": "",
                "candidatos": [{"clave": "CAT-001", "descripcion": "d",
                                "unidad": "M2"}]}

    resultados = [_fila("A"), _fila("B"), _fila("C")]
    sugerencias = [
        {"id": "A", "clave": "CAT-001", "confianza": 0.80, "motivo": "ok"},
        {"id": "B", "clave": "CAT-001", "confianza": 0.65, "motivo": "ok"},
        {"id": "C", "clave": "CAT-001", "confianza": 0.59, "motivo": "ok"},
    ]
    aplicadas = aplicar_sugerencias(resultados, ClienteFake(), sugerencias)
    check(aplicadas == 2, f"aplicadas = 2 (>= 60 %): {aplicadas}")
    check(resultados[0]["estado"] == "confirmado_ia",
          f"80 % -> confirmado_ia (fue {resultados[0]['estado']})")
    check(resultados[1]["estado"] == "dudoso",
          f"65 % -> sigue en revisión (fue {resultados[1]['estado']})")
    check(resultados[1]["clave_sugerida"] == "CAT-001",
          "el 65 % sí se aplica como propuesta")
    check(resultados[2]["estado"] == "dudoso"
          and not resultados[2].get("clave_sugerida"),
          f"59 % -> no se aplica (fue {resultados[2]['estado']})")
    check(resultados[2].get("confianza_ia") == 0.59,
          "la sugerencia descartada queda visible con su confianza")
    check(CONFIANZA_MIN_IA == 0.60, f"piso IA fijo (fue {CONFIANZA_MIN_IA})")


# ---------------------------------------------------------------------------
# 11. B-19: ajustar el PU de todos sin tocar el estado
# ---------------------------------------------------------------------------

def test_fusionar_pu():
    print("\n11. B-19: ajuste masivo de PU sin tocar el estado del match")
    resultados, tokens, apus = _base()
    corr = {"CIM-01": {"estado": "confirmado"}}
    df = tabla_revision(resultados, tokens, apus, PROYECTO)
    df_pu = df[["id", "concepto", "unidad", "clave",
                "pu_sugerido", "pu_manual", "pu_efectivo"]].copy()

    df_pu.loc["CIM-02", "pu_manual"] = 500.0
    nuevas, hubo = fusionar_pu(corr, tokens, df_pu)
    check(hubo, "detecta el cambio de PU")
    check(abs(nuevas["CIM-02"]["pu_manual"] - 500.0) < 1e-9,
          f"PU local guardado: {nuevas.get('CIM-02')}")
    check(nuevas["CIM-01"]["estado"] == "confirmado",
          "no borra el estado de otras correcciones")

    nuevas2, hubo2 = fusionar_pu(nuevas, tokens, df_pu)
    check(not hubo2, "una segunda pasada no reporta cambios (idempotente)")

    df_pu.loc["CIM-02", "pu_manual"] = None
    nuevas3, hubo3 = fusionar_pu(nuevas, tokens, df_pu)
    check(hubo3 and "pu_manual" not in nuevas3.get("CIM-02", {}),
          f"vaciar el PU local lo quita: {nuevas3.get('CIM-02')}")

    corregidos = aplicar_correcciones(resultados, {"CIM-02": {"pu_manual": 500.0}},
                                      tokens, cliente=ClienteFake(),
                                      apu_provider=APUFake())
    df_of, _ = tabla_presupuesto(corregidos, tokens, PROYECTO, apus,
                                 usar_pu_oficial=True)
    fila = df_of[df_of["Id"] == "CIM-02"].iloc[0]
    check(abs(fila["PU"] - 500.0) < 0.01,
          f"el PU local manda sobre el catálogo: {fila['PU']}")


def main():
    print("=== PRUEBAS DEL WORKBENCH ===")
    test_correcciones_basicas()
    test_quitar_match()
    test_fusionar_edicion()
    test_pu_efectivo()
    test_totales()
    test_desglose_editable()
    test_overrides_para_constructor()
    test_vista_previa_y_hojas()
    test_cola_revision()
    test_ia_stats()
    test_politica_ia()
    test_fusionar_pu()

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
