"""
test_e2e_presupuesto.py
=======================
Prueba end-to-end autocontenida del flujo completo de presupuestación:
  1. Entrada .xlsx realista (partidas, subpartidas, nomenclatura ZA.01/V-01,
     equivalencia dimensional cm vs m, id_entrada duplicado y texto con `=`).
  2. Análisis vía `sesion_service.analizar_bytes_entrada` (B-23/B-26/B-27/B-40).
  3. Correcciones en workbench (override de línea APU + reversión + PU manual)
     y cálculo de estado derivado.
  4. Exportación de libro vivo (`exportar_entregables`) + validación sin errores
     (`validador.validar_libro(..., recalcular=False)`).
  5. Verificación de invariantes del libro generado:
     - Convención financiera única B-28 (APU integra CD+Ind+Fin+Util; Presupuesto
       suma `SUBTOTAL (SIN IVA)` + `IVA` + `GRAN TOTAL` sin doble cobro).
     - `Portada` en retícula A:Q (`docs/ADN_ICEL.md`) con fórmulas `=M*N` y pie
       ligado a `=Presupuesto!`.
     - Composición real de cuadrillas B-14 (`VLOOKUP` vivo a `Calculo_categoria`).
     - Tokens únicos B-32 (sin colisión de `id_entrada` repetidos).
     - Sanitización B-38 (texto `=1+1` neutralizado con `'=`).
     - Filtro PDF cliente B-29 (`_hojas_a_imprimir` excluye `Revision`/`Explosion`).
  6. Retorno local (`generar_borrador_propuesta`) y promoción a staging SQL
     (`promover_borrador_a_staging` + guardrails de `staging_client`).

Ejecutar:  python tests\\test_e2e_presupuesto.py
"""

from __future__ import annotations

import io
import sys
import tempfile
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parents[1]
if str(RAIZ) not in sys.path:
    sys.path.insert(0, str(RAIZ))

from src.pdf_export import _hojas_a_imprimir
from src.sesion_service import (
    actualizar_correccion,
    analizar_bytes_entrada,
    calcular_estado_sesion,
    exportar_entregables,
    generar_borrador_propuesta,
    guardar_apu_en_correcciones,
    lineas_desde_tabla_apu,
    promover_borrador_a_staging,
)
from src.staging_client import (
    StagingError,
    listar_propuestas_staging,
    obtener_estado_staging,
    registrar_propuesta_staging,
)
from src.validador import validar_libro
from src.workbench import tabla_desglose
from tests.fixtures import APU_CAT002, APUFake, ClienteFake, PROYECTO

FALLOS: list[str] = []


def check(cond: bool, msg: str):
    if cond:
        print(f"  [OK] {msg}")
    else:
        print(f"  [FALLO] {msg}")
        FALLOS.append(msg)


CATALOGO_E2E = [
    {
        "clave": "CAT-ZAP-180",
        "descripcion": "Zapata aislada ZA-01 de concreto fc=250 1.80 x 1.80 x 0.20 m",
        "unidad": "PZA",
        "precio_unitario": 4200.0,
    },
    {
        "clave": "CAT-MUR-15",
        "descripcion": "Muro de block hueco de concreto 15x20x40cm",
        "unidad": "M2",
        "precio_unitario": 350.0,
    },
    {
        "clave": "CAT-TRAZ",
        "descripcion": "Trazo y nivelacion de terreno",
        "unidad": "M2",
        "precio_unitario": 18.5,
    },
    {
        "clave": "CAT-VIG-01",
        "descripcion": "Viga V01 de acero estructural A-36 10x20 cm",
        "unidad": "ML",
        "precio_unitario": 890.0,
    },
]


class APUFakeE2E(APUFake):
    """APUFake con composición real de cuadrillas (B-14) y trazabilidad."""

    def __init__(self):
        apu_muro = dict(APU_CAT002)
        apu_muro["clave"] = "CAT-MUR-15"
        apu_zap = {
            "clave": "CAT-ZAP-180",
            "descripcion": CATALOGO_E2E[0]["descripcion"],
            "unidad": "PZA",
            "pu": 4200.0,
            "pu_oficial": 4200.0,
            "pu_apu": 4180.0,
            "origen_precio": "publicado",
            "diferencia_publicado_apu": -20.0,
            "costo_directo": 3100.0,
            "fuente": "canonica",
            "insumos": [
                {
                    "tipo": "material",
                    "clave": "CONC-250",
                    "descripcion": "Concreto premezclado f'c=250 kg/cm2",
                    "unidad": "M3",
                    "cantidad": 0.65,
                    "costo": 2650.0,
                    "total": 1722.5,
                },
                {
                    "tipo": "mano_obra",
                    "clave": "1A1P",
                    "descripcion": "CUADRILLA No 5 (1 ALBAÑIL + 1 PEON)",
                    "unidad": "JOR",
                    "cantidad": 0.6,
                    "costo": 2295.83,
                    "total": 1377.5,
                },
            ],
        }
        super().__init__({"CAT-MUR-15": apu_muro, "CAT-ZAP-180": apu_zap})

    def cuadrilla_detalle(self, clave: str):
        if clave == "1A1P":
            return [
                {"categoria": "Oficial Albañil", "cantidad": 1.0},
                {"categoria": "Ayudante General", "cantidad": 1.0},
            ]
        return []


def _crear_excel_entrada_bytes() -> bytes:
    """Construye un .xlsx de entrada realista en memoria."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Conceptos"
    ws.append(["ID", "Concepto", "Unidad", "Cantidad"])
    ws.append(["PARTIDA 01: CIMENTACION", "", "", ""])
    ws.append(["SUBPARTIDA 01.1: ZAPATAS", "", "", ""])
    # Nomenclatura distinta (ZA.08) + medidas equivalentes en cm vs m (B-26 + B-27)
    ws.append(["CIM-01", "Zapata aislada ZA.08 de concreto fc=250 180x180x20 cm", "PZA", 4])
    # id_entrada duplicado a propósito (B-32)
    ws.append(["CIM-01", "Trazo y nivelacion de terreno", "M2", 120])
    ws.append(["PARTIDA 02: ALBAÑILERIA Y ESTRUCTURA", "", "", ""])
    ws.append(["ALB-01", "Muro de block hueco de concreto 15x20x40cm", "M2", 85])
    # Nomenclatura V-01 -> V01 (B-27)
    ws.append(["EST-01", "Viga V-01 de acero estructural A-36 10x20 cm", "ML", 30])
    # Texto malicioso tipo inyección Excel sin match (B-38).
    # Se marca data_type='s' porque openpyxl interpreta cadenas iniciando con '='
    # como fórmula sin valor cacheado (data_only=True devolvería None).
    ws.append(["SEC-01", "", "PZA", 2])
    c_sec = ws.cell(row=ws.max_row, column=2)
    c_sec.value = "=1+1 suministro especial inexistente xyz"
    c_sec.data_type = "s"

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_flujo_completo_e2e():
    print("\n1. Flujo completo E2E: entrada → análisis → workbench → Excel → validación → staging")
    contenido = _crear_excel_entrada_bytes()
    cliente = ClienteFake(CATALOGO_E2E)
    apu_prov = APUFakeE2E()
    pasos: list[str] = []

    analisis = analizar_bytes_entrada(
        contenido,
        cost_client=cliente,
        apu_provider=apu_prov,
        usar_ia=False,
        on_paso=pasos.append,
    )
    resultados_base = analisis["resultados"]
    tokens = analisis["tokens"]

    check(len(resultados_base) == 5, f"5 conceptos leídos (excluyendo partidas/subpartidas): {len(resultados_base)}")
    check(len(set(tokens)) == 5 and "CIM-01" in tokens and "CIM-01#2" in tokens,
          f"tokens únicos generados para id duplicado: {tokens}")
    check(resultados_base[0]["clave_sugerida"] == "CAT-ZAP-180" and resultados_base[0]["score"] >= 75,
          f"B-26+B-27: ZA.08 180x180x20 cm coincide con CAT-ZAP-180 ({resultados_base[0]['score']})")
    check(resultados_base[2]["clave_sugerida"] == "CAT-MUR-15",
          f"muro de block coincide con CAT-MUR-15: {resultados_base[2]['clave_sugerida']}")
    check(resultados_base[3]["clave_sugerida"] == "CAT-VIG-01" and resultados_base[3]["score"] >= 75,
          f"B-27: V-01 coincide con V01 ({resultados_base[3]['score']})")
    check(resultados_base[4]["estado"] == "sin_match",
          f"concepto inexistente queda sin_match: {resultados_base[4]['estado']}")

    # 2. Edición en workbench: override de línea APU + reversión + PU manual en sin_match
    tok_muro = tokens[2]
    tok_sec = tokens[4]
    estado_0 = calcular_estado_sesion(
        resultados_base, {}, tokens,
        cost_client=cliente, apu_provider=apu_prov, proyecto=PROYECTO,
    )
    df_apu = tabla_desglose(estado_0["apus"][tok_muro])
    df_edit = df_apu.copy()
    costo_original = float(df_edit.loc[0, "Costo unit."])
    df_edit.loc[0, "Costo unit."] = costo_original + 5.0
    lineas_mod = lineas_desde_tabla_apu(df_edit, estado_0["apus_originales"][tok_muro])
    check("0" in lineas_mod and abs(lineas_mod["0"]["costo"] - (costo_original + 5.0)) < 1e-6,
          f"override de línea detectado contra APU original: {lineas_mod}")

    # Revertir al valor original debe limpiar el override
    df_rev = df_edit.copy()
    df_rev.loc[0, "Costo unit."] = costo_original
    check(lineas_desde_tabla_apu(df_rev, estado_0["apus_originales"][tok_muro]) == {},
          "revertir línea al costo base limpia el override")

    # Aplicar override de APU en ALB-01 y capturar PU manual en SEC-01
    corr = guardar_apu_en_correcciones({}, tok_muro, lineas_mod, usar_pu=False, pu=0.0)
    corr = actualizar_correccion(corr, tok_sec, estado="manual", pu_manual=250.0)
    estado_1 = calcular_estado_sesion(
        resultados_base, corr, tokens,
        cost_client=cliente, apu_provider=apu_prov, proyecto=PROYECTO,
    )
    check(estado_1["totales"]["subtotal"] > estado_0["totales"]["subtotal"],
          "subtotal en workbench refleja override de APU y PU manual")
    check(abs(estado_1["totales"]["gran_total"] - estado_1["totales"]["subtotal"] * 1.16) < 0.02,
          "B-28 en workbench: gran_total = subtotal * (1 + IVA) sin doble cobro")

    # 3. Exportación del libro + validación estructural sin errores
    plantilla = RAIZ / "plantillas" / "machote.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        entregables = exportar_entregables(
            ruta_plantilla=plantilla,
            proyecto=PROYECTO,
            resultados=estado_1["resultados"],
            correcciones=corr,
            tokens=tokens,
            carpeta_salida=tmp,
            apu_provider=apu_prov,
            usar_pu_oficial=False,
            generar_pdf=False,
        )
        ruta_xlsx = Path(entregables["xlsx"])
        check(ruta_xlsx.exists(), f"libro exportado existe: {ruta_xlsx.name}")

        rep = validar_libro(str(ruta_xlsx), recalcular=False)
        check(rep["ok"], f"validador sin errores: {rep['errores']}")

        wb = openpyxl.load_workbook(ruta_xlsx)

        # 3a. B-29: filtro de hojas para PDF cliente
        hojas_pdf = _hojas_a_imprimir(wb.sheetnames)
        check("Portada" in hojas_pdf and "Presupuesto" in hojas_pdf,
              f"PDF incluye Portada y Presupuesto: {hojas_pdf}")
        check("Revision" not in hojas_pdf and "Explosion" not in hojas_pdf,
              f"B-29: PDF excluye Revision y Explosion: {hojas_pdf}")

        # 3b. B-28: APU integra CD -> Indirectos -> Financiamiento -> Utilidad -> PU DE VENTA
        ws_apu = wb["ALB-01"]
        formulas_apu_pct = [
            str(ws_apu.cell(row=r, column=5).value or "")
            for r in range(1, ws_apu.max_row + 1)
        ]
        check(any("Variables!B12+Variables!B13" in f for f in formulas_apu_pct),
              "APU aplica Indirectos (Variables!B12+Variables!B13)")
        check(any("Variables!B14" in f for f in formulas_apu_pct),
              "APU aplica Financiamiento (Variables!B14)")
        check(any("Variables!B15" in f for f in formulas_apu_pct),
              "APU aplica Utilidad (Variables!B15)")

        # Presupuesto suma SUBTOTAL (SIN IVA) -> IVA -> GRAN TOTAL sin repetir indirectos/utilidad
        ws_p = wb["Presupuesto"]
        etiquetas_p = [
            str(ws_p.cell(row=r, column=1).value or "").upper()
            for r in range(1, ws_p.max_row + 1)
        ]
        check(any("SUBTOTAL" in e for e in etiquetas_p) and any("GRAN TOTAL" in e for e in etiquetas_p),
              "Presupuesto tiene SUBTOTAL (SIN IVA) y GRAN TOTAL")
        check(not any("INDIRECTOS" in e or "UTILIDAD" in e for e in etiquetas_p),
              "B-28: Presupuesto no vuelve a cobrar Indirectos ni Utilidad")

        # 3c. Portada en retícula A:Q (docs/ADN_ICEL.md)
        ws_port = wb["Portada"]
        check(ws_port["C13"].value == PROYECTO["cliente"],
              f"Portada C13 destinatario = cliente: {ws_port['C13'].value!r}")
        check(ws_port["C15"].value == PROYECTO["nombre"],
              f"Portada C15 proyecto = nombre: {ws_port['C15'].value!r}")
        check(ws_port["L7"].value == PROYECTO["clave"],
              f"Portada L7 folio = clave del proyecto: {ws_port['L7'].value!r}")
        formulas_port_o = [
            str(ws_port.cell(row=r, column=15).value or "")
            for r in range(23, ws_port.max_row + 1)
        ]
        check(any(f.startswith("=M") and "*N" in f for f in formulas_port_o),
              "Portada usa fórmula =M{r}*N{r} en columna O")
        check(any("=Presupuesto!" in f for f in formulas_port_o),
              "Portada liga pie financiero a =Presupuesto!")

        # 3d. B-14: composición real de cuadrillas en hoja Cuadrillas
        ws_c = wb["Cuadrillas"]
        fila_1a1p = next(
            (r for r in range(5, ws_c.max_row + 1)
             if "1A1P" in str(ws_c.cell(row=r, column=10).value or "")),
            None,
        )
        check(fila_1a1p is not None, "Cuadrillas contiene la cuadrilla 1A1P")
        if fila_1a1p:
            f_jornal = str(ws_c.cell(row=fila_1a1p, column=9).value or "")
            check("VLOOKUP" in f_jornal and "Calculo_categoria" in f_jornal,
                  f"B-14: $/Jornal usa VLOOKUP vivo a Calculo_categoria: {f_jornal}")

        # 3e. B-38: texto libre con `=` sanitizado
        desc_sec = next(
            (ws_p.cell(row=r, column=3).value for r in range(7, ws_p.max_row + 1)
             if ws_p.cell(row=r, column=1).value == "SEC-01"),
            "",
        )
        check(str(desc_sec).startswith("'="),
              f"B-38: descripción con '=' sanitizada en Presupuesto: {desc_sec!r}")

        # 3f. B-32: id_entrada duplicado no colisiona en Presupuesto
        filas_cim01 = [
            r for r in range(7, ws_p.max_row + 1)
            if ws_p.cell(row=r, column=1).value == "CIM-01"
        ]
        check(len(filas_cim01) == 2, f"B-32: ambas filas CIM-01 presentes en Presupuesto: {filas_cim01}")
        wb.close()

        # 4. Propuesta local (B-13/B-20)
        prop = generar_borrador_propuesta(
            resultados=estado_1["resultados"],
            resultados_base=resultados_base,
            tokens=tokens,
            correcciones=corr,
            apu_provider=apu_prov,
            proyecto=PROYECTO,
            presupuesto=ruta_xlsx.name,
            carpeta=Path(tmp) / "propuestas",
        )
        check(prop["ok"] and Path(prop["ruta"]).exists(),
              f"borrador de propuesta JSON válido generado: {prop.get('resumen')}")

        # 5. Promoción a staging SQL (Fase 2) + guardrails
        db_staging = Path(tmp) / "costos_staging.db"
        rechazado = promover_borrador_a_staging(
            {"borrador_codigo": "BR-E2E-1", "clave_concepto": "PRE-E2E-1", "estado": "en_revision"},
            staging_db=db_staging,
            usar_cli_apu=False,
        )
        check(not rechazado["ok"], "staging rechaza borrador que no está aprobado")

        ok_stg = promover_borrador_a_staging(
            {
                "borrador_codigo": "BR-E2E-1",
                "clave_concepto": "PRE-E2E-1",
                "estado": "aprobado",
                "payload": {"descripcion": "Concepto E2E", "unidad": "PZA"},
            },
            aprobado_por="Ing. E2E",
            staging_db=db_staging,
            usar_cli_apu=False,
        )
        check(ok_stg["ok"] and ok_stg["estado_staging"] == "en_staging",
              f"borrador aprobado promovido a staging: {ok_stg}")
        est_stg = obtener_estado_staging("BR-E2E-1", ruta=db_staging)
        check(est_stg is not None and est_stg["estado_costeo"] == "pendiente",
              f"estado en staging consultable: {est_stg}")
        check(len(listar_propuestas_staging(ruta=db_staging)) == 1,
              "listado de staging reporta 1 propuesta")

        # Guardrail: prohibido apuntar a costos_canonico.db
        bloqueado_canon = False
        try:
            registrar_propuesta_staging(
                borrador_codigo="BR-E2E-2",
                clave_concepto="PRE-E2E-2",
                estado_borrador="aprobado",
                payload={"descripcion": "Intento prohibido"},
                ruta=Path(tmp) / "costos_canonico.db",
            )
        except StagingError:
            bloqueado_canon = True
        check(bloqueado_canon, "guardrail impide escribir en costos_canonico.db")


def main():
    print("=== PRUEBA END-TO-END PRESUPUESTOS-EXCEL ===")
    test_flujo_completo_e2e()
    print("\n" + "=" * 50)
    if FALLOS:
        print(f"FALLARON {len(FALLOS)} verificaciones:")
        for f in FALLOS:
            print(f"  - {f}")
        return 1
    print("TODAS LAS VERIFICACIONES E2E PASARON")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
