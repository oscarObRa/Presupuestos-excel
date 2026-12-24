"""
test_constructor.py
===================
Pruebas de construcción del libro (.xlsx) y de la hoja Portada.

Ejecutar:  python tests\\test_constructor.py
"""

import sys
import tempfile
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl  # noqa: E402

from tests.fixtures import construir_de_prueba  # noqa: E402

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def _filas_por_id(ws, prefijo="CIM-"):
    filas = []
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.startswith(prefijo):
            filas.append((r, v))
    return filas


def test_portada_sin_duplicados():
    print("\n1. La Portada no duplica conceptos")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Portada"]
        filas = _filas_por_id(ws)
        conteo = Counter(v for _, v in filas)
        dups = {k: v for k, v in conteo.items() if v > 1}
        check(not dups, f"cada concepto aparece una vez (duplicados: {dups})")
        check(len(filas) == 3, f"la Portada tiene 3 conceptos (tiene {len(filas)})")
        wb.close()


def test_portada_sin_pie_de_totales():
    print("\n2. La Portada no copia el pie de totales del Presupuesto")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Portada"]
        etiquetas = []
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=1).value
            if isinstance(v, str):
                etiquetas.append(v.strip())
        for prohibido in ("SUBTOTAL GENERAL (Costo Directo)", "Indirectos (% del CD)",
                          "Utilidad (% del CD + CI)", "SUBTOTAL (SIN IVA)", "IVA",
                          "GRAN TOTAL (IVA INCLUIDO)"):
            # Solo se prohíbe dentro de la TABLA (antes del bloque financiero)
            check(prohibido not in etiquetas[:etiquetas.index("Subtotal")]
                  if "Subtotal" in etiquetas else True,
                  f"'{prohibido}' no aparece como concepto en la tabla")
        # El bloque financiero propio sí existe y refers al Presupuesto
        fila_total = next((r for r in range(1, ws.max_row + 1)
                           if str(ws.cell(row=r, column=1).value).strip() == "Total"), None)
        check(fila_total is not None, "la Portada tiene su fila 'Total'")
        if fila_total:
            formula = ws.cell(row=fila_total, column=15).value
            check(isinstance(formula, str) and formula.startswith("=Presupuesto!"),
                  f"el Total de la Portada referencia al Presupuesto (fue {formula!r})")
        wb.close()


def test_portada_importes_en_su_propia_fila():
    print("\n3. Los importes de la Portada se calculan en su propia fila (retícula A:Q)")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Portada"]
        filas = _filas_por_id(ws)
        ok = True
        detalle = []
        for r, _ in filas:
            formula = ws.cell(row=r, column=15).value
            # En la Portada A:Q Cantidad está en M y P.U. en N -> Importe en O =M{r}*N{r}
            esperado = f"=M{r}*N{r}"
            if formula != esperado:
                ok = False
                detalle.append(f"fila {r}: {formula!r} != {esperado!r}")
        check(ok, f"importes con la fórmula de su propia fila {detalle}")
        wb.close()


def test_presupuesto_sin_duplicados():
    print("\n4. La hoja Presupuesto lista cada concepto una vez")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Presupuesto"]
        filas = _filas_por_id(ws)
        conteo = Counter(v for _, v in filas)
        dups = {k: v for k, v in conteo.items() if v > 1}
        check(not dups, f"cada concepto aparece una vez (duplicados: {dups})")
        wb.close()


def test_hojas_apu_por_id_entrada():
    print("\n5. Las hojas APU se nombran con el id de entrada")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        check("CIM-02" in wb.sheetnames, f"existe la hoja APU 'CIM-02' ({wb.sheetnames})")
        check("Revision" not in wb.sheetnames,
              "no se genera la hoja Revision (incluir_revision=False)")
        wb.close()


def test_validacion_sin_errores():
    print("\n6. El libro construido pasa la validación")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        from src.validador import validar_libro
        reporte = validar_libro(str(ruta), recalcular=False)
        check(reporte["ok"], f"0 errores de validación ({reporte['errores'][:3]})")
        for c in reporte["checks"]:
            print(f"         [{'OK ' if c['ok'] else 'ERR'}] {c['nombre']}"
                  + (f" -> {c['detalle']}" if c["detalle"] else ""))


def test_ids_locales_en_insumos_y_apu():
    print("\n7. Los insumos copiados usan IDs locales y las APU los usan")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Insumos"]
        ids = []
        origenes = []
        for r in range(5, ws.max_row + 1):
            v = ws.cell(row=r, column=1).value
            if isinstance(v, str) and v.strip():
                ids.append(v.strip())
                origenes.append(ws.cell(row=r, column=9).value)
        check(all(i.startswith("INS-") for i in ids),
              f"todos los ids de Insumos son locales (INS-xxx): {ids}")
        check(len(set(ids)) == len(ids), f"los ids locales son únicos: {ids}")
        check(any(o == "1A1P" for o in origenes),
              f"la clave general se conserva en 'Clave origen': {origenes}")

        # Las líneas de las hojas APU deben usar el MISMO id local
        ws_apu = wb["CIM-02"]
        ids_apu = []
        for r in range(5, ws_apu.max_row + 1):
            v = ws_apu.cell(row=r, column=1).value
            if isinstance(v, str) and v.startswith("INS-"):
                ids_apu.append(v.strip())
        check(bool(ids_apu) and set(ids_apu).issubset(set(ids)),
              f"las APU usan ids locales de Insumos: {ids_apu} vs {ids}")
        wb.close()


def test_cuadrillas_registradas_con_id_local():
    print("\n8. Las cuadrillas copiadas se registran en la hoja Cuadrillas")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws_ins = wb["Insumos"]
        ws_cuad = wb["Cuadrillas"]
        cuadrillas = []
        for r in range(5, ws_ins.max_row + 1):
            if str(ws_ins.cell(row=r, column=2).value or "").strip().lower() == "cuadrilla":
                cuadrillas.append((ws_ins.cell(row=r, column=1).value,
                                   ws_ins.cell(row=r, column=5).value,
                                   r))
        check(bool(cuadrillas), f"hay cuadrillas en Insumos: {cuadrillas}")

        ids_cuad = {}
        for r in range(5, ws_cuad.max_row + 1):
            v = ws_cuad.cell(row=r, column=1).value
            if isinstance(v, str) and v.strip():
                ids_cuad[v.strip()] = r
        for id_local, formula, fila_ins in cuadrillas:
            check(id_local in ids_cuad,
                  f"la cuadrilla {id_local} existe en la hoja Cuadrillas")
            if id_local in ids_cuad:
                fila = ids_cuad[id_local]
                tasa = ws_cuad.cell(row=fila, column=9).value
                check(isinstance(tasa, (int, float)) and tasa > 0,
                      f"la cuadrilla {id_local} tiene $/Jornal ({tasa})")
                # El VLOOKUP debe apuntar a la celda del id local (A{fila})
                check(isinstance(formula, str) and f"A{fila_ins}" in formula,
                      f"el VLOOKUP de {id_local} usa el id local de su fila "
                      f"(A{fila_ins}): {formula}")
        wb.close()


def test_pu_oficial_se_cotiza():
    print("\n9. Con usar_pu_oficial=True (modo estático opt-in) se cotiza el PU oficial")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp, usar_pu_oficial=True)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Presupuesto"]
        # CAT-002: PU oficial 350, PU del APU 372.5 -> debe cotizar 350
        fila = None
        for r, _id in _filas_por_id(ws):
            if ws.cell(row=r, column=2).value == "CAT-002":
                fila = r
                break
        check(fila is not None, "el concepto CAT-002 está en el Presupuesto")
        if fila:
            pu = ws.cell(row=fila, column=6).value
            check(isinstance(pu, (int, float)), f"el PU es un valor (no fórmula): {pu!r}")
            check(abs(float(pu) - 350.0) < 0.01,
                  f"el PU cotizado es el oficial (350), no el del APU (372.5): {pu}")
        wb.close()


def test_modo_cotizar_apu():
    print("\n10. Por defecto el PU queda ligado con fórmula a la hoja APU (Excel vivo)")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Presupuesto"]
        fila = None
        for r, _id in _filas_por_id(ws):
            if ws.cell(row=r, column=2).value == "CAT-002":
                fila = r
                break
        check(fila is not None, "el concepto CAT-002 está en el Presupuesto")
        if fila:
            pu = ws.cell(row=fila, column=6).value
            check(isinstance(pu, str) and pu.startswith("="),
                  f"el PU es una referencia a la hoja APU: {pu!r}")
            check("'CIM-02'" in pu or "CIM-02" in pu,
                  f"la referencia apunta a la hoja APU del concepto: {pu}")
        wb.close()


def test_revision_muestra_trazabilidad_del_precio():
    print("\n11. La Revisión muestra PU oficial, PU APU, diferencia, origen y fuente")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp, incluir_revision=True)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["Revision"]
        headers = [ws.cell(row=4, column=c).value for c in range(1, ws.max_column + 1)]
        for h in ("PU oficial", "PU APU", "Dif. %", "Origen precio", "Fuente desglose"):
            check(h in headers, f"existe la columna '{h}': {headers}")

        fila = None
        for r in range(5, ws.max_row + 1):
            if ws.cell(row=r, column=5).value == "CAT-002":
                fila = r
                break
        check(fila is not None, "CAT-002 aparece en la Revisión")
        if fila:
            pu_of = ws.cell(row=fila, column=11).value
            pu_apu = ws.cell(row=fila, column=12).value
            dif = ws.cell(row=fila, column=13).value
            origen = ws.cell(row=fila, column=14).value
            fuente = ws.cell(row=fila, column=15).value
            check(abs(float(pu_of) - 350.0) < 0.01, f"PU oficial = 350: {pu_of}")
            check(abs(float(pu_apu) - 372.5) < 0.01, f"PU APU = 372.5: {pu_apu}")
            check(abs(float(dif) - (372.5 - 350.0) / 350.0) < 1e-6,
                  f"la diferencia % está calculada: {dif}")
            check(origen == "publicado", f"el origen del precio es 'publicado': {origen}")
            check(fuente == "canonica", f"la fuente del desglose es 'canonica': {fuente}")
        wb.close()


def test_hoja_apu_muestra_pu_oficial():
    print("\n12. La hoja APU muestra el PU oficial junto al PU de venta")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)
        ws = wb["CIM-02"]
        etiquetas = {}
        for r in range(1, ws.max_row + 1):
            for c in (3, 4, 5):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str) and v.strip() in ("PU DE VENTA", "PU OFICIAL (CATALOGO)"):
                    etiquetas[v.strip()] = r
        check("PU DE VENTA" in etiquetas, "la hoja APU tiene 'PU DE VENTA'")
        check("PU OFICIAL (CATALOGO)" in etiquetas,
              f"la hoja APU tiene 'PU OFICIAL (CATALOGO)': {etiquetas}")
        if "PU OFICIAL (CATALOGO)" in etiquetas:
            r = etiquetas["PU OFICIAL (CATALOGO)"]
            pu = ws.cell(row=r, column=6).value
            check(abs(float(pu) - 350.0) < 0.01, f"el PU oficial vale 350: {pu}")
        wb.close()


def test_lineas_porcentaje_mo():
    print("\n13. Las líneas '%' de la matriz son % del subtotal MO, no insumos")
    from tests.fixtures import APU_CAT002, construir_de_prueba
    import copy

    apu_pct = copy.deepcopy(APU_CAT002)
    apu_pct["insumos"].append({
        "tipo": "equipo", "clave": "%MOHM",
        "descripcion": "HERRAMIENTA MENOR", "unidad": "(%)MO",
        # Semántica de matriz: cantidad = fracción (5%), costo = subtotal de
        # MO de esa matriz (NO un costo unitario).
        "cantidad": 0.05, "costo": 579.36, "total": 28.97,
    })
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp, apus={"CAT-002": apu_pct})
        wb = openpyxl.load_workbook(ruta)

        # 1) La línea % NO se siembra en Insumos
        ins = wb["Insumos"]
        sembradas = [r for r in range(5, ins.max_row + 1)
                     if "%" in str(ins.cell(row=r, column=4).value or "")]
        check(not sembradas, f"no hay líneas '%' en Insumos (filas: {sembradas})")

        # 2) En la hoja APU la línea % apunta al subtotal de Mano de Obra
        ws = wb["CIM-02"]
        fila_mo = next((r for r in range(1, ws.max_row + 1)
                        if str(ws.cell(row=r, column=2).value or "").strip() == "Mano de Obra"),
                       None)
        check(fila_mo is not None, "la hoja APU tiene sección 'Mano de Obra'")
        fila_pct = next((r for r in range(1, ws.max_row + 1)
                         if "(%)MO" in str(ws.cell(row=r, column=3).value or "")), None)
        check(fila_pct is not None, "la hoja APU conserva la línea '%MO'")
        if fila_mo and fila_pct:
            e_pct = ws.cell(row=fila_pct, column=5).value
            check(e_pct == f"=F{fila_mo}",
                  f"el costo de la línea % referencia al subtotal MO (fue {e_pct!r})")
            d_pct = ws.cell(row=fila_pct, column=4).value
            check(abs(float(d_pct) - 0.05) < 1e-6,
                  f"la fracción de la línea % es 0.05 (fue {d_pct!r})")
        wb.close()


def test_sobrecosto_unico_y_financiamiento():
    print("\n14. B-28: APU incluye Financiamiento y Presupuesto NO duplica sobrecosto")
    with tempfile.TemporaryDirectory() as tmp:
        ruta, _, _ = construir_de_prueba(tmp)
        wb = openpyxl.load_workbook(ruta)

        # 1) Hoja APU incluye Indirectos + Financiamiento + Utilidad
        ws_apu = wb["CIM-02"]
        filas_etq = {}
        for r in range(1, ws_apu.max_row + 1):
            v = ws_apu.cell(row=r, column=3).value
            if isinstance(v, str):
                filas_etq[v.strip()] = r
        check("COSTO DIRECTO (CD)" in filas_etq, f"APU tiene CD: {list(filas_etq)}")
        check("Indirectos (% CD)" in filas_etq, "APU tiene Indirectos")
        check("Financiamiento (% CD+CI)" in filas_etq, "APU tiene Financiamiento (B-28)")
        check("Utilidad (% CD+CI+Fin)" in filas_etq, "APU tiene Utilidad sobre CD+CI+Fin")
        check("PU DE VENTA" in filas_etq, "APU tiene PU DE VENTA")
        if "Financiamiento (% CD+CI)" in filas_etq:
            r_fin = filas_etq["Financiamiento (% CD+CI)"]
            check(ws_apu.cell(row=r_fin, column=5).value == "=Variables!B14",
                  f"Financiamiento referencia Variables!B14: {ws_apu.cell(row=r_fin, column=5).value}")

        # 2) Presupuesto solo suma SUBTOTAL (SIN IVA) -> IVA -> GRAN TOTAL
        ws_pres = wb["Presupuesto"]
        etqs_pres = [str(ws_pres.cell(row=r, column=1).value or "").strip()
                     for r in range(1, ws_pres.max_row + 1)]
        check("SUBTOTAL (SIN IVA)" in etqs_pres, "Presupuesto tiene SUBTOTAL (SIN IVA)")
        check("Indirectos (% del CD)" not in etqs_pres,
              "Presupuesto NO vuelve a cobrar Indirectos")
        check("Utilidad (% del CD + CI)" not in etqs_pres,
              "Presupuesto NO vuelve a cobrar Utilidad")

        # 3) Portada usa retícula A:Q y datos reales del proyecto (B-30 + ADN_ICEL)
        ws_port = wb["Portada"]
        check(ws_port["C13"].value == "Cliente de prueba",
              f"Portada A:Q lee cliente real en C13: {ws_port['C13'].value!r}")
        check(ws_port["C15"].value == "PRUEBA AUTOMATICA",
              f"Portada A:Q lee proyecto real en C15: {ws_port['C15'].value!r}")
        check("25 de noviembre de 2026" in str(ws_port["A7"].value or ""),
              f"Portada A:Q usa fecha real formateada en A7: {ws_port['A7'].value!r}")
        check(ws_port["L7"].value == "TEST-01",
              f"Portada A:Q coloca folio en L7: {ws_port['L7'].value!r}")
        check(abs(float(ws_port.column_dimensions["K"].width or 0) - 72.8) < 0.2,
              f"retícula A:Q aplicada (ancho K=72.8): {ws_port.column_dimensions['K'].width}")
        wb.close()


def test_ids_duplicados_no_colisionan():
    print("\n16. B-32: dos filas con mismo id_entrada crean hojas APU separadas sin sobreescribir")
    import copy
    from tests.fixtures import APU_CAT002, APUFake, PROYECTO
    from src.constructor import construir_presupuesto

    apu2 = copy.deepcopy(APU_CAT002)
    apu2["clave"] = "CAT-001"
    apu2["descripcion"] = "Segundo concepto con mismo ID"
    resultados = [
        {"id_entrada": "DUP-01", "partida": "P1", "concepto_entrada": "Primero",
         "unidad_entrada": "M2", "cantidad": 10, "clave_sugerida": "CAT-002",
         "descripcion_sugerida": "Primero", "unidad_sugerida": "M2",
         "score": 100.0, "metodo": "exacto", "estado": "confirmado",
         "pu_sugerido": 350.0, "candidatos": [], "aviso": ""},
        {"id_entrada": "DUP-01", "partida": "P1", "concepto_entrada": "Segundo",
         "unidad_entrada": "M2", "cantidad": 20, "clave_sugerida": "CAT-001",
         "descripcion_sugerida": "Segundo", "unidad_sugerida": "M2",
         "score": 100.0, "metodo": "exacto", "estado": "confirmado",
         "pu_sugerido": 500.0, "candidatos": [], "aviso": ""},
    ]
    plantilla = Path(__file__).resolve().parents[1] / "plantillas" / "machote.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        ruta = construir_presupuesto(
            ruta_plantilla=str(plantilla),
            proyecto=PROYECTO,
            resultados_matcheo=resultados,
            carpeta_salida=tmp,
            apu_provider=APUFake({"CAT-002": APU_CAT002, "CAT-001": apu2}),
            incluir_revision=False,
            validar=False,
            recalcular=False,
        )
        wb = openpyxl.load_workbook(ruta)
        check("DUP-01" in wb.sheetnames and "DUP-01_2" in wb.sheetnames,
              f"ambas hojas APU existen: {wb.sheetnames}")
        ws = wb["Presupuesto"]
        refs = [ws.cell(row=r, column=6).value for r in range(7, ws.max_row + 1)
                if ws.cell(row=r, column=1).value == "DUP-01"]
        check(len(refs) == 2 and refs[0] != refs[1],
              f"cada fila apunta a su propia hoja APU: {refs}")
        wb.close()


def test_pdf_excluye_revision_y_explosion():
    print("\n15. B-29: _hojas_a_imprimir excluye Revision y Explosion del PDF cliente")
    from src.pdf_export import _hojas_a_imprimir
    hojas = ["Portada", "Presupuesto", "Variables", "Insumos", "Cuadrillas",
             "Revision", "Explosion", "CIM-01", "CIM-02"]
    salida = _hojas_a_imprimir(hojas)
    check(salida == ["Portada", "Presupuesto", "CIM-01", "CIM-02"],
          f"solo Portada + Presupuesto + APUs: {salida}")


def test_sanitizacion_formulas_excel():
    print("\n17. B-38: textos libres que empiezan con =, +, -, @ se neutralizan como texto")
    from src.estilos import sanitizar_texto_excel
    from tests.fixtures import APUFake, PROYECTO
    from src.constructor import construir_presupuesto

    check(sanitizar_texto_excel("=HYPERLINK(\"http://x\",\"y\")").startswith("'="),
          "neutraliza '=HYPERLINK...'")
    check(sanitizar_texto_excel("+1+1").startswith("'+"), "neutraliza '+...'")
    check(sanitizar_texto_excel("@SUM(A1)").startswith("'@"), "neutraliza '@...'")
    check(sanitizar_texto_excel("-") == "-", "conserva marcador '-' solitario")
    check(sanitizar_texto_excel("Muro de block") == "Muro de block",
          "no altera texto normal")

    resultados = [{
        "id_entrada": "SEC-01", "partida": "P1",
        "concepto_entrada": "=1+1", "unidad_entrada": "PZA", "cantidad": 1,
        "clave_sugerida": "", "descripcion_sugerida": "", "unidad_sugerida": "",
        "score": 0, "metodo": "sin_match", "estado": "sin_match",
        "pu_sugerido": 0, "candidatos": [], "aviso": "",
        "clave_ia": None, "confianza_ia": 0.2, "motivo_ia": "=CMD|' /C calc'!A0",
    }]
    plantilla = Path(__file__).resolve().parents[1] / "plantillas" / "machote.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        ruta = construir_presupuesto(
            ruta_plantilla=str(plantilla),
            proyecto=PROYECTO,
            resultados_matcheo=resultados,
            carpeta_salida=tmp,
            apu_provider=APUFake({}),
            incluir_revision=True,
            validar=False,
            recalcular=False,
        )
        wb = openpyxl.load_workbook(ruta)
        ws_p = wb["Presupuesto"]
        desc_p = next(
            ws_p.cell(row=r, column=3).value
            for r in range(7, ws_p.max_row + 1)
            if ws_p.cell(row=r, column=1).value == "SEC-01"
        )
        check(str(desc_p).startswith("'="), f"Presupuesto neutraliza fórmula en texto: {desc_p!r}")
        ws_r = wb["Revision"]
        motivo_r = ws_r.cell(row=5, column=18).value
        check(str(motivo_r).startswith("'="), f"Revision neutraliza motivo_ia: {motivo_r!r}")
        wb.close()


def test_composicion_real_cuadrillas_b14():
    print("\n18. B-14: composición real de cuadrillas (VLOOKUP vivo a Calculo_categoria)")
    from tests.fixtures import APUFake, ENTRADA, PROYECTO, ClienteFake, matcher_de_prueba
    from src.constructor import construir_presupuesto

    class APUFakeConCuadrilla(APUFake):
        def cuadrilla_detalle(self, clave: str):
            if clave == "1A1P":
                return [
                    {"categoria": "Oficial Albañil", "cantidad": 1.0},
                    {"categoria": "Ayudante General", "cantidad": 1.0},
                ]
            return []

    resultados = matcher_de_prueba(ClienteFake()).emparejar(ENTRADA)
    plantilla = Path(__file__).resolve().parents[1] / "plantillas" / "machote.xlsx"
    with tempfile.TemporaryDirectory() as tmp:
        ruta = construir_presupuesto(
            ruta_plantilla=str(plantilla),
            proyecto=PROYECTO,
            resultados_matcheo=resultados,
            carpeta_salida=tmp,
            apu_provider=APUFakeConCuadrilla(),
            incluir_revision=False,
            validar=True,
            recalcular=False,
        )
        wb = openpyxl.load_workbook(ruta)
        ws_c = wb["Cuadrillas"]
        fila_1a1p = next(
            (r for r in range(5, ws_c.max_row + 1)
             if "1A1P" in str(ws_c.cell(row=r, column=10).value or "")),
            None,
        )
        check(fila_1a1p is not None, "cuadrilla 1A1P escrita en Cuadrillas")
        if fila_1a1p:
            check(ws_c.cell(row=fila_1a1p, column=4).value == "Oficial Albañil",
                  f"Categoría 1 = Oficial Albañil: {ws_c.cell(row=fila_1a1p, column=4).value}")
            check(ws_c.cell(row=fila_1a1p, column=6).value == "Ayudante General",
                  f"Categoría 2 = Ayudante General: {ws_c.cell(row=fila_1a1p, column=6).value}")
            f_jornal = ws_c.cell(row=fila_1a1p, column=9).value
            check(isinstance(f_jornal, str) and "VLOOKUP" in f_jornal and "Calculo_categoria" in f_jornal,
                  f"$/Jornal usa fórmula viva a Calculo_categoria: {f_jornal}")
        wb.close()


def main():
    print("=== PRUEBAS DE CONSTRUCTOR ===")
    test_portada_sin_duplicados()
    test_portada_sin_pie_de_totales()
    test_portada_importes_en_su_propia_fila()
    test_presupuesto_sin_duplicados()
    test_hojas_apu_por_id_entrada()
    test_validacion_sin_errores()
    test_ids_locales_en_insumos_y_apu()
    test_cuadrillas_registradas_con_id_local()
    test_pu_oficial_se_cotiza()
    test_modo_cotizar_apu()
    test_revision_muestra_trazabilidad_del_precio()
    test_hoja_apu_muestra_pu_oficial()
    test_lineas_porcentaje_mo()
    test_sobrecosto_unico_y_financiamiento()
    test_pdf_excluye_revision_y_explosion()
    test_ids_duplicados_no_colisionan()
    test_sanitizacion_formulas_excel()
    test_composicion_real_cuadrillas_b14()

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
