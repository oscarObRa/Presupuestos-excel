"""
test_matcher.py
================
Pruebas del emparejador de conceptos.

Ejecutar:  python tests\\test_matcher.py
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from tests.fixtures import ClienteFake, matcher_de_prueba  # noqa: E402

FALLOS = []


def check(condicion, mensaje):
    if condicion:
        print(f"  [OK]   {mensaje}")
    else:
        print(f"  [FALLA] {mensaje}")
        FALLOS.append(mensaje)


def test_match_exacto_misma_unidad():
    print("\n1. Match exacto con la MISMA unidad")
    m = matcher_de_prueba(umbral=55, piso=40)
    r = m.emparejar([{"id": "X1", "concepto": "Trazo y nivelacion de terreno",
                      "unidad": "M2", "cantidad": 10}])[0]
    check(r["metodo"] == "exacto", f"metodo == exacto (fue {r['metodo']})")
    check(r["estado"] == "confirmado", f"estado == confirmado (fue {r['estado']})")
    check(r["score"] == 100.0, f"score == 100 (fue {r['score']})")
    check(r["clave_sugerida"] == "CAT-001", f"clave == CAT-001 (fue {r['clave_sugerida']})")
    check(r["pu_sugerido"] == 500.0, f"PU == 500 (fue {r['pu_sugerido']})")


def test_match_exacto_ignora_unidad_ajena():
    print("\n2. Descripción idéntica en OTRA unidad no debe traer su precio")
    m = matcher_de_prueba(umbral=55, piso=40)
    # CAT-003 (KG, $45) y CAT-004 (TON, $45,000) tienen la misma descripción
    r_kg = m.emparejar([{"id": "X2", "concepto": "Acero de refuerzo fy=4200 kg/cm2",
                         "unidad": "KG", "cantidad": 10}])[0]
    r_ton = m.emparejar([{"id": "X3", "concepto": "Acero de refuerzo fy=4200 kg/cm2",
                          "unidad": "TON", "cantidad": 10}])[0]
    check(r_kg["clave_sugerida"] == "CAT-003",
          f"KG -> CAT-003 (fue {r_kg['clave_sugerida']} / PU {r_kg['pu_sugerido']})")
    check(abs(r_kg["pu_sugerido"] - 45.0) < 0.01,
          f"PU de KG == 45 (fue {r_kg['pu_sugerido']})")
    check(r_ton["clave_sugerida"] == "CAT-004",
          f"TON -> CAT-004 (fue {r_ton['clave_sugerida']} / PU {r_ton['pu_sugerido']})")
    check(abs(r_ton["pu_sugerido"] - 45000.0) < 0.01,
          f"PU de TON == 45000 (fue {r_ton['pu_sugerido']})")
    check(r_kg["pu_sugerido"] != r_ton["pu_sugerido"],
          "los precios de KG y TON son distintos")


def test_unidad_inexistente_no_toma_precio_ajeno():
    print("\n3. Unidad inexistente no toma el precio de otra unidad")
    m = matcher_de_prueba(umbral=55, piso=40)
    r = m.emparejar([{"id": "X4", "concepto": "Acero de refuerzo fy=4200 kg/cm2",
                      "unidad": "M3", "cantidad": 10}])[0]
    # La entrada pide M3 y el catálogo solo tiene esa descripción en KG y TON:
    # no se debe confirmar con el precio de TON ($45,000).
    check(r["pu_sugerido"] != 45000.0,
          f"no se aplicó el PU de TON (fue {r['pu_sugerido']})")
    check(r["estado"] != "confirmado",
          f"el resultado no queda confirmado (estado: {r['estado']})")
    check(bool(r.get("aviso")), f"se informa el cambio de unidad: '{r.get('aviso', '')[:60]}'")


def test_fuente_oficial_participa():
    print("\n4. La fuente oficial (ClienteCosteo.buscar) participa en la selección")
    cliente = ClienteFake()
    m = matcher_de_prueba(cliente=cliente, umbral=55, piso=40)
    check(len(m._clave_a_idx) == len(cliente.todos()),
          f"_clave_a_idx tiene {len(m._clave_a_idx)} claves "
          f"(esperado {len(cliente.todos())})")
    # Descripción corta: no es match exacto, pero el buscador oficial la encuentra
    r = m.emparejar([{"id": "X5", "concepto": "Muro de block", "unidad": "M2",
                      "cantidad": 10}])[0]
    check(r["metodo"] == "oficial",
          f"metodo == oficial (fue {r['metodo']})")
    check(r["clave_sugerida"] == "CAT-002", f"clave == CAT-002 (fue {r['clave_sugerida']})")


def test_normalizacion_unidades():
    print("\n5. Normalización de unidades")
    from src.matcher import normalizar_unidad
    check(normalizar_unidad("m²") == "M2", "m² -> M2")
    check(normalizar_unidad("M 2") == "M2", "'M 2' -> M2")
    check(normalizar_unidad("PZA.") == "PZA", "'PZA.' -> PZA")
    check(normalizar_unidad("metro cuadrado") == "M2", "'metro cuadrado' -> M2")
    check(normalizar_unidad("metro lineal") == "ML", "'metro lineal' -> ML")
    check(normalizar_unidad("kg") == "KG", "kg -> KG")


def test_stats_incluye_oficiales():
    print("\n6. Las estadísticas cuentan los matches oficiales")
    m = matcher_de_prueba(umbral=55, piso=40)
    res = m.emparejar([
        {"id": "A", "concepto": "Trazo y nivelacion de terreno", "unidad": "M2", "cantidad": 1},
        {"id": "B", "concepto": "Muro de block", "unidad": "M2", "cantidad": 1},
    ])
    stats = m.stats_matcheo(res)
    check(stats["exactos"] == 1, f"exactos == 1 (fue {stats['exactos']})")
    check(stats["oficiales"] == 1, f"oficiales == 1 (fue {stats['oficiales']})")
    check(stats["llm"] == 0, f"llm == 0 (fue {stats['llm']})")
    check(stats["exactos"] + stats["oficiales"] + stats["fuzzy"] + stats["llm"]
          + stats["alias"] + stats["sin_match"] == stats["total"],
          "los métodos suman el total")


def test_politica_fija():
    print("\n7. Política fija de coincidencia (B-23)")
    from src.matcher import (
        PISO_BUSQUEDA,
        UMBRAL_CONFIRMADO,
        UMBRAL_PREFERENTE,
    )
    from src.llm import CONFIANZA_MIN_IA, CONFIANZA_OBJETIVO_IA

    check(UMBRAL_CONFIRMADO == 75, f"confirmado = 75 (fue {UMBRAL_CONFIRMADO})")
    check(UMBRAL_PREFERENTE == 65, f"preferente = 65 (fue {UMBRAL_PREFERENTE})")
    check(PISO_BUSQUEDA == 35, f"piso = 35 (fue {PISO_BUSQUEDA})")
    check(CONFIANZA_MIN_IA == 0.60, f"IA mínima = 0.60 (fue {CONFIANZA_MIN_IA})")
    check(CONFIANZA_OBJETIVO_IA == 0.75,
          f"IA objetivo = 0.75 (fue {CONFIANZA_OBJETIVO_IA})")

    m = matcher_de_prueba()
    check(m.umbral == 75 and m.piso == 35,
          f"el Matcher por defecto usa 75/35 (fue {m.umbral}/{m.piso})")


def test_dimensiones_numericas():
    print("\n8. Dimensiones: se comparan como números, no como texto")
    from src.especificacion import (
        comparar_dimensiones,
        extraer_dimensiones,
        limpiar_dimensiones,
    )

    def cmp(a, b):
        return comparar_dimensiones(extraer_dimensiones(a), extraer_dimensiones(b))

    check(cmp("1.80 x 1.80 x 0.20", "180x180x20 cm") == "iguales",
          "1.80x1.80x0.20 == 180x180x20 cm (m vs cm)")
    check(cmp("1800x1800x200 mm", "1.80 x 1.80 x 0.20 m") == "iguales",
          "1800x1800x200 mm == 1.80x1.80x0.20 m (mm vs m)")
    check(cmp('12" x 12"', "30.48 x 30.48 cm") == "iguales",
          '12" == 30.48 cm (pulgadas)')
    check(cmp("1.80x1.80x0.20", "2.00x2.00x0.20") == "distintas",
          "1.80 != 2.00 (no se confunde por redondeo)")
    check(cmp('4" x 8"', "10 x 20 cm") == "distintas", "4x8 pulg != 10x20 cm")
    check(cmp("1.80x1.80x0.20", "0.20") == "", "una sola medida: no comparable")

    sin = limpiar_dimensiones(
        "zapata ZA.01 1.80 x 1.80 x 0.20, 6 varilla No 5, f'c=250 kg/cm2")
    check("1.80" not in sin and "0.20" not in sin,
          f"quita las dimensiones del texto: {sin}")
    check("ZA.01" in sin and "250" in sin and "No 5" in sin,
          f"conserva código, resistencia y refuerzo: {sin}")


def test_dimensiones_en_matcher():
    print("\n9. Matcher: una dimensión distinta no confirma")
    conceptos = [
        {"clave": "ZAP-01", "unidad": "M3",
         "descripcion": "Zapata de concreto f'c=250 kg/cm2 de 1.80 x 1.80 x 0.20 m, "
                        "armada con 6 varillas No. 5 en ambos sentidos",
         "precio_unitario": 4500.0},
        {"clave": "ZAP-02", "unidad": "M3",
         "descripcion": "Zapata de concreto f'c=250 kg/cm2 de 2.00 x 2.00 x 0.20 m, "
                        "armada con 6 varillas No. 5 en ambos sentidos",
         "precio_unitario": 5600.0},
    ]
    m = matcher_de_prueba(ClienteFake(conceptos))

    r = m.emparejar([{
        "id": "Z1", "unidad": "M3", "cantidad": 1,
        "concepto": ("Zapata ZA.08 de concreto f'c=250 kg/cm2 de 1.80 m x 1.80 m "
                     "x 0.20 m, armada con 6 varillas No. 5 en ambos sentidos"),
    }])[0]
    check(r["clave_sugerida"] == "ZAP-01",
          f"elige la zapata de 1.80 (fue {r['clave_sugerida']})")
    check(r["dimensiones"] == "iguales",
          f"marca dimensiones iguales (fue {r['dimensiones']})")
    z2 = [c for c in r["candidatos"] if c["clave"] == "ZAP-02"]
    check(bool(z2) and z2[0]["score"] < 75,
          f"la de 2.00 no se confirma aunque el texto sea casi idéntico: {z2}")
    check(bool(z2) and z2[0]["dimensiones"] == "distintas",
          "la de 2.00 se marca con dimensiones distintas")

    r2 = m.emparejar([{
        "id": "Z2", "unidad": "M3", "cantidad": 1,
        "concepto": ("Zapata de concreto f'c=250 kg/cm2 de 200 x 200 x 20 cm, "
                     "armada con 6 varillas No. 5 en ambos sentidos"),
    }])[0]
    check(r2["clave_sugerida"] == "ZAP-02",
          f"200x200x20 cm elige la de 2.00 (fue {r2['clave_sugerida']})")


def test_bugs_b37_saco_y_alcance():
    print("\n10. B-37: SACO/SACOS homogéneos y alcance (suministro/colocación) preservado")
    from src.matcher import normalizar_unidad, tokens

    check(normalizar_unidad("SACO") == normalizar_unidad("SACOS") == normalizar_unidad("SAC"),
          f"SACO/SACOS/SAC normalizan igual: {normalizar_unidad('SACO')}/{normalizar_unidad('SACOS')}")
    tks = tokens("Suministro y colocación de luminaria LED")
    check("suministro" in tks and "colocacion" in tks,
          f"palabras de alcance se conservan en tokens(): {tks}")


def test_nomenclatura_b27():
    print("\n11. B-27: nomenclatura de proyecto (ZA.01, V-01) como etiqueta, no contenido")
    from src.especificacion import (
        clasificar_tokens,
        extraer_codigos,
        limpiar_codigos,
    )

    # 1) Normalización de formato: ZA.01 == ZA-01 == ZA 01 == ZA01; V-01 == V01
    for txt in ("Zapata ZA.01 de concreto", "Zapata ZA-01 de concreto",
                "Zapata ZA 01 de concreto", "Zapata ZA01 de concreto"):
        check(extraer_codigos(txt) == ["ZA01"], f"{txt!r} -> ZA01 ({extraer_codigos(txt)})")
    for txt in ("Viga V-01 acero", "Viga V01 acero"):
        check(extraer_codigos(txt) == ["V01"], f"{txt!r} -> V01 ({extraer_codigos(txt)})")

    # 2) No confundir especificaciones técnicas con códigos de plano
    tec = "Concreto f'c=250 kg/cm2 armado con varilla No. 5 acero A36 cal 18 en m2"
    check(extraer_codigos(tec) == [], f"no marca términos técnicos como código: {extraer_codigos(tec)}")
    clas = clasificar_tokens("Zapata ZA.01 de 1.80 x 1.80 x 0.20 m f'c=250 varilla No 5")
    check(clas["codigos"] == ["ZA01"] and bool(clas["medidas"])
          and bool(clas["resistencias"]) and bool(clas["refuerzos"]),
          f"clasificar_tokens separa categorías: {clas}")
    check("ZA.01" not in limpiar_codigos("Zapata ZA.01 de concreto"),
          "limpiar_codigos quita la etiqueta")

    # 3) Spec igual con código distinto vs spec distinta con código igual
    conceptos = [
        {"clave": "Z-180", "unidad": "M3", "precio_unitario": 4500.0,
         "descripcion": "Zapata ZA.01 de concreto f'c=250 kg/cm2 de 1.80 x 1.80 x 0.20 m armada varilla No 5"},
        {"clave": "Z-200", "unidad": "M3", "precio_unitario": 5600.0,
         "descripcion": "Zapata ZA.02 de concreto f'c=250 kg/cm2 de 2.00 x 2.00 x 0.20 m armada varilla No 5"},
    ]
    m = matcher_de_prueba(ClienteFake(conceptos))

    # Entrada con código ZA.01 pero spec de 2.00 -> debe elegir Z-200 (spec manda sobre etiqueta)
    r_spec = m.emparejar([{
        "id": "N1", "unidad": "M3", "cantidad": 1,
        "concepto": "Zapata ZA.01 de concreto f'c=250 kg/cm2 de 2.00 x 2.00 x 0.20 m armada varilla No 5",
    }])[0]
    check(r_spec["clave_sugerida"] == "Z-200",
          f"spec distinta con código igual elige la spec correcta Z-200 (fue {r_spec['clave_sugerida']})")
    check("nomenclatura" in (r_spec.get("aviso") or "").lower(),
          f"avisa que ignoró la nomenclatura: {r_spec.get('aviso')!r}")

    # 4) Desempate: misma spec con distintos códigos -> el código del input decide;
    #    si ninguno coincide -> queda preferente (< 75, no confirmado a ciegas).
    empate = [
        {"clave": "V-A", "unidad": "ML", "precio_unitario": 800.0,
         "descripcion": "Viga V-01 de concreto f'c=250 kg/cm2 seccion 20x40 cm"},
        {"clave": "V-B", "unidad": "ML", "precio_unitario": 820.0,
         "descripcion": "Viga V-02 de concreto f'c=250 kg/cm2 seccion 20x40 cm"},
    ]
    m_emp = matcher_de_prueba(ClienteFake(empate))
    r_v02 = m_emp.emparejar([{
        "id": "N2", "unidad": "ML", "cantidad": 5,
        "concepto": "Viga V02 de concreto f'c=250 kg/cm2 seccion 20x40 cm",
    }])[0]
    check(r_v02["clave_sugerida"] == "V-B",
          f"V02 desempata hacia V-02 (V-B): fue {r_v02['clave_sugerida']}")

    r_v09 = m_emp.emparejar([{
        "id": "N3", "unidad": "ML", "cantidad": 5,
        "concepto": "Viga V-09 de concreto f'c=250 kg/cm2 seccion 20x40 cm",
    }])[0]
    check(r_v09["estado"] == "dudoso" and r_v09["score"] == 74.0,
          f"V-09 sin código coincidente en empate queda preferente (estado={r_v09['estado']}, score={r_v09['score']})")


def main():
    print("=== PRUEBAS DE MATCHER ===")
    test_match_exacto_misma_unidad()
    test_match_exacto_ignora_unidad_ajena()
    test_unidad_inexistente_no_toma_precio_ajeno()
    test_fuente_oficial_participa()
    test_normalizacion_unidades()
    test_stats_incluye_oficiales()
    test_politica_fija()
    test_dimensiones_numericas()
    test_dimensiones_en_matcher()
    test_bugs_b37_saco_y_alcance()
    test_nomenclatura_b27()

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
