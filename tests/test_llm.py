"""
test_llm.py
===========
Pruebas de la IA en dos etapas (expansión de consultas + selección estricta)
y de la normalización previa de términos.

No usa red: sustituye `_expandir` / `_llamar` por dobles de prueba.

Ejecutar:  python tests\\test_llm.py
"""

import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src.llm import (  # noqa: E402
    CONFIANZA_MIN_IA,
    EXPANSION_SYSTEM_PROMPT,
    SYSTEM_PROMPT,
    ClienteLLM,
    _confianza_num,
    aplicar_sugerencias,
)
from src.normalizacion import (  # noqa: E402
    canonicalizar_texto,
    expandir_consulta_determinista,
    quitar_medidas,
)

FALLOS = []


def check(cond, msg):
    if cond:
        print(f"  [OK]   {msg}")
    else:
        print(f"  [FALLA] {msg}")
        FALLOS.append(msg)


CATALOGO = {
    "M-001": {"clave": "M-001", "unidad": "M2", "precio_unitario": 320.0,
              "descripcion": "Muro de bloque hueco de concreto 15x20x40 cm"},
    "M-002": {"clave": "M-002", "unidad": "M2", "precio_unitario": 350.0,
              "descripcion": "Muro de bloque de concreto 20x20x40 cm"},
    "M-003": {"clave": "M-003", "unidad": "M3", "precio_unitario": 1500.0,
              "descripcion": "Muro de bloque por m3"},
}


class IndiceFake:
    def __init__(self, catalogo=None):
        self.catalogo = dict(catalogo or CATALOGO)

    def por_clave(self, clave):
        c = self.catalogo.get(clave)
        return dict(c) if c else None


class BuscadorFake:
    """Devuelve candidatos cuando la consulta canonicalizada menciona bloque/muro."""

    def __init__(self):
        self.llamadas = []

    def buscar(self, texto, limite=20, unidad=None):
        self.llamadas.append((texto, unidad))
        q = canonicalizar_texto(texto).lower()
        if "muro" in q and ("bloque" in q or "block" in q):
            return [dict(c) for c in (CATALOGO["M-001"], CATALOGO["M-002"],
                                      CATALOGO["M-003"])]
        if "acero" in q or "varilla" in q:
            return [{"clave": "A-001", "unidad": "KG", "precio_unitario": 45.0,
                     "descripcion": "Acero de refuerzo fy=4200"}]
        return []


class LLMFake(ClienteLLM):
    """Cliente sin red con expansión y selección programables."""

    def __init__(self, consultas_ia=None, respuestas=None):
        self.cfg = {
            "provider": "fake", "model": "fake", "base_url": "http://fake",
            "max_items": 200, "lote": 8, "max_candidatos": 8,
            "max_consultas": 6, "expansion": True,
        }
        self.provider = "fake"
        self.model = "fake"
        self.base_url = "http://fake"
        self.api_key = "fake"
        self.ultimo_error = ""
        self.consultas_ia = consultas_ia or {}
        self.respuestas = respuestas or []
        self.items_expansion = None
        self.items_seleccion = None

    def _expandir(self, conceptos):
        self.items_expansion = conceptos
        return self.consultas_ia

    def _llamar(self, items):
        self.items_seleccion = items
        return list(self.respuestas)


def test_canonicalizacion():
    print("\n1. Normalización previa de términos")
    check(canonicalizar_texto("Muro de block de 20 cms f'c=200")
          == "Muro de bloque de 20 cm fc=200",
          f"block/bloque, cms/cm, f'c/fc: {canonicalizar_texto('Muro de block de 20 cms f\'c=200')}")
    check(canonicalizar_texto("f´c = 250") == "fc = 250",
          "apóstrofe tipográfico f´c -> fc")
    check(canonicalizar_texto("10 pzas.") == "10 pza",
          "pzas -> pza")
    check(quitar_medidas("Muro de bloque de 20 cm") == "Muro de bloque",
          f"quita medida suelta: {quitar_medidas('Muro de bloque de 20 cm')}")
    variantes = expandir_consulta_determinista("Muro de block de 20 cms")
    check(any("bloque" in v.lower() and "cm" in v for v in variantes),
          f"genera variante canónica: {variantes}")
    check(any(v == "Muro de bloque" for v in variantes),
          f"genera variante sin medidas sueltas: {variantes}")

    from tests.fixtures import ClienteFake, matcher_de_prueba
    m = matcher_de_prueba(ClienteFake())
    cands = m.candidatos_para_ia("Muro de block de 20 cms", "M2", n=8)
    cat2 = [c for c in cands if c.get("clave") == "CAT-002"]
    check(bool(cat2), f"candidatos_para_ia encuentra CAT-002 con sinónimos: {cands[:3]}")
    check(bool(cat2) and cat2[0].get("misma_unidad") is True,
          "candidato marcado con misma_unidad=True")


def test_resolver_dos_etapas():
    print("\n2. Dos etapas: expansión -> búsqueda -> selección sobre candidatos")
    fila = {
        "id_entrada": "X1",
        "concepto_entrada": "Muro de block de 20 cms",
        "unidad_entrada": "M2",
        "cantidad": 10,
        "estado": "sin_match",
        "candidatos": [],
        "clave_sugerida": "",
        "score": 0,
    }
    cliente = BuscadorFake()
    llm = LLMFake(
        consultas_ia={"X1": ["muro de bloque 20 cm", "muro bloque hueco"]},
        respuestas=[{
            "id": "X1", "clave": "M-001", "confianza": 0.90,
            "motivo": "misma unidad y bloque de 20 cm equivalente",
            "alternativas": [{"clave": "M-002", "motivo": "20x20x40"}],
            "ajustes_sugeridos": ["Revisar desperdicio"],
        }],
    )
    stats = {}
    sug = llm.resolver([fila], buscar=cliente.buscar, stats=stats)

    check(llm.items_expansion and llm.items_expansion[0]["id"] == "X1",
          "fase 1 recibe el concepto pendiente")
    check(any("muro de bloque 20 cm" in q for q, _ in cliente.llamadas),
          f"la app ejecuta la consulta generada por la IA: {cliente.llamadas}")
    check(any("muro de bloque" == q.lower() for q, _ in cliente.llamadas),
          f"también ejecuta la variante determinista: {cliente.llamadas}")

    # El bug anterior: los candidatos recuperados no llegaban al prompt ni a
    # la validación. Ahora deben estar en fila["candidatos"] y en los items.
    check(len(fila.get("candidatos") or []) >= 2,
          f"candidatos recuperados guardados en el resultado: {len(fila.get('candidatos') or [])}")
    check(fila.get("candidatos_busqueda") is True,
          "marca candidatos_busqueda=True para trazabilidad")
    items_sel = (llm.items_seleccion or [{}])[0]
    cands_sel = items_sel.get("candidatos") or []
    check(bool(cands_sel), f"fase 2 recibe candidatos (bug corregido): {cands_sel[:1]}")
    check(all("misma_unidad" in c for c in cands_sel),
          "cada candidato enviado trae misma_unidad")
    m1 = [c for c in cands_sel if c["clave"] == "M-001"]
    m3 = [c for c in cands_sel if c["clave"] == "M-003"]
    check(bool(m1) and m1[0]["misma_unidad"] is True, "M-001 misma_unidad=True")
    check(bool(m3) and m3[0]["misma_unidad"] is False, "M-003 (M3) misma_unidad=False")
    check(cands_sel[0]["clave"] != "M-003",
          "los de la misma unidad se ordenan primero")

    check(stats["pendientes"] == 1 and stats["enviados"] == 1,
          f"stats de envío: {stats}")
    check(stats["expandidos"] == 1 and stats["consultas"] >= 2
          and stats["candidatos_extra"] == 1,
          f"stats de expansión/búsqueda: {stats}")

    check(len(sug) == 1 and sug[0]["clave"] == "M-001",
          f"sugerencias devueltas: {sug}")
    aplicadas = aplicar_sugerencias([fila], IndiceFake(), sug)
    check(aplicadas == 1, f"aplicada 1 sugerencia (fue {aplicadas})")
    check(fila["clave_sugerida"] == "M-001", "clave aplicada")
    check(fila["estado"] == "confirmado_ia", f"estado confirmado_ia (fue {fila['estado']})")
    alts = fila.get("alternativas_ia") or []
    check(bool(alts) and alts[0]["clave"] == "M-002"
          and alts[0]["descripcion"].startswith("Muro"),
          f"alternativas validadas y enriquecidas: {alts}")
    check(fila.get("ajustes_ia") == ["Revisar desperdicio"],
          f"ajustes sugeridos guardados: {fila.get('ajustes_ia')}")


def test_seleccion_rechaza_unidad_distinta():
    print("\n3. Selección rechaza candidato de otra unidad (aunque la IA lo elija)")
    fila = {
        "id_entrada": "X2",
        "concepto_entrada": "Muro de block",
        "unidad_entrada": "M2",
        "cantidad": 5,
        "estado": "dudoso",
        "candidatos": [{"clave": "M-003", "descripcion": "Muro de bloque por m3",
                        "unidad": "M3", "precio_unitario": 1500.0,
                        "misma_unidad": False}],
        "clave_sugerida": "",
    }
    sug = [{"id": "X2", "clave": "M-003", "confianza": 0.95,
            "motivo": "parece el mismo muro"}]
    aplicadas = aplicar_sugerencias([fila], IndiceFake(), sug)
    check(aplicadas == 0, f"no se aplica precio de otra unidad (aplicadas={aplicadas})")
    check(fila.get("clave_ia") is None, "clave_ia inválida queda None")
    check(fila.get("clave_sugerida") == "", "no se pisa clave_sugerida")
    check(fila.get("estado") == "dudoso", "el estado sigue dudoso")
    check(fila.get("motivo_ia") == "parece el mismo muro",
          "se conserva el motivo para revisión")


def test_clave_inventada_y_confianza_texto():
    print("\n4. Rechaza claves inventadas y tolera confianza Alta/Media/Baja")
    fila = {
        "id_entrada": "X3",
        "concepto_entrada": "Muro de block",
        "unidad_entrada": "M2",
        "cantidad": 5,
        "estado": "dudoso",
        "candidatos": [{"clave": "M-001", "descripcion": "Muro de bloque",
                        "unidad": "M2", "precio_unitario": 320.0,
                        "misma_unidad": True}],
        "clave_sugerida": "",
    }
    inventada = [{"id": "X3", "clave": "NO-EXISTE", "confianza": "Alta",
                  "motivo": "inventada"}]
    check(aplicar_sugerencias([fila], IndiceFake(), inventada) == 0,
          "clave inventada no se aplica")
    check(fila.get("clave_ia") is None, "clave inventada no queda como clave_ia")

    etiqueta = [{"id": "X3", "clave": "M-001", "confianza": "Alta",
                 "motivo": "equivalente"}]
    check(_confianza_num("Alta") == 0.9, "_confianza_num('Alta') == 0.9")
    check(_confianza_num("media") == 0.65, "_confianza_num('media') == 0.65")
    check(_confianza_num("baja") == 0.35, "_confianza_num('baja') == 0.35")
    check(_confianza_num("basura") == 0.0, "texto no reconocido -> 0.0 sin excepción")
    aplicadas = aplicar_sugerencias([fila], IndiceFake(), etiqueta)
    check(aplicadas == 1 and fila["estado"] == "confirmado_ia",
          f"confianza texto Alta se normaliza y aplica (estado={fila['estado']})")
    check(CONFIANZA_MIN_IA == 0.60, "la política fija de 60 % se mantiene")


def test_prompts_cerrados():
    print("\n5. Prompts: fase 1 sin elegir claves, fase 2 con esquema cerrado")
    check("NO elijas claves" in EXPANSION_SYSTEM_PROMPT
          and "consultas" in EXPANSION_SYSTEM_PROMPT,
          "prompt de expansión pide solo consultas")
    check("suministro" in EXPANSION_SYSTEM_PROMPT.lower()
          and "colocación" in EXPANSION_SYSTEM_PROMPT
          and "Desglose de alcance" in EXPANSION_SYSTEM_PROMPT,
          "prompt de expansión desglosa alcance suministro/colocación")
    check("abreviaturas" in EXPANSION_SYSTEM_PROMPT.lower()
          and "hidrosanitarias" in EXPANSION_SYSTEM_PROMPT
          and "eléctricas" in EXPANSION_SYSTEM_PROMPT,
          "prompt de expansión incluye abreviaturas por especialidad")
    check("SOLO puedes usar claves de la lista de candidatos" in SYSTEM_PROMPT,
          "prompt de selección restringe a candidatos")
    for campo in ("misma_unidad", "confianza", "motivo",
                  "alternativas", "ajustes_sugeridos"):
        check(campo in SYSTEM_PROMPT, f"esquema de selección incluye {campo}")
    check("DIMENSIONES Y MEDIDAS" in SYSTEM_PROMPT
          and "tolerancia" in SYSTEM_PROMPT.lower()
          and "dimensiones` es 'distintas'" in SYSTEM_PROMPT,
          "prompt de selección explica comparación numérica de medidas")
    check("ALCANCE:" in SYSTEM_PROMPT
          and "suministro y colocación" in SYSTEM_PROMPT.lower(),
          "prompt de selección distingue alcance suministro vs colocación")


def test_revision_columnas_ia(tmp):
    print("\n6. Hoja Revisión escribe alternativas y ajustes de la IA")
    from openpyxl import load_workbook
    from src.constructor import construir_presupuesto
    from tests.fixtures import (
        APUFake, ClienteFake, ENTRADA, PROYECTO, RAIZ, matcher_de_prueba,
    )

    cliente = ClienteFake()
    matcher = matcher_de_prueba(cliente)
    resultados = matcher.emparejar(ENTRADA)
    resultados[0].update({
        "clave_ia": "CAT-001", "confianza_ia": 0.9, "motivo_ia": "exacto",
        "alternativas_ia": [{"clave": "CAT-002", "motivo": "similar",
                             "descripcion": "Muro", "unidad": "M2"}],
        "ajustes_ia": ["Revisar desperdicio", "Incluir andamios"],
    })
    ruta = construir_presupuesto(
        ruta_plantilla=str(RAIZ / "plantillas" / "machote.xlsx"),
        proyecto=PROYECTO,
        resultados_matcheo=resultados,
        carpeta_salida=str(tmp),
        usar_timestamp=False,
        apu_provider=APUFake(),
        incluir_revision=True,
        validar=False,
        recalcular=False,
        usar_pu_oficial=False,
    )
    wb = load_workbook(ruta)
    ws = wb["Revision"]
    headers = [c.value for c in ws[4]]
    check("Alternativas IA" in headers and "Ajustes IA" in headers,
          f"columnas IA extendidas en Revision: {headers[-5:]}")
    fila = None
    for r in range(5, ws.max_row + 1):
        if ws.cell(row=r, column=1).value == resultados[0]["id_entrada"]:
            fila = r
            break
    check(fila is not None, "se encontró la fila del concepto con IA")
    if fila:
        i_alt = headers.index("Alternativas IA") + 1
        i_ajs = headers.index("Ajustes IA") + 1
        check("CAT-002" in str(ws.cell(row=fila, column=i_alt).value),
              f"alternativa escrita: {ws.cell(row=fila, column=i_alt).value}")
        check("Revisar desperdicio" in str(ws.cell(row=fila, column=i_ajs).value),
              f"ajuste escrito: {ws.cell(row=fila, column=i_ajs).value}")
    wb.close()


def test_guardrails_b32_y_b33():
    print("\n7. B-32/B-33: sin precios al LLM, bloqueo dimensiones distintas, tokens duplicados y 429")
    from src.llm import _payload_candidato, _es_modelo_razonamiento

    # 1) _payload_candidato NO incluye precio_unitario
    p = _payload_candidato({
        "clave": "M-001", "descripcion": "Muro", "unidad": "M2",
        "precio_unitario": 999.99, "misma_unidad": True, "score": 80,
        "dimensiones": "iguales",
    })
    check("precio_unitario" not in p, f"no envía precio_unitario al LLM: {p}")

    # 2) Bloqueo programático de dimensiones == 'distintas'
    fila_dim = {
        "id_entrada": "D1",
        "concepto_entrada": "Muro de block de 20 cm",
        "unidad_entrada": "M2",
        "cantidad": 10,
        "estado": "dudoso",
        "candidatos": [{"clave": "M-001", "descripcion": "Muro 15x20x40",
                        "unidad": "M2", "precio_unitario": 320.0,
                        "misma_unidad": True, "dimensiones": "distintas"}],
        "clave_sugerida": "",
    }
    ap_dim = aplicar_sugerencias(
        [fila_dim], IndiceFake(),
        [{"id": "D1", "clave": "M-001", "confianza": 0.95, "motivo": "similar"}],
    )
    check(ap_dim == 0, f"dimensiones distintas bloqueado en código (ap={ap_dim})")
    check(fila_dim.get("clave_ia") is None, "clave_ia bloqueada queda None")
    check(any("dimensiones distintas" in a for a in (fila_dim.get("ajustes_ia") or [])),
          f"registra nota de bloqueo en ajustes_ia: {fila_dim.get('ajustes_ia')}")

    # 3) Dos filas con el mismo id_entrada no colisionan (B-32)
    dup1 = {
        "id_entrada": "DUP", "concepto_entrada": "Muro 15", "unidad_entrada": "M2",
        "cantidad": 5, "estado": "dudoso", "clave_sugerida": "",
        "candidatos": [{"clave": "M-001", "descripcion": "M15", "unidad": "M2",
                        "misma_unidad": True}],
    }
    dup2 = {
        "id_entrada": "DUP", "concepto_entrada": "Muro 20", "unidad_entrada": "M2",
        "cantidad": 8, "estado": "dudoso", "clave_sugerida": "",
        "candidatos": [{"clave": "M-002", "descripcion": "M20", "unidad": "M2",
                        "misma_unidad": True}],
    }
    progreso = []
    llm_dup = LLMFake(respuestas=[
        {"id": "DUP", "clave": "M-001", "confianza": 0.9, "motivo": "primero"},
        {"id": "DUP#2", "clave": "M-002", "confianza": 0.9, "motivo": "segundo"},
    ])
    sug_dup = llm_dup.resolver([dup1, dup2], on_progreso=lambda e, a, t: progreso.append((e, a, t)))
    check([it["id"] for it in llm_dup.items_seleccion] == ["DUP", "DUP#2"],
          f"tokens únicos enviados al LLM: {[it['id'] for it in llm_dup.items_seleccion]}")
    check(bool(progreso), f"callback on_progreso invocado: {progreso}")
    ap_dup = aplicar_sugerencias([dup1, dup2], IndiceFake(), sug_dup)
    check(ap_dup == 2 and dup1["clave_sugerida"] == "M-001" and dup2["clave_sugerida"] == "M-002",
          f"ambos duplicados resuelven su propia clave: {dup1['clave_sugerida']}, {dup2['clave_sugerida']}")

    # 4) Anti prompt-injection en ambos prompts y detección de modelos razonadores
    check("SEGURIDAD:" in EXPANSION_SYSTEM_PROMPT and "SEGURIDAD:" in SYSTEM_PROMPT,
          "ambos prompts incluyen regla anti prompt-injection")
    check(_es_modelo_razonamiento("deepseek-reasoner") and _es_modelo_razonamiento("deepseek/deepseek-r1"),
          "detecta modelos de razonamiento")
    check(not _es_modelo_razonamiento("deepseek-chat"),
          "no marca deepseek-chat como razonador")


def main():
    print("=== PRUEBAS DE IA EN DOS ETAPAS ===")
    test_canonicalizacion()
    test_resolver_dos_etapas()
    test_seleccion_rechaza_unidad_distinta()
    test_clave_inventada_y_confianza_texto()
    test_prompts_cerrados()
    with tempfile.TemporaryDirectory() as tmp:
        test_revision_columnas_ia(tmp)
    test_guardrails_b32_y_b33()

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
