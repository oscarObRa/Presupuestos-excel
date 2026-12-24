"""
matcher.py
==========
Emparejador de conceptos usando el contrato oficial del repo de costos (Nivel 3).

Estrategia:
1. Usa ClienteCosteo.buscar() (buscador oficial Nivel 3) como fuente primaria de candidatos.
2. Re-rankea con IDF + token_set_ratio + cobertura ponderada.
3. Filtro duro por unidad incompatible.

Uso:
    from src.matcher import Matcher
    from src.costeo_client import ClienteCosteo

    cliente = ClienteCosteo()  # descubre repo automáticamente
    m = Matcher(cliente=cliente)  # regla fija: 75 confirmado / 35 piso (B-23)
    resultados = m.emparejar(conceptos_entrada)
"""

import re
import math
import unicodedata
from collections import defaultdict, Counter
from typing import Optional, List, Dict

from rapidfuzz import fuzz, process

from src.costeo_client import ClienteCosteo
from src.especificacion import (
    comparar_dimensiones,
    describir as describir_dimensiones,
    extraer_dimensiones,
    limpiar_dimensiones,
)
from src.normalizacion import canonicalizar_texto, expandir_consulta_determinista


# =============================================================================
# Normalización
# =============================================================================

def normalizar(texto: str) -> str:
    """Normaliza texto: equivalencias, sin acentos, minúsculas, sin puntuación."""
    texto = canonicalizar_texto(str(texto or "").strip())
    texto = unicodedata.normalize("NFKD", texto)
    texto = texto.encode("ascii", "ignore").decode("ascii").lower()
    texto = re.sub(r"[^a-z0-9 ]", " ", texto)
    texto = re.sub(r"\s+", " ", texto)
    return texto


def normalizar_unidad(unidad: str) -> str:
    """Normaliza unidad (conserva mayúsculas comunes: M2, M3, ML, KG, PZA, etc.).

    Homologa variantes ortográficas antes de comparar: M²/M3/m3/"M 2", "PZA.",
    "metro  lineal", etc. La comparación de unidades debe ser estricta: una
    descripción idéntica con otra unidad NO puede trazer el precio de esa otra
    unidad.
    """
    txt = str(unidad or "").strip().upper()
    txt = txt.replace("²", "2").replace("³", "3")
    txt = re.sub(r"[^A-Z0-9 ]", " ", txt)          # quita . , " ( ) etc.
    txt = re.sub(r"\s+", " ", txt).strip()
    txt = re.sub(r"^([A-Z]+)\s+(\d+)$", r"\1\2", txt)   # "M 2" -> "M2"
    sinonimos = {
        "METRO CUADRADO": "M2", "METROS CUADRADOS": "M2", "M2": "M2",
        "METRO CUBICO": "M3", "METROS CUBICOS": "M3", "M3": "M3",
        "METRO LINEAL": "ML", "METROS LINEALES": "ML", "ML": "ML",
        "KILOGRAMO": "KG", "KILOGRAMOS": "KG", "KG": "KG",
        "PIEZA": "PZA", "PIEZAS": "PZA", "PZA": "PZA",
        "LOTE": "LOTE", "SISTEMA": "SIS", "SIS": "SIS",
        "JORNADA": "JOR", "JOR": "JOR", "SACO": "SAC", "SACOS": "SACO",
        "TONELADA": "TON", "TON": "TON", "LITRO": "LT", "LT": "LT",
    }
    return sinonimos.get(txt, txt)


# Stopwords en español + palabras de relleno típicas de presupuestos
STOPWORDS = set("""
de del la el los las en para con por y o u a al un una uno unos unas
tipo segun proyecto obra obras m2 m3 ml kg pza lote sistema jor jornal
suministro suministrar habilitado habilitar instalacion instalar colocacion colocar
elaboracion elaborar aplicacion aplicar acabado acabados material materiales
mano equipo herramienta necesario necesarios correcta correcto ejecucion ejecutar
pieza piezas servicio servicios incluye incluyendo incluidas incluidos hasta
mediante sobre entre cada todo toda todos todas su sus del al como mas
cm mm mts mts2 mts3 m m2 m3 kg pza pzas lote lt saco sacos ton tonelada
suministro suministrar habilitado habilitar instalacion instalar colocacion colocar
elaboracion elaborar aplicacion aplicar acabado acabados material materiales
mano equipo herramienta necesario necesarios correcta correcto ejecucion ejecutar
pieza piezas servicio servicios incluye incluyendo incluidas incluidos hasta
mediante sobre entre cada todo toda todos todas su sus del al como mas
cm mm mts mts2 mts3 m m2 m3 kg pza pzas lote lt saco sacos ton tonelada
suministro suministrar habilitado habilitar instalacion instalar colocacion colocar
elaboracion elaborar aplicacion aplicar acabado acabados material materiales
mano equipo herramienta necesario necesarios correcta correcto ejecucion ejecutar
pieza piezas servicio servicios incluye incluyendo incluidas incluidos hasta
mediante sobre entre cada todo toda todos todas su sus del al como mas
cm mm mts mts2 mts3 m m2 m3 kg pza pzas lote lt saco sacos ton tonelada
""".split())


def tokens(texto: str) -> list[str]:
    """Tokens significativos (sin stopwords, longitud > 1)."""
    return [t for t in normalizar(texto).split() if t not in STOPWORDS and len(t) > 1]


# =============================================================================
# Política fija de coincidencia (B-23)
# =============================================================================
# Regla del producto, no configurable: no se expone en la UI, ni en
# config.yaml, ni en la CLI. Los tests pueden pasar umbral/piso explícitos
# para ejercitar el scoring, pero la app y el CLI usan siempre estos valores.
UMBRAL_CONFIRMADO = 75   # score >= 75 -> confirmado
UMBRAL_PREFERENTE = 65   # mejor candidato preferente antes de bajar más
PISO_BUSQUEDA = 35       # score < 35 -> sin_match (no encontrado)


# =============================================================================
# Matcher (usa ClienteCosteo como fuente)
# =============================================================================

class Matcher:
    """Emparejador mejorado usando ClienteCosteo (buscador oficial Nivel 3)."""

    def __init__(self, cliente: "ClienteCosteo", umbral: int = UMBRAL_CONFIRMADO,
                 piso: int = PISO_BUSQUEDA,
                 aliases: Optional[dict] = None, locales: Optional[dict] = None):
        """
        Args:
            cliente: ClienteCosteo ya inicializado (con repo descubierto).
            umbral: score mínimo (0-100) para estado 'confirmado'. Fijo en 75
                para la app/CLI; los tests pueden pasarlo explícito.
            piso: score mínimo (0-100) para incluir como 'dudoso' (debajo ->
                sin_match). Fijo en 35 para la app/CLI.
            aliases: dict texto+unidad normalizados -> registro de alias local.
            locales: dict LOCAL-xxxx -> concepto local (B-18).
        """
        self.cliente = cliente
        self.umbral = max(0, min(100, umbral))
        self.piso = max(0, min(100, piso))
        self._aliases = dict(aliases or {})
        self._locales = dict(locales or {})

        # Dimensiones: se comparan como NÚMEROS (con equivalencias de unidad),
        # no como texto. Se excluyen del score de palabras para que `1.80` no
        # contamine con `1 80`.
        self._tdims: list[list] = []
        self._tsin: list[str] = []

        # Pre-cargar todos los conceptos del catálogo para scoring IDF
        self._conceptos = cliente.todos()
        self._tstr: list[str] = []
        self._tset: list[set] = []
        self._unidad: list[str] = []
        self._por_unidad: dict[str, list[int]] = defaultdict(list)
        # descripcion normalizada -> TODOS los conceptos con esa descripcion
        # (pueden existir la misma descripcion en unidades distintas)
        self._por_desc: dict[str, list[dict]] = defaultdict(list)
        # clave del catalogo -> indices en self._conceptos (la fuente oficial
        # devuelve claves; sin este mapa los candidatos oficiales se pierden)
        self._clave_a_idx: dict[str, list[int]] = defaultdict(list)

        for i, c in enumerate(self._conceptos):
            desc_c = c.get("descripcion")
            sin_dim = limpiar_dimensiones(desc_c)
            self._tdims.append(extraer_dimensiones(desc_c))
            self._tsin.append(normalizar(sin_dim))
            tk = tokens(sin_dim)
            tset = set(tk)
            tstr = " ".join(sorted(tset))
            uni = normalizar_unidad(c.get("unidad"))
            self._tstr.append(tstr)
            self._tset.append(tset)
            self._unidad.append(uni)
            self._por_unidad[uni].append(i)
            dn = normalizar(desc_c)
            if dn:
                self._por_desc[dn].append(c)
            clave = c.get("clave")
            if clave:
                self._clave_a_idx[str(clave)].append(i)

        # IDF: rareza de cada token en el catálogo
        df = Counter()
        for tset in self._tset:
            for t in tset:
                df[t] += 1
        n_total = max(1, len(self._conceptos))
        self._idf = {t: math.log(n_total / (1 + d)) for t, d in df.items()}
        idf_vals = sorted(self._idf.values())
        self._idf_mediana = idf_vals[len(idf_vals) // 2] if idf_vals else 0.0

    def emparejar(self, conceptos_entrada: list[dict]) -> list[dict]:
        """Empareja todos los conceptos de entrada. Retorna lista de resultados."""
        return [self._emparejar_uno(c) for c in conceptos_entrada]

    def _emparejar_uno(self, ce: dict) -> dict:
        id_entrada = ce.get("id", "")
        partida = ce.get("partida", "")
        subpartida = ce.get("subpartida", "")
        desc_entrada = ce.get("concepto", "")
        unidad_entrada = ce.get("unidad", "")
        cantidad = ce.get("cantidad", 0)

        base = {
            "id_entrada": id_entrada,
            "partida": partida,
            "subpartida": subpartida,
            "concepto_entrada": desc_entrada,
            "unidad_entrada": unidad_entrada,
            "cantidad": cantidad,
        }

        desc_norm = normalizar(desc_entrada)
        # Para PUNTUAR se excluyen las dimensiones: se comparan como números
        # (con equivalencias m/cm/mm/pulg), no como texto (`1.80` no es `1 80`).
        desc_sin_dim = limpiar_dimensiones(desc_entrada)
        desc_norm_scoring = normalizar(desc_sin_dim)
        dims_entrada = extraer_dimensiones(desc_entrada)
        q_uni = normalizar_unidad(unidad_entrada)
        q_tokens = tokens(desc_sin_dim)
        q_set = set(q_tokens)
        q_str = " ".join(sorted(q_set))

        # 0. Alias local (B-18): aprendizaje explícito texto+unidad -> clave.
        #    Manda sobre exacto/fuzzy/IA porque es una decisión del usuario.
        aviso = ""
        alias = self._aliases.get(f"{desc_norm}||{q_uni}")
        if alias:
            clave_alias = str(alias.get("clave") or "")
            if clave_alias.upper().startswith("LOCAL-"):
                reg = self._locales.get(clave_alias)
                if reg:
                    # El alias se guardó para esta unidad, pero el destino pudo
                    # cambiar: nunca se aplica un precio de otra unidad.
                    if normalizar_unidad(reg.get("unidad")) == q_uni:
                        return {
                            **base,
                            "clave_sugerida": clave_alias,
                            "descripcion_sugerida": reg.get("descripcion", ""),
                            "unidad_sugerida": reg.get("unidad", ""),
                            "score": 100.0,
                            "metodo": "alias",
                            "estado": "confirmado",
                            "pu_sugerido": reg.get("pu", 0),
                            "candidatos": [],
                            "aviso": "",
                        }
                    aviso = (f"El alias apunta al concepto local {clave_alias}, "
                             f"que está en unidad "
                             f"{normalizar_unidad(reg.get('unidad')) or '(sin unidad)'}"
                             f"; la entrada solicita {q_uni or '(sin unidad)'}. "
                             f"No se aplicó el precio de otra unidad.")
                else:
                    aviso = (f"El alias apunta al concepto local {clave_alias}, que ya "
                             f"no existe; se ignoró.")
            else:
                idxs = self._clave_a_idx.get(clave_alias) or []
                if idxs:
                    c = self._conceptos[idxs[0]]
                    if normalizar_unidad(c.get("unidad")) == q_uni:
                        return {
                            **base,
                            "clave_sugerida": c.get("clave", ""),
                            "descripcion_sugerida": self._desc_mostrable(c),
                            "unidad_sugerida": c.get("unidad", ""),
                            "score": 100.0,
                            "metodo": "alias",
                            "estado": "confirmado",
                            "pu_sugerido": c.get("precio_unitario", 0),
                            "candidatos": [],
                            "aviso": "",
                        }
                    aviso = (f"El alias apunta a la clave {clave_alias}, que está "
                             f"en unidad "
                             f"{normalizar_unidad(c.get('unidad')) or '(sin unidad)'}"
                             f"; la entrada solicita {q_uni or '(sin unidad)'}. "
                             f"No se aplicó el precio de otra unidad.")
                else:
                    aviso = (f"El alias apunta a la clave {clave_alias}, que ya no "
                             f"está en el catálogo; se ignoró.")

        # 1. Match exacto por descripción normalizada Y unidad compatible.
        #    Una descripción idéntica con OTRA unidad no puede traer su precio:
        #    se asignaría un PU de una unidad distinta (error de hasta 1000×).
        c_exacto = self._concepto_exacto(desc_norm, q_uni)
        if c_exacto is not None:
            return {
                **base,
                "clave_sugerida": c_exacto.get("clave", ""),
                "descripcion_sugerida": c_exacto.get("descripcion", ""),
                "unidad_sugerida": c_exacto.get("unidad", ""),
                "score": 100.0,
                "metodo": "exacto",
                "estado": "confirmado",
                "pu_sugerido": c_exacto.get("precio_unitario", 0),
                "candidatos": [],
                "aviso": aviso,
            }

        # Aviso: la descripción existe en el catálogo pero con otra(s) unidad(es)
        otros = self._por_desc.get(desc_norm) or []
        if otros:
            unidades = sorted({normalizar_unidad(x.get("unidad")) for x in otros})
            aviso_unidad = (f"La descripción existe en el catálogo con unidad(es) "
                            f"{', '.join(u or '(sin unidad)' for u in unidades)}; "
                            f"la entrada solicita {q_uni or '(sin unidad)'}. "
                            f"No se aplicó el precio de otra unidad.")
            aviso = f"{aviso} {aviso_unidad}".strip()

        # 2. Buscar candidatos con ClienteCosteo.buscar() (fuente oficial Nivel 3)
        candidatos_oficiales: set[int] = set()
        if self.cliente:
            try:
                oficiales = self.cliente.buscar(desc_entrada, limite=10)
                for o in oficiales:
                    for idx in self._clave_a_idx.get(str(o.get("clave")), ()):
                        candidatos_oficiales.add(idx)
            except Exception:
                pass

        # 2b. Búsqueda fuzzy con rapidfuzz (fallback)
        if not self._tstr:
            return {**base, "clave_sugerida": "", "descripcion_sugerida": "",
                    "unidad_sugerida": "", "score": 0, "metodo": "sin_match",
                    "estado": "sin_match", "pu_sugerido": 0, "candidatos": [],
                    "aviso": aviso}

        q_str = " ".join(sorted(set(tokens(desc_sin_dim))))
        resultados_fuzzy = process.extract(
            q_str, self._tstr, scorer=fuzz.token_set_ratio, limit=10
        )

        # Combinar candidatos oficiales + fuzzy
        candidatos_idx = set()
        for idx in candidatos_oficiales:
            candidatos_idx.add(idx)
        for _, _, idx in resultados_fuzzy:
            candidatos_idx.add(idx)

        # Evaluar cada candidato
        candidatos = []
        for idx in candidatos_idx:
            c = self._conceptos[idx]
            # Filtro duro por unidad
            if self._unidad[idx] != normalizar_unidad(unidad_entrada):
                continue

            tset = self._tset[idx]

            def _en_candidato(t: str) -> bool:
                # Token presente por igualdad o prefijo (singular/plural y
                # variantes morfológicas simples). Se descartó la contención
                # bidireccional ('t in x or x in t'): hacía pasar cualquier
                # fragmento como coincidencia (p.ej. '12' dentro de '120').
                return (t in tset
                        or any(x.startswith(t) for x in tset)
                        or any(t.startswith(x) for x in tset if len(x) >= 3))

            # La cobertura cuenta solo tokens con contenido discriminante: los
            # dígitos puros son dimensiones (12, 20, 40...) y no deben cubrir
            # ni consumir cobertura por sí solos.
            tokens_info = [t for t in q_set if not t.isdigit()]

            # Cobertura EXACTA/prefijo de la entrada por el candidato
            hay = sum(1 for t in tokens_info if _en_candidato(t))
            cov = hay / len(tokens_info) if tokens_info else 0

            # token_set_ratio otorga ~100 cuando el candidato es SUBCONJUNTO de
            # tokens de la entrada (p.ej. descripción-cápsula '12"Ø.' dentro de
            # una entrada de 30 tokens) y dispara confirmados absurdos.
            # Se toma min(token_set, token_sort + 12): tolera orden distinto y
            # detalle extra en la entrada, pero castiga el desbalance real.
            cand_norm = self._tsin[idx]
            sc = min(
                fuzz.token_set_ratio(cand_norm, desc_norm_scoring),
                fuzz.token_sort_ratio(cand_norm, desc_norm_scoring) + 12,
            )
            comb = 0.6 * sc + 0.4 * cov * 100

            # Un candidato debe compartir al menos 2 tokens con contenido para
            # poder confirmar; con menos queda como máximo 'dudoso' (piso).
            if hay < 2:
                comb = min(comb, self.piso)

            bonus = 8 if any(self._idf.get(t, 0) >= self._idf_mediana for t in q_set & tset) else 0
            comb = min(100, comb + bonus)

            # Dimensiones: numéricas, con equivalencias de unidad.
            #   iguales   -> bonus (misma medida aunque cambie el formato)
            #   distintas -> nunca confirmado (es otro concepto)
            veredicto = comparar_dimensiones(dims_entrada, self._tdims[idx])
            if veredicto == "distintas":
                comb = min(comb, self.umbral - 1)
            elif veredicto == "iguales":
                comb = min(100, comb + 10)

            candidatos.append((comb, sc, idx, veredicto))

        if not candidatos:
            return {**base, "clave_sugerida": "", "descripcion_sugerida": "",
                    "score": 0, "metodo": "sin_match", "estado": "sin_match",
                    "pu_sugerido": 0, "candidatos": [], "aviso": aviso}

        candidatos.sort(reverse=True, key=lambda x: x[0])
        mejor_score, _, idx_best, ver_best = candidatos[0]
        best = self._conceptos[idx_best]

        if mejor_score >= self.umbral:
            estado = "confirmado"
        elif mejor_score >= self.piso:
            estado = "dudoso"
        else:
            estado = "sin_match"

        if ver_best == "distintas":
            aviso = (f"{aviso} Las dimensiones no coinciden: entrada "
                     f"{describir_dimensiones(dims_entrada)} vs candidato "
                     f"{describir_dimensiones(self._tdims[idx_best])}.").strip()

        # Candidatos top-5 para revisión
        top_candidatos = []
        for comb, sc, idx, ver in candidatos[:5]:
            c = self._conceptos[idx]
            top_candidatos.append({
                "clave": c.get("clave", ""),
                "descripcion": self._desc_mostrable(c),
                "unidad": c.get("unidad", ""),
                "precio_unitario": c.get("precio_unitario", 0),
                "score": round(comb, 1),
                "dimensiones": ver,
            })

        return {
            **base,
            "clave_sugerida": best.get("clave", ""),
            "descripcion_sugerida": self._desc_mostrable(best),
            "unidad_sugerida": best.get("unidad", ""),
            "score": round(mejor_score, 1),
            "metodo": "oficial" if idx_best in candidatos_oficiales else "fuzzy",
            "estado": estado,
            "dimensiones": ver_best,
            "pu_sugerido": best.get("precio_unitario", 0),
            "candidatos": top_candidatos,
            "aviso": aviso,
        }

    @staticmethod
    def _desc_mostrable(c: dict) -> str:
        """Descripción mostrable del candidato.

        Algunas claves del catálogo traen `descripcion` reducida a un
        fragmento (p.ej. la dimensión '12"Ø.') mientras el texto real está en
        `nivel_2` (jerarquía del paquete). Para mostrar/cotizar se prefiere el
        texto completo cuando el fragmento no alcanza a describir nada.
        """
        desc = str(c.get("descripcion") or "").strip()
        if len(desc) >= 15:
            return desc
        for alt in ("nivel_2", "nivel_3", "nivel_1"):
            alt_txt = str(c.get(alt) or "").strip()
            if len(alt_txt) > len(desc):
                return alt_txt
        return desc

    def candidatos_para_ia(self, texto: str, unidad: str = "", n: int = 8) -> list[dict]:
        """Top-N candidatos por similitud SIN cortes de umbral ni de unidad.

        Para la IA. `_emparejar_uno` filtra candidatos por unidad y umbral
        porque auto-aplicar un precio de otra unidad es peligroso; pero la IA
        es un juez semántico: puede evaluar candidatos que el matcher
        mecánico no puede usar y devolver null. Sirve sobre todo para
        conceptos que quedaron `sin_match` con 0 candidatos (todo fue
        filtrado): sin esto la IA nunca los veía y no podía ayudar.

        Los candidatos se ordenan primero los de la misma unidad (la IA
        respeta la unidad, así que verlos separados ayuda a decidir).
        """
        q_tokens = set(tokens(limpiar_dimensiones(texto)))
        if not q_tokens:
            return []
        desc_norm = normalizar(limpiar_dimensiones(texto))
        dims_texto = extraer_dimensiones(texto)
        q_uni = normalizar_unidad(unidad)

        # Consultas: variantes deterministas (canonicaliza block/bloque,
        # cms/cm, f'c/fc y quita medidas sueltas para no perder conceptos
        # descritos con dimensiones compuestas).
        consultas = expandir_consulta_determinista(texto)

        # 1) Fuzzy sobre TODOS los conceptos (sin corte por unidad ni umbral)
        idxs = set()
        for q in consultas:
            q_tk = set(tokens(limpiar_dimensiones(q)))
            if not q_tk:
                continue
            q_query = " ".join(sorted(q_tk))
            for _, _, idx in process.extract(q_query, self._tstr,
                                             scorer=fuzz.token_set_ratio,
                                             limit=max(n * 4, 40)):
                idxs.add(idx)
        # 2) Búsqueda oficial del contrato (si el cliente la expone)
        for q in consultas:
            try:
                for o in self.cliente.buscar(q, limite=max(n * 2, 10)):
                    for idx in self._clave_a_idx.get(str(o.get("clave")), ()):
                        idxs.add(idx)
            except Exception:
                pass

        evaluados = []
        for idx in idxs:
            c = self._conceptos[idx]
            tset = self._tset[idx]
            hay = sum(1 for t in q_tokens
                      if t in tset or any(x.startswith(t) for x in tset))
            cand_norm = self._tsin[idx]
            sc = min(
                fuzz.token_set_ratio(cand_norm, desc_norm),
                fuzz.token_sort_ratio(cand_norm, desc_norm) + 12,
            )
            cov = hay / len(q_tokens)
            comb = 0.6 * sc + 0.4 * cov * 100
            ver = comparar_dimensiones(dims_texto, self._tdims[idx])
            if ver == "distintas":
                comb = min(comb, self.umbral - 1)
            elif ver == "iguales":
                comb = min(100, comb + 10)
            evaluados.append((comb, self._unidad[idx] == q_uni, idx, ver))
        evaluados.sort(key=lambda x: (x[1], x[0]), reverse=True)
        return [self._candidato_dict(idx, comb, ver, q_uni)
                for comb, _, idx, ver in evaluados[:n]]

    def _candidato_dict(self, idx: int, score: float, dimensiones: str = "",
                        unidad_entrada: str = "") -> dict:
        """Dict de candidato en el mismo formato que los de _emparejar_uno."""
        c = self._conceptos[idx]
        return {
            "clave": c.get("clave", ""),
            "descripcion": self._desc_mostrable(c),
            "unidad": c.get("unidad", ""),
            "precio_unitario": c.get("precio_unitario", 0),
            "score": round(score, 1),
            "dimensiones": dimensiones,
            "misma_unidad": (self._unidad[idx] == normalizar_unidad(unidad_entrada)
                             if unidad_entrada else False),
        }

    def _concepto_exacto(self, desc_norm: str, unidad_norm: str) -> Optional[dict]:
        """Concepto con descripción EXACTA y la MISMA unidad (normalizada).

        Devuelve None si la descripción existe pero con otra unidad: en ese caso
        el precio de esa otra unidad no debe aplicarse a la entrada.
        """
        for c in self._por_desc.get(desc_norm, ()):
            if normalizar_unidad(c.get("unidad")) == unidad_norm:
                return c
        return None

    def stats_matcheo(self, resultados: list[dict]) -> dict:
        total = len(resultados)
        exactos = sum(1 for r in resultados if r["metodo"] == "exacto")
        oficiales = sum(1 for r in resultados if r["metodo"] == "oficial")
        fuzzy = sum(1 for r in resultados if r["metodo"] == "fuzzy")
        llm = sum(1 for r in resultados if r["metodo"] == "llm")
        alias = sum(1 for r in resultados if r["metodo"] == "alias")
        sin_match = sum(1 for r in resultados if r["metodo"] == "sin_match")
        confirmados = sum(1 for r in resultados if r["estado"] in ("confirmado", "confirmado_ia"))
        dudosos = sum(1 for r in resultados if r["estado"] == "dudoso")
        return {
            "total": total,
            "exactos": exactos,
            "oficiales": oficiales,
            "fuzzy": fuzzy,
            "llm": llm,
            "alias": alias,
            "sin_match": sin_match,
            "confirmados": confirmados,
            "dudosos": dudosos,
            "pct_confirmados": round(confirmados / total * 100, 1) if total else 0,
        }


# =============================================================================
# Test rápido
# =============================================================================

if __name__ == "__main__":
    import os
    import sys
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

    from src.costeo_client import ClienteCosteo

    cli = ClienteCosteo()
    print(f"Contrato: {cli.descripcion_contrato()}")
    m = Matcher(cliente=cli, umbral=55)
    resultados = m.emparejar([
        {"id": "CIM-01", "concepto": "Excavacion en cepa material B", "unidad": "M3", "cantidad": 80},
        {"id": "CIM-02", "concepto": "Muro de block 15cm", "unidad": "M2", "cantidad": 500},
    ])
    for r in resultados:
        print(f"{r['id_entrada']:8s} | {r['estado']:11s} | {r['metodo']:7s} | "
              f"{r['score']:5.1f} | {r['clave_sugerida']} | {r['descripcion_sugerida'][:50]}")
        if r.get("aviso"):
            print(f"          aviso: {r['aviso']}")