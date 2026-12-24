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
    extraer_codigos,
    extraer_dimensiones,
    limpiar_codigos,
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
        "JORNADA": "JOR", "JOR": "JOR",
        "SACO": "SACO", "SACOS": "SACO", "SAC": "SACO",
        "TONELADA": "TON", "TON": "TON", "LITRO": "LT", "LT": "LT",
    }
    return sinonimos.get(txt, txt)


# Stopwords en español + palabras de relleno típicas de presupuestos (B-37).
# NOTA: NO incluir palabras de alcance (suministro, colocacion, instalacion)
# porque diferencian solo material vs suministro + mano de obra (Regla 5 LLM).
STOPWORDS = set("""
de del la el los las en para con por y o u a al un una uno unos unas
tipo segun proyecto obra obras m2 m3 ml kg pza lote sistema jor jornal
habilitado habilitar elaboracion elaborar aplicacion aplicar
acabado acabados material materiales mano equipo herramienta
necesario necesarios correcta correcto ejecucion ejecutar
pieza piezas servicio servicios incluye incluyendo incluidas incluidos hasta
mediante sobre entre cada todo toda todos todas su sus como mas
cm mm mts mts2 mts3 m pzas lt saco sacos ton tonelada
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

        # Dimensiones y nomenclatura de proyecto (B-26, B-27):
        # - Dimensiones: se comparan como números, no como texto.
        # - Códigos de plano (ZA.01, V-01): etiqueta, no contenido de cobertura.
        self._tdims: list[list] = []
        self._tsin: list[str] = []
        self._tcodigos: list[list[str]] = []
        self._tsin_cod: list[str] = []
        self._tset_sin_cod: list[set] = []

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
            cods_c = extraer_codigos(desc_c)
            sin_dim_cod = limpiar_codigos(sin_dim)
            self._tdims.append(extraer_dimensiones(desc_c))
            self._tsin.append(normalizar(sin_dim))
            self._tcodigos.append(cods_c)
            self._tsin_cod.append(normalizar(sin_dim_cod))
            self._tset_sin_cod.append(set(tokens(sin_dim_cod)))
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
        # Para PUNTUAR se excluyen las dimensiones (B-26) y se prepara una
        # segunda pasada sin nomenclatura de proyecto (B-27: ZA.01, V-01).
        desc_sin_dim = limpiar_dimensiones(desc_entrada)
        desc_norm_scoring = normalizar(desc_sin_dim)
        codigos_entrada = extraer_codigos(desc_entrada)
        desc_sin_cod = limpiar_codigos(desc_entrada)
        desc_sin_dim_cod = limpiar_codigos(desc_sin_dim)
        desc_norm_sin_cod = normalizar(desc_sin_dim_cod)
        dims_entrada = extraer_dimensiones(desc_entrada)
        q_uni = normalizar_unidad(unidad_entrada)
        q_tokens = tokens(desc_sin_dim)
        q_set = set(q_tokens)
        q_set_sin_cod = set(tokens(desc_sin_dim_cod))
        q_str = " ".join(sorted(q_set))

        # 0. Alias local (B-18 / B-27): aprendizaje explícito por especificación
        #    (sin código de plano) + unidad, con respaldo a texto completo.
        aviso = ""
        desc_spec_norm = normalizar(desc_sin_cod) or desc_norm
        alias = (self._aliases.get(f"{desc_spec_norm}||{q_uni}")
                 or self._aliases.get(f"{desc_norm}||{q_uni}"))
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
                try:
                    oficiales = self.cliente.buscar(
                        desc_entrada, limite=10, unidad=unidad_entrada or None
                    )
                except TypeError:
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

        # Evaluar cada candidato (B-27: dos pasadas — completo y sin códigos)
        def _puntuar_pasada(q_s: set, q_n: str, c_s: set, c_n: str) -> tuple[float, float]:
            def _en_cand(t: str) -> bool:
                return (t in c_s
                        or any(x.startswith(t) for x in c_s)
                        or any(t.startswith(x) for x in c_s if len(x) >= 3))

            tokens_info = [t for t in q_s if not t.isdigit()]
            hay = sum(1 for t in tokens_info if _en_cand(t))
            cov = hay / len(tokens_info) if tokens_info else 0
            sc = min(
                fuzz.token_set_ratio(c_n, q_n),
                fuzz.token_sort_ratio(c_n, q_n) + 12,
            )
            comb = 0.6 * sc + 0.4 * cov * 100
            if hay < 2:
                comb = min(comb, self.piso)
            bonus = 8 if any(self._idf.get(t, 0) >= self._idf_mediana for t in q_s & c_s) else 0
            return min(100.0, comb + bonus), sc

        set_cod_ent = set(codigos_entrada)
        candidatos = []
        for idx in candidatos_idx:
            c = self._conceptos[idx]
            # Filtro duro por unidad
            if self._unidad[idx] != normalizar_unidad(unidad_entrada):
                continue

            comb_full, sc_full = _puntuar_pasada(
                q_set, desc_norm_scoring, self._tset[idx], self._tsin[idx]
            )
            cods_cand = self._tcodigos[idx]
            tiene_cod = bool(codigos_entrada or cods_cand)
            if tiene_cod and q_set_sin_cod and self._tset_sin_cod[idx]:
                comb_sin, sc_sin = _puntuar_pasada(
                    q_set_sin_cod, desc_norm_sin_cod,
                    self._tset_sin_cod[idx], self._tsin_cod[idx],
                )
            else:
                comb_sin, sc_sin = comb_full, sc_full

            # B-27: el código es etiqueta, no contenido; tomar el mayor de ambas pasadas.
            if comb_sin > comb_full:
                comb, sc = comb_sin, sc_sin
                ignoro_nom = True
            else:
                comb, sc = comb_full, sc_full
                ignoro_nom = bool(set_cod_ent and cods_cand and not (set_cod_ent & set(cods_cand)))

            # Dimensiones: numéricas, con equivalencias de unidad.
            #   iguales   -> bonus (misma medida aunque cambie el formato)
            #   distintas -> nunca confirmado (es otro concepto)
            veredicto = comparar_dimensiones(dims_entrada, self._tdims[idx])
            if veredicto == "distintas":
                comb = min(comb, self.umbral - 1)
            elif veredicto == "iguales":
                comb = min(100, comb + 10)

            cod_coincide = bool(set_cod_ent and (set_cod_ent & set(cods_cand)))
            candidatos.append((comb, sc, idx, veredicto, cod_coincide, ignoro_nom))

        if not candidatos:
            return {**base, "clave_sugerida": "", "descripcion_sugerida": "",
                    "unidad_sugerida": "", "score": 0, "metodo": "sin_match",
                    "estado": "sin_match", "pu_sugerido": 0, "candidatos": [],
                    "aviso": aviso}

        # B-27 desempate: a igual especificación (dentro de 2 pts), el código
        # del input decide.
        max_comb = max(x[0] for x in candidatos)
        candidatos.sort(
            reverse=True,
            key=lambda x: (
                x[4] if (max_comb - x[0] <= 2.0) else False,
                x[0],
            ),
        )
        mejor_score, _, idx_best, ver_best, cod_best, ignoro_best = candidatos[0]
        best = self._conceptos[idx_best]

        # B-27: si hay varios candidatos con la misma spec y distinto código, y
        # NINGUNO coincide con el código del input, queda preferente (no confirmado
        # a ciegas).
        empatados_cod = [
            x for x in candidatos
            if (max_comb - x[0] <= 2.0) and self._tcodigos[x[2]]
        ]
        codigos_empatados = {tuple(self._tcodigos[x[2]]) for x in empatados_cod}
        desempate_ambiguo = (
            bool(set_cod_ent)
            and len(codigos_empatados) >= 2
            and not any(x[4] for x in empatados_cod)
        )
        if desempate_ambiguo and mejor_score >= self.umbral:
            mejor_score = float(self.umbral - 1)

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
        if desempate_ambiguo:
            aviso = (f"{aviso} Varios conceptos tienen la misma especificación "
                     f"con distinta nomenclatura; queda preferente para revisión.").strip()
        elif ignoro_best and estado in ("confirmado", "dudoso"):
            aviso = (f"{aviso} Coincide ignorando la nomenclatura.").strip()

        # Candidatos top-5 para revisión
        top_candidatos = []
        for comb, sc, idx, ver, _, _ in candidatos[:5]:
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

    def candidatos_para_ia(self, texto: str, unidad: str = "", n: int = 8,
                           expandir: bool = True) -> list[dict]:
        """Top-N candidatos por similitud SIN cortes de umbral ni de unidad.

        Para la IA. `_emparejar_uno` filtra candidatos por unidad y umbral
        porque auto-aplicar un precio de otra unidad es peligroso; pero la IA
        es un juez semántico: puede evaluar candidatos que el matcher
        mecánico no puede usar y devolver null. Sirve sobre todo para
        conceptos que quedaron `sin_match` con 0 candidatos (todo fue
        filtrado): sin esto la IA nunca los veía y no podía ayudar.

        Cuando el llamador (`llm.resolver`) ya expandió las consultas, pasa
        `expandir=False` para evitar la doble expansión redundante (B-33).

        Los candidatos se ordenan primero los de la misma unidad (la IA
        respeta la unidad, así que verlos separados ayuda a decidir).
        """
        q_tokens = set(tokens(limpiar_dimensiones(texto)))
        if not q_tokens:
            return []
        desc_norm = normalizar(limpiar_dimensiones(texto))
        dims_texto = extraer_dimensiones(texto)
        q_uni = normalizar_unidad(unidad)

        # Consultas: variantes deterministas si expandir=True; si el llamador
        # ya expandió la consulta, se busca tal cual (B-33).
        consultas = expandir_consulta_determinista(texto) if expandir else [texto]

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