"""
especificacion.py
=================
Lectura **numérica** de dimensiones para el emparejador.

Problema que resuelve
---------------------
Comparar dimensiones como texto es frágil:

    1.80 x 1.80 x 0.20      (metros, sin unidad)
    180 x 180 x 20 cm       (centímetros)
    1800 x 1800 x 200 mm    (milímetros)

son **la misma zapata**, pero como texto no comparten tokens. Además el
tokenizador parte `1.80` en `1` y `80`, así que las dimensiones contaminan el
score de palabras.

Regla
-----
- Las dimensiones se extraen como **números + unidad** y se comparan
  numéricamente, con tolerancia (1 mm o 0.5 %, lo que sea mayor).
- Equivalencias: mm, cm, m, pulgadas y pies → todo a milímetros.
- Si un lado no trae unidad, se admite un factor de escala consistente
  (1, 10, 100, 1000) — cubre `1.8` vs `180` (m vs cm) y `1.8` vs `1800` (m vs mm).
- `limpiar_dimensiones()` quita los grupos numéricos del texto para que el
  score de palabras no se contamine con `80 80 20`.

No decide nada por sí solo: devuelve `"iguales"`, `"distintas"` o `""`
(no comparable). El `Matcher` aplica la política (bonus / tope).
"""

from __future__ import annotations

import re

# Factor de conversión a milímetros.
UNIDADES_MM = {
    "mm": 1.0, "milimetro": 1.0, "milimetros": 1.0,
    "cm": 10.0, "centimetro": 10.0, "centimetros": 10.0,
    "m": 1000.0, "mt": 1000.0, "mts": 1000.0,
    "metro": 1000.0, "metros": 1000.0,
    "pulg": 25.4, "plg": 25.4, "in": 25.4, "pulgada": 25.4,
    "pulgadas": 25.4, '"': 25.4,
    "pie": 304.8, "pies": 304.8, "ft": 304.8, "'": 304.8,
}

_NUM = r"\d+(?:[.,]\d+)?"
_UNIT = (r"(?:mm|cm|mts|mt|m|milimetros?|centimetros?|metros?|"
         r"pulgadas?|pulg|plg|in|pies|pie|ft|\"|')")
_COMP = rf"{_NUM}\s*{_UNIT}?"
_SEQ = re.compile(
    rf"(?<![\w.])({_COMP}(?:\s*[x×*]\s*{_COMP}){{1,3}})(?![\w.])",
    re.IGNORECASE,
)
_PARTE = re.compile(rf"({_NUM})\s*({_UNIT})?", re.IGNORECASE)


def _numero(txt: str) -> float:
    """Convierte `1.80` o `1,80` (coma decimal) a float."""
    return float(str(txt).replace(",", "."))


def _unidad(txt) -> str:
    return str(txt or "").strip().lower().lstrip("\u00b4`")


def extraer_dimensiones(texto: str) -> list[list[tuple[float, float, str]]]:
    """Devuelve los grupos de dimensiones de un texto.

    Cada grupo es una lista de componentes `(valor_en_mm, valor_original,
    unidad)`. Un grupo válido tiene 2–4 componentes separados por `x`, `×` o
    `*`. Los grupos de un solo número (p. ej. `20 cm`) se ignoran.

    La unidad final se aplica a todo el grupo cuando es la única presente:
    `180x180x20 cm` significa 180 cm × 180 cm × 20 cm (no 20 cm solo).
    """
    salida: list[list[tuple[float, float, str]]] = []
    for m in _SEQ.finditer(str(texto or "")):
        partes = _PARTE.findall(m.group(1))
        if len(partes) < 2:
            continue
        comps = [(_numero(num), _unidad(unidad)) for num, unidad in partes]
        # Herencia de la unidad final: `180x180x20 cm` -> los tres en cm.
        distintas = {u for _, u in comps if u}
        if len(distintas) == 1:
            u_unica = next(iter(distintas))
            comps = [(v, u or u_unica) for v, u in comps]
        grupo: list[tuple[float, float, str]] = []
        for val, u in comps:
            factor = UNIDADES_MM.get(u)
            if factor is None:
                grupo.append((val, val, ""))
            else:
                grupo.append((val * factor, val, u))
        salida.append(grupo)
    return salida


def limpiar_dimensiones(texto: str) -> str:
    """Quita los grupos de dimensiones del texto (para el score de palabras)."""
    return _SEQ.sub(" ", str(texto or ""))


def _casi_igual(a: float, b: float) -> bool:
    """Igualdad numérica con tolerancia del 0.2 % (sin piso absoluto).

    El piso absoluto de 1 unidad era demasiado laxo: hacía pasar 1.80 m como
    2.00 m. En milímetros, 0.2 % de 1800 mm son 3.6 mm.
    """
    return abs(a - b) <= max(1e-9, 0.002 * max(abs(a), abs(b)))


_FACTORES = (1.0, 10.0, 100.0, 1000.0, 0.1, 0.01, 0.001)


def _grupos_equivalentes(a, b) -> bool:
    if len(a) != len(b):
        return False
    todas_con_unidad = all(x[2] for x in a) and all(x[2] for x in b)
    factores = (1.0,) if todas_con_unidad else _FACTORES
    for k in factores:
        if all(_casi_igual(x[0], y[0] * k) for x, y in zip(a, b)):
            return True
        if all(_casi_igual(y[0], x[0] * k) for x, y in zip(a, b)):
            return True
    return False


def comparar_dimensiones(a, b) -> str:
    """Compara dos listas de grupos de `extraer_dimensiones`.

    - `"iguales"`: hay al menos un grupo equivalente (numéricamente).
    - `"distintas"`: ambos traen grupos del mismo tamaño y ninguno coincide.
    - `""`: no comparable (algún lado sin dimensiones legibles).
    """
    if not a or not b:
        return ""
    for g1 in a:
        for g2 in b:
            if _grupos_equivalentes(g1, g2):
                return "iguales"
    tamanos_a = {len(g) for g in a}
    tamanos_b = {len(g) for g in b}
    if tamanos_a & tamanos_b:
        return "distintas"
    return ""


def describir(grupos) -> str:
    """Texto legible de un grupo (para avisos): `1.8 x 1.8 x 0.2 m`."""
    if not grupos:
        return ""
    g = grupos[0]
    partes = []
    for mm, orig, tiene in g:
        if tiene:
            partes.append(f"{orig:g} ({mm:g} mm)")
        else:
            partes.append(f"{orig:g}")
    return " x ".join(partes)


# =============================================================================
# B-27: Nomenclatura de proyecto como etiqueta (ZA.01, ZA-01, ZA01, V-01, V01)
# =============================================================================

# Prefijos técnicos o palabras comunes que NO son nomenclatura de proyecto.
_PREFIJOS_NO_CODIGO = {
    # Unidades y dimensiones
    "m", "mt", "mts", "cm", "mm", "km", "ml", "kg", "gr", "lt", "lts",
    "pza", "pzas", "ton", "lote", "jor", "hr", "hrs", "min", "seg",
    # Especificaciones de concreto / acero / refuerzo / materiales
    "fc", "fy", "no", "num", "nro", "cal", "awg", "cat", "thw", "thhw",
    "pvc", "cpvc", "abs", "hdpe", "led", "ip", "mr", "gu", "astm",
    "nom", "iso", "din", "sae", "psi", "kva", "kw", "hp", "amp", "hz",
    "btu", "cfm", "lps", "gpm", "nema", "hss", "ipr", "ptr", "a", "r",
    "t", "w", "f",
    # Referencias editoriales / preposiciones cortas
    "fig", "art", "cap", "sec", "inc", "pag", "rev", "ed", "ver",
    "de", "en", "con", "por", "para", "del", "al", "el", "la", "los",
    "las", "un", "una", "y", "o", "x", "c", "tipo", "grado", "clase",
    "serie", "nivel", "eje", "hasta", "cada", "paso",
}

# Prefijos permitidos con separador explícito (p. ej. A-01, C-01, T-02 sí son
# códigos de plano, aunque A36 o T8 sin separador sean especificaciones).
_PREFIJOS_NO_CODIGO_SEP = {
    "no", "num", "nro", "cal", "fig", "art", "cap", "sec", "inc",
    "pag", "rev", "ed", "ver", "fc", "fy", "m", "cm", "mm", "km",
    "mt", "mts", "ml", "kg", "lt", "ip", "cat", "thw", "awg", "astm",
    "nom", "iso", "din", "sae", "nema", "pvc", "cpvc",
}

_UNIDADES_DESPUES = (
    r"(?:mm2|cm2|m2|m3|mm|cm|mts|mt|m|kg|gr|lt|lts|pza|pzas|ton|"
    r"pulgadas?|pulg|plg|in|pies|pie|ft|kv|kva|kw|w|v|amp|hz|cal|psi)\b"
)

# 1) Con separador explícito '.' o '-': ZA.01, ZA-01, V-01, C-1, TR-02A
_RE_COD_SEP = re.compile(
    r"(?<![\w/])([A-Za-z]{1,4})[.\-](\d{1,3})([A-Za-z]?)(?![\w.])"
)

# 2) Pegado sin separador: ZA01, TR02 (2+ letras + 1-3 dígitos) o V01, C02 (1 letra + 2-3 dígitos)
_RE_COD_PEGADO = re.compile(
    r"(?<![\w/])([A-Za-z]{2,4})(\d{1,3})(?![\w.,/x×*])|"
    r"(?<![\w/])([A-Za-z])(\d{2,3})(?![\w.,/x×*])"
)

# 3) Separado por espacio: ZA 01, V 01 (solo mayúsculas + 2-3 dígitos, no seguido de unidad)
_RE_COD_ESPACIO = re.compile(
    rf"(?<![\w/])([A-Z]{{1,3}})\s+(\d{{2,3}})(?![\w.,/%x×*])(?!\s*{_UNIDADES_DESPUES})",
)

_RE_RESISTENCIA = re.compile(
    r"\b(?:f\s*['´’]?\s*c|fy)\s*=?\s*\d+(?:[.,]\d+)?(?:\s*kg\s*/\s*cm2?)?\b",
    re.IGNORECASE,
)
_RE_REFUERZO = re.compile(
    r"\b(?:varillas?|armex|estribos?|malla)\b|\b(?:no\.?\s*\d+|#\s*\d+)\b",
    re.IGNORECASE,
)


def normalizar_codigo(prefijo: str, numero: str, sufijo: str = "") -> str:
    """Homologa el formato de un código de plano: ZA.01 / ZA-01 / ZA 01 -> ZA01."""
    p = str(prefijo or "").strip().upper()
    n = int(str(numero or "0"))
    s = str(sufijo or "").strip().upper()
    digs = f"{n:02d}" if n < 100 else str(n)
    return f"{p}{digs}{s}"


def _spans_codigos(texto: str) -> list[tuple[int, int, str]]:
    """Localiza (inicio, fin, codigo_normalizado) sin solapamientos."""
    txt = str(texto or "")
    if not txt:
        return []
    encontrados: list[tuple[int, int, str]] = []

    def _solapa(ini: int, fin: int) -> bool:
        return any(not (fin <= a or ini >= b) for a, b, _ in encontrados)

    # 1) Con separador explícito
    for m in _RE_COD_SEP.finditer(txt):
        pref, num, suf = m.group(1), m.group(2), m.group(3) or ""
        if pref.lower() in _PREFIJOS_NO_CODIGO_SEP:
            continue
        # Evitar coincidir con resistencia tipo fc-250 o diámetro
        if not _solapa(m.start(), m.end()):
            encontrados.append((m.start(), m.end(), normalizar_codigo(pref, num, suf)))

    # 2) Pegado sin separador
    for m in _RE_COD_PEGADO.finditer(txt):
        if m.group(1) is not None:
            pref, num = m.group(1), m.group(2)
        else:
            pref, num = m.group(3), m.group(4)
        if pref.lower() in _PREFIJOS_NO_CODIGO:
            continue
        if not _solapa(m.start(), m.end()):
            encontrados.append((m.start(), m.end(), normalizar_codigo(pref, num)))

    # 3) Separado por espacio (ej. "ZA 01")
    for m in _RE_COD_ESPACIO.finditer(txt):
        pref, num = m.group(1), m.group(2)
        if pref.lower() in _PREFIJOS_NO_CODIGO:
            continue
        if not _solapa(m.start(), m.end()):
            encontrados.append((m.start(), m.end(), normalizar_codigo(pref, num)))

    encontrados.sort(key=lambda t: t[0])
    return encontrados


def extraer_codigos(texto: str) -> list[str]:
    """Devuelve la lista de códigos de proyecto normalizados (sin duplicados)."""
    out: list[str] = []
    for _, _, cod in _spans_codigos(texto):
        if cod not in out:
            out.append(cod)
    return out


def limpiar_codigos(texto: str) -> str:
    """Elimina la nomenclatura de proyecto del texto conservando la especificación."""
    txt = str(texto or "")
    spans = _spans_codigos(txt)
    if not spans:
        return txt
    partes = []
    pos = 0
    for ini, fin, _ in spans:
        partes.append(txt[pos:ini])
        partes.append(" ")
        pos = fin
    partes.append(txt[pos:])
    return re.sub(r"\s+", " ", "".join(partes)).strip()


def clasificar_tokens(texto: str) -> dict:
    """Clasifica el texto en: codigos, medidas, resistencias, refuerzos y palabras (B-27)."""
    txt = str(texto or "")
    codigos = extraer_codigos(txt)
    medidas = extraer_dimensiones(txt)
    resistencias = [m.group(0).strip() for m in _RE_RESISTENCIA.finditer(txt)]
    refuerzos = [m.group(0).strip() for m in _RE_REFUERZO.finditer(txt)]
    sin_cod_dim = limpiar_codigos(limpiar_dimensiones(txt))
    sin_tec = _RE_RESISTENCIA.sub(" ", sin_cod_dim)
    palabras = re.findall(r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñ]{2,}", sin_tec.lower())
    return {
        "codigos": codigos,
        "medidas": medidas,
        "resistencias": resistencias,
        "refuerzos": refuerzos,
        "palabras": palabras,
    }
