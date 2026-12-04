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
