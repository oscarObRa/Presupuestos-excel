"""
normalizacion.py
================
Normalización previa de texto para búsqueda y emparejamiento de conceptos.

Se aplica **antes** del matcher y de cualquier consulta a la IA/BD para que
variantes ortográficas y técnicas muy comunes no pierdan candidatos:

- ``20 cms`` / ``20 cm`` -> ``20 cm``
- ``f'c`` / ``f´c`` / ``f’c`` -> ``fc``
- ``block`` -> ``bloque``
- ``pzas`` -> ``pza``

También genera variantes de consulta deterministas (sin depender del LLM)
que sirven como piso de recall: texto original, texto canónico y texto sin
medidas sueltas (p. ej. quitar ``20 cm`` para que el buscador encuentre
``15x20x40 cm``).

No decide coincidencias por sí solo: solo prepara el texto.
"""

from __future__ import annotations

import re

# Apóstrofes tipográficos que llegan al copiar/pegar desde Excel o PDF.
_APOSTROFOS = str.maketrans({"’": "'", "´": "'", "`": "'", "‘": "'"})

_RE_FC = re.compile(r"\bf\s*'\s*c\b", re.IGNORECASE)
_RE_CMS = re.compile(r"\bcms\b\.?", re.IGNORECASE)
_RE_PZAS = re.compile(r"\bpzas\b\.?", re.IGNORECASE)
_RE_BLOCK = re.compile(r"\bblock\b", re.IGNORECASE)

# Medidas sueltas con unidad explícita: "20 cms", "15.5 cm", "8 pulg".
# No toca grupos compuestos tipo "15x20x40" (sin unidad) ni "m2/m3".
_NUM = r"\d+(?:[.,]\d+)?"
_RE_MEDIDA = re.compile(
    rf"(?<![\w.]){_NUM}\s*(?:cms|cm|mm|mts|mt|m|pulgadas?|pulg|plg)\b\.?",
    re.IGNORECASE,
)
_RE_CONECTOR_FINAL = re.compile(
    r"(?:\s+(?:de|del|con|en|para|y|o|a))+\s*$",
    re.IGNORECASE,
)


def canonicalizar_texto(texto) -> str:
    """Homologa variantes ortográficas/técnicas frecuentes.

    Conserva el resto del texto (incluidos acentos y mayúsculas); la
    normalización fuerte (sin acentos, minúsculas) sigue siendo tarea de
    ``matcher.normalizar`` / ``costeo_client._norm``.
    """
    if texto is None:
        return ""
    t = str(texto).translate(_APOSTROFOS)
    t = _RE_FC.sub("fc", t)
    t = _RE_CMS.sub("cm", t)
    t = _RE_PZAS.sub("pza", t)
    t = _RE_BLOCK.sub("bloque", t)
    return " ".join(t.split())


def quitar_medidas(texto) -> str:
    """Quita medidas sueltas con unidad (``20 cm``) del texto canonicalizado.

    Sirve para ampliar la búsqueda: una entrada ``Muro de block de 20 cms``
    también se consulta como ``Muro de bloque`` y así encuentra conceptos
    descritos como ``... 15x20x40 cm``.
    """
    t = canonicalizar_texto(texto)
    t = _RE_MEDIDA.sub(" ", t)
    t = re.sub(r"\s+", " ", t).strip(" ,;.")
    t = _RE_CONECTOR_FINAL.sub("", t).strip(" ,;.")
    return t


def expandir_consulta_determinista(texto, max_variantes: int = 6) -> list[str]:
    """Variantes de búsqueda sin IA (piso de recall y respaldo).

    Devuelve, sin duplicados y en orden de prioridad:
    1. el texto original tal como lo escribió el usuario,
    2. el texto canonicalizado (block->bloque, cms->cm, f'c->fc),
    3. el texto canónico sin medidas sueltas (si aún tiene >= 2 palabras).
    """
    original = " ".join(str(texto or "").split())
    if not original:
        return []

    variantes: list[str] = []

    def _agregar(valor: str) -> None:
        v = " ".join(str(valor or "").split()).strip(" ,;.")
        if v and all(v.lower() != x.lower() for x in variantes):
            variantes.append(v)

    canon = canonicalizar_texto(original)
    _agregar(original)
    _agregar(canon)
    sin_medidas = quitar_medidas(canon)
    if sin_medidas and len(sin_medidas.split()) >= 2:
        _agregar(sin_medidas)
    return variantes[:max_variantes]
