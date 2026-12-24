"""
local_data.py
=============
Aprendizaje LOCAL del workbench (B-18). **Nunca** escribe en el catálogo
canónico de `C:\\Pontem_dev\\costeo`: todo vive en `datos_locales/` de este
repo y es opt-in.

Tres almacenes independientes:

- `aliases.json`:   texto normalizado + unidad -> clave de catálogo o LOCAL-xxxx.
- `conceptos.json`: clave `LOCAL-xxxx` -> descripción, unidad, PU y desglose.
- `precios.json`:   clave de catálogo -> PU local con vigencia (desde/hasta).

Los archivos se escriben de forma atómica y toleran ausencia o corrupción
(se devuelve un almacén vacío, nunca se rompe la app).
"""

import copy
import json
import os
import tempfile
from datetime import date, datetime
from pathlib import Path
from typing import Optional

from src.especificacion import limpiar_codigos
from src.matcher import normalizar, normalizar_unidad

RAIZ = Path(__file__).resolve().parents[1]
DIR_DATOS = RAIZ / "datos_locales"

ARCHIVO_ALIASES = DIR_DATOS / "aliases.json"
ARCHIVO_CONCEPTOS = DIR_DATOS / "conceptos.json"
ARCHIVO_PRECIOS = DIR_DATOS / "precios.json"

VERSION = 1


# ---------------------------------------------------------------------------
# Utilidades de archivo
# ---------------------------------------------------------------------------

def _ruta(ruta, default: Path) -> Path:
    return Path(ruta) if ruta else default


def _leer(ruta: Path, seccion: str) -> dict:
    """Lee un almacén JSON. Si no existe o está corrupto, devuelve vacío."""
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        data = {}
    if not isinstance(data, dict):
        data = {}
    data.setdefault("version", VERSION)
    contenido = data.get(seccion)
    if not isinstance(contenido, dict):
        contenido = {}
    data[seccion] = contenido
    return data


def _escribir(ruta: Path, data: dict) -> None:
    """Escritura atómica (tmp + replace) para no dejar archivos a medias."""
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(dir=str(ruta.parent), prefix=ruta.name, suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2, sort_keys=True)
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.unlink(tmp)
            except OSError:
                pass


def _ahora() -> str:
    return datetime.now().isoformat(timespec="seconds")


# ---------------------------------------------------------------------------
# Aliases: texto + unidad -> clave
# ---------------------------------------------------------------------------

def clave_alias(texto: str, unidad: str) -> str:
    """Llave estable del alias por especificación sin nomenclatura + unidad (B-27).

    El mismo texto en KG y TON NO comparte alias; en cambio `ZA.01` y `ZA.08`
    con la misma especificación técnica sí comparten alias.
    """
    sin_cod = normalizar(limpiar_codigos(texto))
    base = sin_cod or normalizar(texto)
    return f"{base}||{normalizar_unidad(unidad)}"


def _clave_alias_completa(texto: str, unidad: str) -> str:
    return f"{normalizar(texto)}||{normalizar_unidad(unidad)}"


def cargar_aliases(ruta=None) -> dict:
    return _leer(_ruta(ruta, ARCHIVO_ALIASES), "aliases")


def indice_aliases(store: Optional[dict]) -> dict:
    """Devuelve el dict que consume el Matcher: llave normalizada -> registro."""
    if not isinstance(store, dict):
        return {}
    aliases = store.get("aliases")
    return aliases if isinstance(aliases, dict) else {}


def guardar_alias(texto: str, unidad: str, clave: str,
                  descripcion: str = "", origen: str = "humano",
                  presupuesto: str = "", proyecto: str = "",
                  motivo: str = "", ruta=None) -> tuple[dict, bool]:
    """Guarda (o actualiza) un alias. Devuelve (store, hubo_cambio)."""
    texto = str(texto or "").strip()
    clave = str(clave or "").strip()
    if not texto or not clave:
        return cargar_aliases(ruta), False

    store = cargar_aliases(ruta)
    aliases = store["aliases"]
    k = clave_alias(texto, unidad)
    antes = copy.deepcopy(aliases.get(k))
    registro = {
        "texto": texto,
        "unidad": str(unidad or "").strip(),
        "clave": clave,
        "descripcion": str(descripcion or "").strip(),
        "origen": str(origen or "humano"),
        "creado": (antes or {}).get("creado") or _ahora(),
        "actualizado": _ahora(),
        "presupuesto": str(presupuesto or ""),
        "proyecto": str(proyecto or ""),
        "motivo": str(motivo or ""),
    }
    aliases[k] = registro
    if antes == registro:
        return store, False
    store["version"] = VERSION
    _escribir(_ruta(ruta, ARCHIVO_ALIASES), store)
    return store, True


def quitar_alias(texto: str, unidad: str, ruta=None) -> tuple[dict, bool]:
    store = cargar_aliases(ruta)
    k = clave_alias(texto, unidad)
    if k not in store["aliases"]:
        return store, False
    store["aliases"].pop(k, None)
    _escribir(_ruta(ruta, ARCHIVO_ALIASES), store)
    return store, True


def resolver_alias(store: Optional[dict], texto: str, unidad: str) -> Optional[dict]:
    """Registro de alias para especificación+unidad (con respaldo a texto completo)."""
    idx = indice_aliases(store)
    return idx.get(clave_alias(texto, unidad)) or idx.get(_clave_alias_completa(texto, unidad))


def alias_redundante(texto: str, unidad: str,
                     descripcion_catalogo: str, unidad_catalogo: str) -> bool:
    """True si el alias apunta a la misma descripción+unidad del catálogo."""
    return (normalizar(texto) == normalizar(descripcion_catalogo)
            and normalizar_unidad(unidad) == normalizar_unidad(unidad_catalogo))


# ---------------------------------------------------------------------------
# Conceptos locales: LOCAL-xxxx
# ---------------------------------------------------------------------------

def cargar_conceptos(ruta=None) -> dict:
    return _leer(_ruta(ruta, ARCHIVO_CONCEPTOS), "conceptos")


def indice_conceptos(store: Optional[dict]) -> dict:
    if not isinstance(store, dict):
        return {}
    conceptos = store.get("conceptos")
    return conceptos if isinstance(conceptos, dict) else {}


def siguiente_id_local(store: Optional[dict]) -> str:
    """Siguiente LOCAL-0001 libre."""
    existentes = indice_conceptos(store)
    mayor = 0
    for clave in existentes:
        txt = str(clave).upper()
        if txt.startswith("LOCAL-"):
            try:
                mayor = max(mayor, int(txt.split("-", 1)[1]))
            except (IndexError, ValueError):
                continue
    return f"LOCAL-{mayor + 1:04d}"


def guardar_concepto_local(descripcion: str, unidad: str, pu: float,
                           lineas: Optional[dict] = None,
                           origen: str = "humano", presupuesto: str = "",
                           proyecto: str = "", ruta=None) -> tuple[dict, str]:
    """Crea (o actualiza por descripción+unidad) un concepto LOCAL-xxxx."""
    descripcion = str(descripcion or "").strip()
    if not descripcion:
        return cargar_conceptos(ruta), ""

    store = cargar_conceptos(ruta)
    conceptos = store["conceptos"]
    clave = ""
    for k, reg in conceptos.items():
        if (normalizar(reg.get("descripcion")) == normalizar(descripcion)
                and normalizar_unidad(reg.get("unidad")) == normalizar_unidad(unidad)):
            clave = k
            break
    if not clave:
        clave = siguiente_id_local(store)

    registro = {
        "clave": clave,
        "descripcion": descripcion,
        "unidad": str(unidad or "").strip(),
        "pu": round(float(pu or 0), 4),
        "lineas": copy.deepcopy(lineas or {}),
        "origen": str(origen or "humano"),
        "actualizado": _ahora(),
        "presupuesto": str(presupuesto or ""),
        "proyecto": str(proyecto or ""),
    }
    registro.setdefault("creado", _ahora())
    if clave in conceptos and conceptos[clave].get("creado"):
        registro["creado"] = conceptos[clave]["creado"]
    conceptos[clave] = registro
    store["version"] = VERSION
    _escribir(_ruta(ruta, ARCHIVO_CONCEPTOS), store)
    return store, clave


def quitar_concepto_local(clave: str, ruta=None) -> tuple[dict, bool]:
    store = cargar_conceptos(ruta)
    if clave not in store["conceptos"]:
        return store, False
    store["conceptos"].pop(clave, None)
    _escribir(_ruta(ruta, ARCHIVO_CONCEPTOS), store)
    return store, True


# ---------------------------------------------------------------------------
# Precios locales con vigencia: clave -> PU
# ---------------------------------------------------------------------------

def cargar_precios(ruta=None) -> dict:
    return _leer(_ruta(ruta, ARCHIVO_PRECIOS), "precios")


def indice_precios(store: Optional[dict]) -> dict:
    if not isinstance(store, dict):
        return {}
    precios = store.get("precios")
    return precios if isinstance(precios, dict) else {}


def _fecha(valor) -> Optional[date]:
    if not valor:
        return None
    try:
        return date.fromisoformat(str(valor)[:10])
    except ValueError:
        return None


def precio_vigente(registro: Optional[dict], fecha: Optional[date] = None) -> bool:
    """True si el registro está dentro de su ventana de vigencia."""
    if not registro:
        return False
    hoy = fecha or date.today()
    desde = _fecha(registro.get("desde"))
    hasta = _fecha(registro.get("hasta"))
    if desde and hoy < desde:
        return False
    if hasta and hoy > hasta:
        return False
    return True


def guardar_precio(clave: str, pu: float, desde=None, hasta=None,
                   motivo: str = "", origen: str = "humano",
                   presupuesto: str = "", proyecto: str = "", ruta=None
                   ) -> tuple[dict, bool]:
    """Guarda un PU local para una clave. `pu` vacío/negativo borra el override."""
    clave = str(clave or "").strip()
    if not clave:
        return cargar_precios(ruta), False
    store = cargar_precios(ruta)
    precios = store["precios"]
    try:
        precio = float(pu)
    except (TypeError, ValueError):
        precio = -1
    if precio < 0:
        if clave in precios:
            precios.pop(clave, None)
            _escribir(_ruta(ruta, ARCHIVO_PRECIOS), store)
            return store, True
        return store, False
    antes = copy.deepcopy(precios.get(clave))
    registro = {
        "clave": clave,
        "pu": round(precio, 4),
        "desde": str(desde or ""),
        "hasta": str(hasta or ""),
        "motivo": str(motivo or ""),
        "origen": str(origen or "humano"),
        "actualizado": _ahora(),
        "presupuesto": str(presupuesto or ""),
        "proyecto": str(proyecto or ""),
    }
    registro["creado"] = (antes or {}).get("creado") or _ahora()
    precios[clave] = registro
    if antes == registro:
        return store, False
    store["version"] = VERSION
    _escribir(_ruta(ruta, ARCHIVO_PRECIOS), store)
    return store, True


def quitar_precio(clave: str, ruta=None) -> tuple[dict, bool]:
    store = cargar_precios(ruta)
    if clave not in store["precios"]:
        return store, False
    store["precios"].pop(clave, None)
    _escribir(_ruta(ruta, ARCHIVO_PRECIOS), store)
    return store, True


def precios_vigentes(store: Optional[dict], fecha: Optional[date] = None) -> dict:
    """{clave: pu} solo de los overrides vigentes."""
    out = {}
    for clave, reg in indice_precios(store).items():
        if precio_vigente(reg, fecha):
            try:
                out[clave] = float(reg.get("pu"))
            except (TypeError, ValueError):
                continue
    return out
