"""
costeo_client.py
================
Cliente que consume el sistema de costos PONTEM **según el contrato** documentado
en docs/consumo-costos.md.

MODELO VIVO (el vigente desde 2026-12-03)
-----------------------------------------
Una sola fuente de verdad: la BD canónica de Costeo.

    C:\\Pontem_dev\\costeo\\costos_canonico.db

- `PONTEM_COSTOS_DB` (variable de entorno, se define a nivel de usuario para que
  la hereden todos los repos) apunta a esa ruta. Si no está definida, se usa
  `<repo de costeo>/costos_canonico.db`.
- El catálogo y los APUs salen de **esa misma BD**, en modo **read-only**
  (`?mode=ro`), por las vistas públicas `v_concepto_publicado`,
  `v_concepto_pu`, `v_apu_resumen` y `v_apu_linea_costo`.
- Cuando el repo de Costeo es importable, se usa su API oficial
  `pontem_costos.consultas_sql` (read-only) para las búsquedas.
- **No hay copias, ni versiones, ni snapshots**: cuando Costeo actualiza, el
  consumidor ve el cambio al instante (en la siguiente sesión de lectura).

MODO JSON (legacy, solo si se pide explícitamente)
--------------------------------------------------
- `PONTEM_COSTOS_JSON` con una ruta exacta: se lee ese JSON (Nivel 1).
- Sin las dos variables: se busca el paquete publicado
  `dist/contrato_costos/<versión>/catalogo_costos.json` (o el JSON de trabajo)
  — es el mecanismo viejo, se conserva solo como respaldo.

Uso:
    from src.costeo_client import ClienteCosteo

    cliente = ClienteCosteo()          # descubre el repo solo
    resultados = cliente.buscar("muro de block", limite=10)
"""

from __future__ import annotations

import importlib.util
import json
import os
import re
import sqlite3
import sys
import unicodedata
from functools import lru_cache
from pathlib import Path
from typing import Optional

try:
    from src.normalizacion import canonicalizar_texto
except Exception:  # pragma: no cover - import defensivo si se usa como script suelto
    def canonicalizar_texto(texto):  # type: ignore
        return texto


# ---------------------------------------------------------------------------
# Normalización local (para el fallback Nivel 1)
# ---------------------------------------------------------------------------

def _norm(s) -> str:
    if s is None:
        return ""
    s = canonicalizar_texto(str(s))
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return " ".join(s.lower().split())


# ---------------------------------------------------------------------------
# Descubrimiento del repo
# ---------------------------------------------------------------------------

def _puntaje_repo(d: Path) -> int:
    """Puntúa qué tan probable es que `d` sea el repo de costos real.

    Prioriza tener el buscador oficial; penaliza un JSON suelto aislado.
    """
    try:
        if not d.is_dir():
            return 0
    except Exception:
        return 0
    score = 0
    if (d / "buscador_costos.py").exists():
        score += 100
    if (d / "costos_unitarios" / "catalogo_costos.json").exists():
        score += 50
    elif (d / "catalogo_costos.json").exists():
        score += 5  # JSON suelto: baja prioridad
    return score


def _raiz_app() -> Path:
    """Carpeta raíz de esta aplicación (para excluirla de la búsqueda)."""
    return Path(__file__).resolve().parents[1]


def _dentro_de(hijo: Path, padre: Path) -> bool:
    try:
        hijo.resolve().relative_to(padre.resolve())
        return True
    except Exception:
        return False


def descubrir_repo_costeo(inicio: Optional[str | Path] = None,
                          max_niveles: int = 6) -> Optional[Path]:
    """Busca el repo de costos entre carpetas hermanas y ancestros.

    Prioriza el que tenga `buscador_costos.py` (contrato Nivel 3). Excluye la
    carpeta de esta misma aplicación y sus subcarpetas.
    """
    base = Path(inicio).resolve() if inicio else Path(__file__).resolve().parent
    raiz_app = _raiz_app()

    candidatos: dict[Path, int] = {}
    actual = base
    for _ in range(max_niveles):
        # la propia carpeta
        sc = _puntaje_repo(actual)
        if sc > 0:
            candidatos[actual] = max(candidatos.get(actual, 0), sc)
        # hermanas
        try:
            padre = actual.parent
            if padre.exists():
                for d in padre.iterdir():
                    sc = _puntaje_repo(d)
                    if sc > 0:
                        candidatos[d] = max(candidatos.get(d, 0), sc)
        except Exception:
            pass

        if actual.parent == actual:
            break
        actual = actual.parent

    # Excluir la app y su contenido
    candidatos = {
        d: s for d, s in candidatos.items()
        if not _dentro_de(d, raiz_app) and d != raiz_app
    }
    if not candidatos:
        return None

    # Mejor puntaje; a igual puntaje, el más cercano a `base`
    mejor = max(candidatos.items(), key=lambda kv: (kv[1], -len(str(kv[0]))))
    return mejor[0]


def _snapshot_contrato(repo: Path) -> Optional[Path]:
    """Paquete publicado `dist/contrato_costos/<version>/catalogo_costos.json`.

    Es el artefacto que el contrato entrega al consumidor (con su manifest y
    sha256), así que se prefiere sobre el JSON de trabajo del repo.
    """
    dist = repo / "dist" / "contrato_costos"
    if not dist.is_dir():
        return None
    versiones = []
    for d in dist.iterdir():
        j = d / "catalogo_costos.json"
        if d.is_dir() and j.exists():
            partes = []
            for p in str(d.name).replace("-", ".").split("."):
                try:
                    partes.append(int(p))
                except ValueError:
                    partes.append(0)
            versiones.append((tuple(partes), j))
    if not versiones:
        return None
    versiones.sort(key=lambda t: t[0], reverse=True)
    return versiones[0][1]


# ---------------------------------------------------------------------------
# MODELO VIVO: la BD canónica de Costeo es la fuente de verdad
# ---------------------------------------------------------------------------

# Columnas del catálogo publicado (misma vista que usa el propio exportador
# de Costeo: `costos_unitarios/herramientas/exportar_catalogo_json.py`).
COLS_CATALOGO = (
    "concepto_id", "paquete", "nivel_1", "nivel_2", "nivel_3", "nivel_4",
    "clave", "descripcion", "unidad", "precio_unitario", "aplicacion",
    "procedencia", "origen_precio", "apu_id", "region",
)


def ruta_bd_canonica(repo: Optional[Path] = None) -> Optional[Path]:
    """Ruta de la BD canónica viva: variable de entorno -> repo de Costeo.

    - `PONTEM_COSTOS_DB` tiene prioridad (se define a nivel de usuario para que
      la hereden todos los repos sin tocar código).
    - Sin ella: `<repo de costeo>/costos_canonico.db`.
    """
    env = os.environ.get("PONTEM_COSTOS_DB")
    if env and Path(env).is_file():
        return Path(env).expanduser().resolve()
    if repo:
        viva = Path(repo) / "costos_canonico.db"
        if viva.is_file():
            return viva.resolve()
    return None


def _importar_api_costeo(repo: Optional[Path]):
    """Importa `pontem_costos.consultas_sql` del repo de Costeo (read-only).

    Devuelve el módulo o None. Si Costeo no está importable, el consumidor
    sigue funcionando con SQL directo sobre las vistas públicas.
    """
    if repo is None:
        return None
    raiz = str(Path(repo).resolve())
    if raiz not in sys.path:
        sys.path.insert(0, raiz)
    try:
        from pontem_costos import consultas_sql  # type: ignore
        return consultas_sql
    except Exception:
        return None


def _firma_bd(db: Path) -> tuple:
    """Huella barata de la BD (archivo + WAL) para invalidar el caché."""
    firma = []
    for p in (db, Path(f"{db}-wal")):
        try:
            st = p.stat()
            firma.append((st.st_mtime_ns, st.st_size))
        except OSError:
            firma.append(None)
    return tuple(firma)


@lru_cache(maxsize=16)
def _info_bd_cached(db_str: str, _firma: tuple) -> dict:
    """Lee los metadatos de la BD canónica una sola vez por versión.

    Las vistas públicas (`v_concepto_publicado`, `v_apu_resumen`) tardan
    ~2-3 s cada una; llamarlas en cada rerun de la UI congela la app.
    """
    db = Path(db_str)
    info: dict = {"modo": "bd", "ruta": str(db)}
    try:
        conn = sqlite3.connect(db.as_uri() + "?mode=ro", uri=True)
        conn.row_factory = sqlite3.Row
        info["conceptos"] = conn.execute(
            "SELECT COUNT(*) FROM v_concepto_publicado").fetchone()[0]
        try:
            info["apus"] = conn.execute(
                "SELECT COUNT(*) FROM v_apu_resumen").fetchone()[0]
        except Exception:
            info["apus"] = None
        try:
            meta = dict(conn.execute(
                "SELECT clave, valor FROM esquema_meta").fetchall())
            info.update({k: meta.get(k) for k in
                         ("version_esquema", "fecha_esquema", "moneda", "region")})
            info["version"] = meta.get("version_esquema")
            info["fecha_generado"] = meta.get("fecha_esquema")
        except Exception:
            pass
        conn.close()
    except Exception as e:
        info["error"] = str(e)
    return info


def info_fuente_costos(repo: Optional[str | Path] = None) -> dict:
    """Describe la fuente de costos resuelta (para la UI y los diagnostics).

    Devuelve: {"modo": "bd"|"json", "ruta", "conceptos", "apus", "version",
    "fecha_generado", "moneda"} o {} si no hay nada.
    """
    repo_path = Path(repo).resolve() if repo else descubrir_repo_costeo()
    info: dict = {}

    # 1) BD viva (modelo vigente)
    db = ruta_bd_canonica(repo_path)
    if db:
        return dict(_info_bd_cached(str(db), _firma_bd(db)))

    # 2) JSON (legacy)
    indice = ruta_indice(repo_path) if repo_path else None
    if indice and Path(indice).exists():
        info = {"modo": "json", "ruta": str(indice),
                "version": Path(indice).parent.name}
        manifest = Path(indice).parent / "manifest.json"
        if manifest.exists():
            try:
                contrato = json.loads(
                    manifest.read_text(encoding="utf-8")).get("contrato", {})
                info.update({k: contrato.get(k) for k in
                             ("version", "fecha_generado", "conceptos", "apus", "moneda")})
            except Exception:
                pass
        return info
    return {}


def ruta_indice(repo: Path) -> Optional[Path]:
    """Devuelve la ruta al catalogo_costos.json que se debe consumir.

    Prioridad: variable `PONTEM_COSTOS_JSON` -> paquete publicado
    (`dist/contrato_costos/<version>/`) -> JSON de trabajo del repo.
    """
    env = os.environ.get("PONTEM_COSTOS_JSON")
    if env and Path(env).exists():
        return Path(env)

    snapshot = _snapshot_contrato(repo)
    if snapshot:
        return snapshot

    for cand in [
        repo / "costos_unitarios" / "catalogo_costos.json",
        repo / "catalogo_costos.json",
    ]:
        if cand.exists():
            return cand
    # búsqueda recursiva
    for cand in repo.glob("**/catalogo_costos.json"):
        return cand
    return None


# ---------------------------------------------------------------------------
# Cliente
# ---------------------------------------------------------------------------

class ClienteCosteo:
    """Consume el sistema de costos PONTEM (buscador oficial o JSON directo)."""

    def __init__(self, repo: Optional[str | Path] = None):
        self.repo: Optional[Path] = None
        self.indice_path: Optional[Path] = None
        self.db_path: Optional[Path] = None    # BD canónica viva (modelo vivo)
        self.modo = "json"                     # "bd" | "json"
        self.buscador = None            # módulo buscador_costos (Nivel 3)
        self._api = None                # módulo pontem_costos.consultas_sql
        self._conceptos: Optional[list] = None
        self._por_clave: dict[str, dict] = {}
        self._norm_desc: list[str] = []   # descripciones ya normalizadas
        self._norm_uni: list[str] = []    # unidades ya normalizadas
        self.nivel = None               # 4 = BD viva, 2/3 = buscador, 1 = JSON
        self._descubrir(repo)

    # -- descubrimiento -------------------------------------------------
    def _descubrir(self, repo: Optional[str | Path]):
        self.repo = Path(repo).resolve() if repo else descubrir_repo_costeo()
        if self.repo is None:
            return

        # API oficial de Costeo (read-only) — se intenta siempre.
        self._api = _importar_api_costeo(self.repo)

        # (1) JSON explícito: manda si el usuario lo pidió a mano.
        json_env = os.environ.get("PONTEM_COSTOS_JSON")
        if json_env and Path(json_env).exists():
            self.indice_path = Path(json_env)
            self.modo = "json"
            self.nivel = 1
            self._cargar_json()
            if self._conceptos:
                return

        # (2) BD canónica viva: UNA fuente de verdad (modelo vigente).
        db = ruta_bd_canonica(self.repo)
        if db is not None:
            self.db_path = db
            self.modo = "bd"
            self._cargar_desde_bd()
            if self._conceptos:
                self.nivel = 4
                return
            # Sin catálogo en la BD: se degrada al JSON (si lo hay).
            self.modo = "json"

        # (3) JSON: paquete publicado o JSON de trabajo (legacy).
        self.indice_path = ruta_indice(self.repo)

        # Nivel 3: intentar importar el buscador oficial
        buscador_py = self.repo / "buscador_costos.py"
        if buscador_py.exists():
            try:
                spec = importlib.util.spec_from_file_location(
                    "buscador_costos_pontem", str(buscador_py)
                )
                mod = importlib.util.module_from_spec(spec)
                spec.loader.exec_module(mod)  # type: ignore
                self.buscador = mod
                self.nivel = 3
                return
            except Exception:
                self.buscador = None

        # Nivel 1: leer el JSON directamente
        if self.indice_path and self.indice_path.exists():
            self.nivel = 1
            self._cargar_json()

    # -- carga desde la BD viva (read-only) -----------------------------
    def _cargar_desde_bd(self):
        """Lee el catálogo publicado de la BD canónica (vista pública).

        Es la misma vista que usa el exportador de Costeo
        (`costos_unitarios/herramientas/exportar_catalogo_json.py`): una sola
        verdad, sin copias ni snapshots.

        Se carga **una vez por sesión** (≈3 s) porque `v_concepto_publicado`
        materializa varias vistas y cuesta ~3.4 s por consulta: buscar contra
        la vista en cada concepto sería inviable. La búsqueda posterior se hace
        en memoria con las descripciones ya normalizadas.
        """
        if self._conceptos is not None:
            return
        if not self.db_path or not Path(self.db_path).is_file():
            return
        try:
            conn = sqlite3.connect(self.db_path.as_uri() + "?mode=ro", uri=True)
            conn.row_factory = sqlite3.Row
            cols = ", ".join(COLS_CATALOGO)
            rows = conn.execute(
                f"SELECT {cols} FROM v_concepto_publicado").fetchall()
            conn.close()
        except Exception:
            return
        conceptos = []
        for r in rows:
            d = dict(r)
            conceptos.append(d)
            k = d.get("clave")
            if k:
                self._por_clave[k] = d
        self._conceptos = conceptos
        self._preparar_indice_memoria()

    def _preparar_indice_memoria(self):
        """Normaliza descripción/unidad una sola vez (evita 20k `_norm` por búsqueda)."""
        self._norm_desc = [_norm(c.get("descripcion")) for c in (self._conceptos or [])]
        self._norm_uni = [_norm(c.get("unidad")) for c in (self._conceptos or [])]

    # -- carga JSON (Nivel 1) ------------------------------------------
    def _cargar_json(self):
        if self._conceptos is not None:
            return
        if not self.indice_path or not self.indice_path.exists():
            return
        data = json.loads(self.indice_path.read_text(encoding="utf-8"))
        self._conceptos = data.get("conceptos", [])
        for c in self._conceptos:
            k = c.get("clave")
            if k:
                self._por_clave[k] = c
        self._preparar_indice_memoria()

    # -- estado ---------------------------------------------------------
    @property
    def disponible(self) -> bool:
        return self.buscador is not None or bool(self._conceptos) or (
            self.indice_path is not None and self.indice_path.exists()
        )

    def descripcion_contrato(self) -> str:
        if self.modo == "bd" and self.db_path:
            n = len(self._conceptos or [])
            return (f"BD canónica viva (read-only) — {self.db_path} · "
                    f"{n:,} conceptos publicados")
        if self.nivel == 3:
            return f"Nivel 3 — buscador oficial (buscador_costos.py) en {self.repo}"
        if self.nivel == 1:
            return f"Nivel 1 — lectura directa del JSON en {self.indice_path}"
        return "No disponible"

    @property
    def es_bd_viva(self) -> bool:
        """True si el catálogo viene de la BD canónica (modelo vivo)."""
        return self.modo == "bd" and self.db_path is not None

    @property
    def es_paquete_publicado(self) -> bool:
        """True si el JSON viene del paquete publicado (dist/contrato_costos)."""
        if self.indice_path is None:
            return False
        try:
            return "contrato_costos" in self.indice_path.parts
        except Exception:
            return False

    # -- búsqueda -------------------------------------------------------
    def buscar(self, texto: str, limite: int = 20,
               unidad: Optional[str] = None) -> list[dict]:
        """Busca conceptos por texto.

        En modo BD se usa el **índice en memoria** (el catálogo ya está cargado):
        `v_concepto_publicado` materializa varias vistas y cuesta ~3.4 s por
        consulta, así que golpearla por cada concepto sería inviable. La
        búsqueda en memoria usa descripciones ya normalizadas (≈20 ms).

        En modo JSON se conservan los caminos de siempre (buscador oficial /
        barrido en memoria).
        """
        if self.buscador is not None:
            try:
                return self.buscador.buscar(
                    texto, unidad=unidad, limite=limite,
                    ruta_indice=str(self.indice_path) if self.indice_path else None,
                )
            except TypeError:
                # versión de buscador sin ruta_indice/unidad
                return self.buscador.buscar(texto, limite=limite)
            except Exception:
                pass  # cae al fallback

        # Barrido en memoria (Nivel 1 y modo BD)
        if self.modo == "bd":
            self._cargar_desde_bd()
        else:
            self._cargar_json()
        if not self._conceptos:
            return []
        q = _norm(texto)
        tokens = q.split()
        q_uni = _norm(unidad) if unidad else None
        salida = []
        norm_desc = getattr(self, "_norm_desc", None)
        norm_uni = getattr(self, "_norm_uni", None)
        for i, c in enumerate(self._conceptos):
            if q_uni and (norm_uni[i] if norm_uni else _norm(c.get("unidad"))) != q_uni:
                continue
            desc = norm_desc[i] if norm_desc else _norm(c.get("descripcion"))
            hay = sum(1 for t in tokens if t in desc)
            if tokens and hay == 0:
                continue
            score = hay / len(tokens) if tokens else 1.0
            if q and q in desc:
                score += 0.5
            if tokens and hay == len(tokens):
                score += 0.3
            salida.append((score, c))
        salida.sort(key=lambda x: -x[0])
        res = []
        for score, c in salida[:limite]:
            d = dict(c)
            d["score"] = round(score, 3)
            res.append(d)
        return res

    def por_clave(self, clave: str) -> Optional[dict]:
        """Devuelve el concepto con esa clave exacta (o None).

        Primero el índice en memoria; si la clave no estaba cuando se cargó el
        catálogo, se consulta la API oficial de Costeo (read-only).
        """
        if self.buscador is not None:
            try:
                return self.buscador.buscar_por_clave(
                    clave, ruta_indice=str(self.indice_path) if self.indice_path else None
                )
            except TypeError:
                return self.buscador.buscar_por_clave(clave)
            except Exception:
                pass
        if self.modo == "bd":
            self._cargar_desde_bd()
        else:
            self._cargar_json()
        c = self._por_clave.get(clave)
        if c is not None:
            return c
        # Clave posterior a la carga del índice: preguntar a la API de Costeo.
        if self.modo == "bd" and self._api is not None and self.db_path:
            try:
                d = self._api.obtener_concepto(clave, ruta_db=str(self.db_path))
                if d and d.get("concepto"):
                    return dict(d["concepto"])
            except Exception:
                pass
        return None

    def todos(self) -> list[dict]:
        """Todos los conceptos (para indexar)."""
        if self.modo == "bd":
            self._cargar_desde_bd()
        else:
            self._cargar_json()
        return self._conceptos or []


# ---------------------------------------------------------------------------
# Test rápido
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    cli = ClienteCosteo()
    print("Repo:", cli.repo)
    print("Contrato:", cli.descripcion_contrato())
    if cli.disponible:
        for r in cli.buscar("muro de block 15cm", limite=3):
            print(f"  [{r.get('score')}] {r.get('clave')} | {r.get('unidad')} | ${r.get('precio_unitario')} | {r.get('descripcion','')[:50]}")