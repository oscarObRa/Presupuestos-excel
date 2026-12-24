"""
apu_db.py
=========
Proveedor de APUs sobre la **BD canónica de costos** (`costos_canonico.db`),
según el contrato de consumo v1.2 del repo de costeos
(`docs/CONTRATO_CONSULTA_COSTOS_SQL.md` y el `LEEME.md` del paquete publicado).

MODELO VIVO (vigente desde 2026-12-03)
-------------------------------------
Una sola fuente de verdad: la BD canónica de Costeo.

    C:\\Pontem_dev\\costeo\\costos_canonico.db

- `PONTEM_COSTOS_DB` (variable de entorno de usuario) apunta a esa ruta; sin
  ella se usa `<repo de costeo>/costos_canonico.db`.
- Cuando Costeo actualiza la BD, el consumidor ve el cambio al instante: no
  hay copias, ni versiones, ni snapshots.
- El snapshot publicado (`dist/contrato_costos/<versión>/`) queda solo como
  respaldo cuando no hay BD viva disponible.

Reglas del contrato que este módulo respeta:

- La BD se abre **read-only** (`?mode=ro`).
- Solo se consultan **vistas públicas**; nunca tablas internas:

      v_concepto_pu        -> PU oficial y su origen (publicado / APU / manual)
      v_concepto_publicado -> contrato estable de consumo
      v_apu_resumen        -> CD, indirectos, financiamiento, utilidad
      v_apu_linea_costo    -> matriz APU valuada (cantidad o rendimiento)
      v_rendimientos        -> rendimiento por línea

- **No** se leen los Excels de `PU2026/` ni las tablas planas de `costos.db`:
  el contrato lo prohíbe textualmente ("No leas Excel, carpetas fuente ni
  tablas internas").

El PU que manda es `v_concepto_pu.precio_unitario`, que aplica la prioridad
del modelo canónico:

    precio_unitario_publicado  >  APU con líneas  >  precio_unitario_manual

Mientras exista un PU publicado, el APU es **referencia**; por eso
`apu_de()` expone aparte `pu_oficial`, `pu_apu` y `diferencia_publicado_apu`
para que el libro pueda revelar la diferencia en vez de ocultarla.

Estructura que devuelve `apu_de(clave)`:

    {
      "clave", "descripcion", "unidad",
      "pu":            <PU oficial>,
      "insumos": [{"tipo","clave","descripcion","unidad","cantidad",
                    "costo","total","rendimiento","modo_cantidad",
                    "origen_costo"}],
      "pu_oficial", "pu_apu", "origen_precio", "diferencia_publicado_apu",
      "costo_directo", "fuente"
    }

Si la canónica no trae el APU de un concepto, `ProveedorAPU` puede completar
el **desglose** con el índice de matrices (fuente *no contractual*, se marca
`fuente="matrices"`), pero el PU **siempre** sale de la canónica. Se desactiva
con `PONTEM_COSTOS_SIN_MATRICES=1`.
"""

from __future__ import annotations

from contextlib import closing
import os
import sqlite3
from pathlib import Path
from typing import Optional

# Tipos de línea de la canónica -> secciones que usa el constructor.
# `servicio` es la "herramienta menor" migrada como importe fijo.
_MAP_TIPO = {
    "material": "material",
    "mano_obra": "mano_obra",
    "equipo": "equipo",
    "auxiliar": "auxiliar",
    "servicio": "herramienta",
    "herramienta": "herramienta",
    "maquinaria": "maquinaria",
}


def _version_snapshot(repo: Path) -> Optional[Path]:
    """Localiza el snapshot publicado en `dist/contrato_costos/<version>/`."""
    dist = repo / "dist" / "contrato_costos"
    if not dist.is_dir():
        return None
    versiones = []
    for d in dist.iterdir():
        db = d / "costos_canonico.db"
        if d.is_dir() and db.exists():
            versiones.append((_ordinar_version(d.name), db))
    if not versiones:
        return None
    versiones.sort(key=lambda t: t[0], reverse=True)
    return versiones[0][1]


def _ordinar_version(v: str):
    partes = []
    for p in str(v).replace("-", ".").split("."):
        try:
            partes.append(int(p))
        except ValueError:
            partes.append(0)
    return tuple(partes)


def _descubrir_db(repo: Optional[str | Path] = None) -> Optional[Path]:
    """Encuentra la BD canónica.

    Modelo vivo (vigente): la BD viva del repo de Costeo es la fuente de verdad.

    Orden: variable `PONTEM_COSTOS_DB` -> BD viva del repo (`costos_canonico.db`)
    -> snapshot publicado (legacy) -> repo de costeo entre carpetas hermanas.
    """
    env = os.environ.get("PONTEM_COSTOS_DB")
    if env and Path(env).exists():
        return Path(env)

    candidatos: list[Path] = []
    if repo:
        r = Path(repo)
        # (1) BD viva: la fuente de verdad (modelo vivo)
        viva = r / "costos_canonico.db"
        if viva.exists():
            candidatos.append(viva)
        # (2) snapshot publicado (legacy)
        snap = _version_snapshot(r)
        if snap:
            candidatos.append(snap)
    try:
        from src.costeo_client import descubrir_repo_costeo
        r2 = descubrir_repo_costeo()
        if r2:
            # Modelo vivo (B-25/B-36): BD viva antes que snapshot legacy
            candidatos.append(Path(r2) / "costos_canonico.db")
            snap = _version_snapshot(Path(r2))
            if snap:
                candidatos.append(snap)
    except Exception:
        pass
    candidatos.append(Path(r"C:/Pontem_dev/costeo/costos_canonico.db"))

    for c in candidatos:
        if c.exists():
            return c
    return None


class CanonicoProvider:
    """Lectura read-only de la BD canónica por vistas públicas."""

    def __init__(self, repo: Optional[str] = None, db_path: Optional[str] = None):
        self.db_path = Path(db_path) if db_path else _descubrir_db(repo)
        self._conn: Optional[sqlite3.Connection] = None
        # Caché en memoria por instancia (la instancia vive en session_state).
        # Las vistas públicas tardan ~2-4 s por consulta: consultar por cada
        # concepto (N+1) deja la app minutos en cada rerun. Se cargan una vez.
        self._conceptos_cache: Optional[dict[str, dict]] = None
        self._lineas_cache: Optional[dict[int, list[dict]]] = None
        self._cuadrillas_cache: Optional[dict[str, list[dict]]] = None

    # -- conexión (por consulta: thread-safe en Streamlit y sin locks: B-36) --
    def _abrir(self) -> sqlite3.Connection:
        if not self.db_path:
            raise RuntimeError("No se encontro la BD canonica de costos")
        uri = self.db_path.as_uri() + "?mode=ro"
        conn = sqlite3.connect(uri, uri=True)
        conn.row_factory = sqlite3.Row
        return conn

    def _c(self) -> sqlite3.Connection:
        """Compatibilidad: devuelve una conexión read-only fresca."""
        return self._abrir()

    @property
    def disponible(self) -> bool:
        return self.db_path is not None and Path(self.db_path).exists()

    def cerrar(self):
        if self._conn is not None:
            try:
                self._conn.close()
            finally:
                self._conn = None

    # -- consultas -----------------------------------------------------
    def _cargar_conceptos(self) -> dict[str, dict]:
        if self._conceptos_cache is not None:
            return self._conceptos_cache
        cache: dict[str, dict] = {}
        if self.disponible:
            try:
                with closing(self._abrir()) as conn:
                    rows = conn.execute(
                        """
                        SELECT clave, descripcion, unidad, paquete,
                               precio_unitario, precio_unitario_apu,
                               precio_unitario_publicado, precio_unitario_manual,
                               origen_precio, diferencia_publicado_apu,
                               apu_id, costo_directo, subtotal_1, subtotal_2, utilidad
                        FROM v_concepto_pu
                        """
                    ).fetchall()
                for row in rows:
                    d = dict(row)
                    clave = d.get("clave")
                    if clave is not None:
                        cache.setdefault(str(clave), d)
            except Exception:
                return {}
        self._conceptos_cache = cache
        return cache

    def _cargar_lineas(self) -> dict[int, list[dict]]:
        if self._lineas_cache is not None:
            return self._lineas_cache
        cache: dict[int, list[dict]] = {}
        if self.disponible:
            try:
                with closing(self._abrir()) as conn:
                    rows = conn.execute(
                        """
                        SELECT apu_id, orden, insumo_clave, descripcion, tipo,
                               unidad, modo_cantidad, cantidad, rendimiento,
                               cantidad_calculada, factor_desperdicio,
                               costo_unitario, importe, origen_costo,
                               precio_unitario_override, motivo_override
                        FROM v_apu_linea_costo
                        WHERE apu_es_vigente = 1
                        ORDER BY apu_id, orden
                        """
                    ).fetchall()
                for row in rows:
                    d = dict(row)
                    try:
                        apu_id = int(d.pop("apu_id"))
                    except (TypeError, ValueError):
                        continue
                    cache.setdefault(apu_id, []).append(d)
            except Exception:
                return {}
        self._lineas_cache = cache
        return cache

    def concepto(self, clave: str) -> Optional[dict]:
        """Datos del concepto con el PU que manda y su origen."""
        if not self.disponible:
            return None
        con = self._cargar_conceptos().get(str(clave))
        return dict(con) if con is not None else None

    def _cargar_cuadrillas_detalle(self) -> dict[str, list[dict]]:
        """Lee la vista pública `v_cuadrilla_detalle` en modo read-only (B-14).

        Si la vista aún no existe en la BD canónica, devuelve `{}` sin fallar
        (el constructor cae al fallback de tasa consolidada).
        """
        if self._cuadrillas_cache is not None:
            return self._cuadrillas_cache
        cache: dict[str, list[dict]] = {}
        if self.disponible:
            try:
                with closing(self._abrir()) as conn:
                    rows = conn.execute("SELECT * FROM v_cuadrilla_detalle").fetchall()
                for row in rows:
                    d = dict(row)
                    clave = str(
                        d.get("cuadrilla_clave") or d.get("clave_cuadrilla")
                        or d.get("clave") or ""
                    ).strip()
                    categoria = str(
                        d.get("categoria") or d.get("categoria_nombre")
                        or d.get("descripcion_categoria") or ""
                    ).strip()
                    cantidad = d.get("cantidad")
                    if not clave or not categoria or cantidad is None:
                        continue
                    try:
                        cant_f = float(cantidad)
                    except (TypeError, ValueError):
                        continue
                    if cant_f <= 0:
                        continue
                    cache.setdefault(clave, []).append({
                        "categoria": categoria,
                        "cantidad": cant_f,
                    })
            except Exception:
                cache = {}
        self._cuadrillas_cache = cache
        return cache

    def cuadrilla_detalle(self, clave: str) -> list[dict]:
        """Composición (categoría + cantidad) de una cuadrilla si está publicada (B-14)."""
        if not self.disponible or not clave:
            return []
        return [dict(x) for x in self._cargar_cuadrillas_detalle().get(str(clave).strip(), ())]

    def lineas_de(self, apu_id: int) -> list[dict]:
        """Matriz APU valuada (v_apu_linea_costo)."""
        if not self.disponible:
            return []
        try:
            clave_apu = int(apu_id)
        except (TypeError, ValueError):
            return []
        lineas = self._cargar_lineas().get(clave_apu, [])
        return [dict(r) for r in lineas]

    def apu_de(self, clave: str, paquete: Optional[str] = None) -> Optional[dict]:
        """APU de un concepto con el PU oficial de la canónica."""
        con = self.concepto(clave)
        if not con or not con.get("apu_id"):
            return None
        lineas = self.lineas_de(con["apu_id"])
        if not lineas:
            return None

        insumos = []
        for l in lineas:
            tipo = _MAP_TIPO.get((l.get("tipo") or "").strip().lower(), "material")
            cantidad = l.get("cantidad_calculada")
            if cantidad is None:
                cantidad = l.get("cantidad")
                if cantidad is None and l.get("rendimiento"):
                    try:
                        cantidad = 1.0 / float(l["rendimiento"])
                    except Exception:
                        cantidad = 0.0
            cantidad = float(cantidad or 0)
            costo = float(l.get("costo_unitario") or 0)
            total = l.get("importe")
            total = float(total) if total is not None else round(cantidad * costo, 4)
            insumos.append({
                "tipo": tipo,
                "clave": l.get("insumo_clave") or "",
                "descripcion": l.get("descripcion") or "",
                "unidad": l.get("unidad") or "",
                "cantidad": cantidad,
                "costo": costo,
                "total": total,
                "rendimiento": l.get("rendimiento"),
                "modo_cantidad": l.get("modo_cantidad") or "",
                "origen_costo": l.get("origen_costo") or "",
                "override": l.get("precio_unitario_override") is not None,
            })

        pu_oficial = float(con.get("precio_unitario") or 0)
        return {
            "clave": con.get("clave"),
            "descripcion": con.get("descripcion") or "",
            "unidad": con.get("unidad") or "",
            "pu": pu_oficial,
            "insumos": insumos,
            # trazabilidad del precio (regla del modelo canonico)
            "pu_oficial": pu_oficial,
            "pu_apu": float(con.get("precio_unitario_apu") or 0),
            "origen_precio": con.get("origen_precio") or "",
            "diferencia_publicado_apu": float(con.get("diferencia_publicado_apu") or 0),
            "costo_directo": float(con.get("costo_directo") or 0),
            "fuente": "canonica",
        }

    def stats(self) -> dict:
        if not self.disponible:
            return {"db": None, "disponible": False}
        info = {"db": str(self.db_path), "disponible": True}
        try:
            with closing(self._abrir()) as conn:
                row = conn.execute(
                    "SELECT COUNT(*) FROM v_concepto_publicado").fetchone()
                info["conceptos"] = row[0]
                row = conn.execute(
                    "SELECT COUNT(*) FROM v_apu_resumen").fetchone()
                info["apus"] = row[0]
                row = conn.execute(
                    "SELECT COUNT(*) FROM v_apu_linea_costo").fetchone()
                info["lineas"] = row[0]
        except Exception:
            pass
        return info


# Alias por compatibilidad con código anterior (la BD ya no es `costos.db`).
DBProvider = CanonicoProvider


class ProveedorAPU:
    """APUs de la canónica; si un concepto no tiene APU, completa el DESGLOSE
    con el índice de matrices (fuente no contractual, marcada en `fuente`).

    El PU nunca sale de las matrices: siempre manda la canónica.
    """

    def __init__(self, repo: Optional[str] = None, db_path: Optional[str] = None):
        self.canonico = CanonicoProvider(repo=repo, db_path=db_path)
        self._mat = None
        self._repo = repo

    # -- compatibilidad con el API viejo --------------------------------
    @property
    def db(self) -> CanonicoProvider:
        return self.canonico

    @property
    def db_path(self):
        return self.canonico.db_path

    @property
    def disponible(self) -> bool:
        return self.canonico.disponible or self._matrices().disponible

    def _matrices(self):
        if self._mat is None:
            from src.apu_source import MatricesProvider
            self._mat = MatricesProvider(repo=self._repo)
        return self._mat

    def _usar_matrices(self) -> bool:
        return os.environ.get("PONTEM_COSTOS_SIN_MATRICES", "").strip() not in ("1", "true", "True")

    def cargar_indice(self) -> int:
        """Cuántos conceptos tienen APU en la canónica."""
        if not self.canonico.disponible:
            return 0
        try:
            with closing(self.canonico._abrir()) as conn:
                return conn.execute(
                    "SELECT COUNT(*) FROM v_apu_resumen").fetchone()[0]
        except Exception:
            return 0

    def concepto(self, clave: str) -> Optional[dict]:
        return self.canonico.concepto(clave)

    def cuadrilla_detalle(self, clave: str) -> list[dict]:
        """Composición de cuadrilla desde la vista pública `v_cuadrilla_detalle` (B-14)."""
        return self.canonico.cuadrilla_detalle(clave) if self.canonico.disponible else []

    def apu_de(self, clave: str, paquete: Optional[str] = None) -> Optional[dict]:
        oficial = self.canonico.concepto(clave) if self.canonico.disponible else None
        a = self.canonico.apu_de(clave, paquete) if self.canonico.disponible else None
        if a and a.get("insumos"):
            return a

        # Fallback: solo el DESGLOSE. El PU sigue siendo el de la canónica.
        if not self._usar_matrices():
            return a
        m = self._matrices()
        if not m.disponible:
            return a
        am = m.apu_de(clave, paquete)
        if not am or not am.get("insumos"):
            return a
        am = dict(am)
        am["fuente"] = "matrices"
        # El PU que la matriz calcula por sí misma se conserva aparte: es la
        # señal de sanidad del desglose (si la matriz da un PU absurdo frente
        # al oficial, el desglose no es confiable y la línea debe revisarse).
        am["pu_matriz"] = float(am.get("pu") or 0)
        am["costo_directo_matriz"] = float(am.get("costo_directo") or 0)
        if oficial:
            pu_oficial = float(oficial.get("precio_unitario") or 0)
            am["pu_oficial"] = pu_oficial
            am["pu"] = pu_oficial
            am["pu_apu"] = float(oficial.get("precio_unitario_apu") or 0)
            am["origen_precio"] = oficial.get("origen_precio") or ""
            am["diferencia_publicado_apu"] = float(oficial.get("diferencia_publicado_apu") or 0)
            am["costo_directo"] = float(oficial.get("costo_directo") or 0)
        return am

    def stats(self) -> dict:
        return {
            "canonica": self.canonico.stats(),
            "matrices": self._matrices().stats() if self._mat else None,
        }


if __name__ == "__main__":
    p = ProveedorAPU()
    print("BD canonica:", p.db_path)
    print("stats:", p.stats())
    if p.canonico.disponible:
        for clave in ("10502-081", "14101-001"):
            a = p.apu_de(clave)
            if a:
                print(f"\n{clave}: PU oficial={a['pu_oficial']} | PU APU={a['pu_apu']} | "
                      f"origen={a['origen_precio']} | fuente={a['fuente']} | "
                      f"lineas={len(a['insumos'])}")
                for i in a["insumos"][:4]:
                    print(f"    {i['tipo']:10s} {i['clave']:16s} cant={i['cantidad']} "
                          f"x {i['costo']} = {i['total']}")
