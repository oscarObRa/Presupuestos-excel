"""
workers.py
==========
Hilos `QThread` para tareas largas (análisis, LLM, Apu CLI y exportación) sin
bloquear el hilo principal de la interfaz PySide6.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable, Optional

from PySide6.QtCore import QThread, Signal

from src.sesion_service import analizar_entrada, exportar_entregables


class AnalisisWorker(QThread):
    """Ejecuta `sesion_service.analizar_entrada` en segundo plano."""

    paso = Signal(str)
    progreso_ia = Signal(str, int, int)
    completado = Signal(dict)
    error = Signal(str)

    def __init__(
        self,
        ruta_entrada: str | Path,
        *,
        repo_path: Optional[str | Path] = None,
        usar_ia: bool = False,
        llm_cliente=None,
        llm_cfg: Optional[dict] = None,
        parent=None,
    ):
        super().__init__(parent)
        self._ruta = ruta_entrada
        self._repo = repo_path
        self._usar_ia = usar_ia
        self._llm = llm_cliente
        self._llm_cfg = llm_cfg

    def run(self) -> None:
        try:
            res = analizar_entrada(
                self._ruta,
                repo_path=self._repo,
                usar_ia=self._usar_ia,
                llm_cliente=self._llm,
                llm_cfg=self._llm_cfg,
                on_paso=self.paso.emit,
                on_progreso_ia=self.progreso_ia.emit,
            )
            self.completado.emit(res)
        except Exception as exc:
            self.error.emit(str(exc))


class ExportarWorker(QThread):
    """Ejecuta `sesion_service.exportar_entregables` en segundo plano."""

    completado = Signal(dict)
    error = Signal(str)

    def __init__(self, kwargs: dict[str, Any], parent=None):
        super().__init__(parent)
        self._kwargs = dict(kwargs)

    def run(self) -> None:
        try:
            res = exportar_entregables(**self._kwargs)
            self.completado.emit(res)
        except Exception as exc:
            self.error.emit(str(exc))


class FuncionWorker(QThread):
    """Ejecuta cualquier llamada bloqueante (p. ej. `apu_headless`) en QThread."""

    completado = Signal(object)
    error = Signal(str)

    def __init__(self, fn: Callable[[], Any], parent=None):
        super().__init__(parent)
        self._fn = fn

    def run(self) -> None:
        try:
            self.completado.emit(self._fn())
        except Exception as exc:
            self.error.emit(str(exc))


class IaWorker(QThread):
    """Ejecuta la consulta de IA bajo demanda emitiendo progreso por lote."""

    progreso_ia = Signal(str, int, int)
    completado = Signal(dict)
    error = Signal(str)

    def __init__(
        self,
        *,
        llm_cliente,
        resultados_base: list[dict],
        buscar,
        cost_client,
        auto_aplicar: bool = True,
        parent=None,
    ):
        super().__init__(parent)
        self._llm = llm_cliente
        self._resultados = resultados_base
        self._buscar = buscar
        self._cost_client = cost_client
        self._auto_aplicar = auto_aplicar

    def run(self) -> None:
        try:
            from src.llm import CONFIANZA_MIN_IA, aplicar_sugerencias

            stats: dict[str, Any] = {}
            sugs = self._llm.resolver(
                self._resultados,
                buscar=self._buscar,
                stats=stats,
                on_progreso=self.progreso_ia.emit,
            )
            aplicadas = aplicar_sugerencias(
                self._resultados,
                self._cost_client,
                sugs,
                auto_aplicar=self._auto_aplicar,
                confianza_minima=CONFIANZA_MIN_IA,
            )
            quedan = sum(
                1 for r in self._resultados if r.get("estado") in ("dudoso", "sin_match")
            )
            stats.update(
                sugerencias=len(sugs),
                aplicadas=int(aplicadas),
                no_aplicadas=max(0, len(sugs) - int(aplicadas)),
                quedan=quedan,
            )
            self.completado.emit(stats)
        except Exception as exc:
            self.error.emit(str(exc))
