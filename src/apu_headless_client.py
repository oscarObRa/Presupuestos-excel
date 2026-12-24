"""
apu_headless_client.py
======================
Cliente local del contrato CLI de PONTEM APU (`apu_headless` v1.0).

Presupuestos-excel NO importa `PU_LAB/src` (ambos repos usan el paquete
`src`); lo invoca como proceso separado y consume el sobre JSON del contrato:

    python C:\\Pontem_dev\\PU_LAB\\src\\apu_headless.py <comando> [opciones]

- stdout: un unico JSON UTF-8 (`schema_version`, `comando`, `ok`, `exit_code`,
  `data`, `errores`, `advertencias`).
- stderr: progreso/diagnostico del agente.

Rutas configurables por entorno:
- `PONTEM_APU_LAB`: carpeta del repositorio PU_LAB (default: hermana de este repo).
- `PONTEM_APU_HEADLESS`: ruta exacta a `apu_headless.py` (o `.bat`).
- `PONTEM_APU_PYTHON`: interprete a usar (default: `sys.executable`).
- `PONTEM_APU_TIMEOUT`: timeout en segundos para comandos (default: 600).

Este cliente es de solo lectura hacia la canonica: no existe ninguna llamada a
`promover` sin `confirmar=True` explicito, y la UI de Presupuestos no la usa.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any, Optional, Sequence

SCHEMA_VERSION_ESPERADA = "1.0"
DEFAULT_LAB_DIR = Path(__file__).resolve().parents[2] / "PU_LAB"
DEFAULT_TIMEOUT = 600.0


class ApuHeadlessError(Exception):
    """Error al ejecutar o interpretar `apu_headless`."""

    def __init__(
        self,
        mensaje: str,
        *,
        exit_code: Optional[int] = None,
        envelope: Optional[dict[str, Any]] = None,
        stderr: str = "",
    ):
        super().__init__(mensaje)
        self.exit_code = exit_code
        self.envelope = envelope
        self.stderr = stderr


def ruta_lab() -> Path:
    """Carpeta de PU_LAB (override por `PONTEM_APU_LAB`)."""
    env = os.environ.get("PONTEM_APU_LAB")
    return Path(env) if env else DEFAULT_LAB_DIR


def ruta_headless() -> Path:
    """Ruta al script `apu_headless.py` (o wrapper `.bat`)."""
    env = os.environ.get("PONTEM_APU_HEADLESS")
    if env:
        return Path(env)
    return ruta_lab() / "src" / "apu_headless.py"


def _en_directorio(ruta: Path, base: Path) -> bool:
    try:
        ruta.resolve().relative_to(base.resolve())
        return True
    except Exception:
        return False


def python_ejecutable(script: Optional[Path] = None) -> str:
    """Resuelve el intérprete Python para ejecutar `apu_headless` (B-35).

    Prioridad:
    1. Variable explícita `PONTEM_APU_PYTHON`.
    2. `venv` / `.venv` propio de `PU_LAB` cuando el script vive dentro de
       `PU_LAB` (evita importar dependencias de PU_LAB con el venv de este repo).
    3. `sys.executable` como respaldo.
    """
    env = os.environ.get("PONTEM_APU_PYTHON")
    if env:
        return env
    lab = ruta_lab()
    target = script or ruta_headless()
    if lab.is_dir() and _en_directorio(target, lab):
        for cand in (
            lab / "venv" / "Scripts" / "python.exe",
            lab / ".venv" / "Scripts" / "python.exe",
            lab / "venv" / "bin" / "python",
            lab / ".venv" / "bin" / "python",
        ):
            if cand.is_file():
                return str(cand)
    return sys.executable


def _timeout(valor: Optional[float]) -> float:
    if valor is not None:
        return float(valor)
    try:
        return float(os.environ.get("PONTEM_APU_TIMEOUT") or DEFAULT_TIMEOUT)
    except (TypeError, ValueError):
        return DEFAULT_TIMEOUT


def _es_wrapper_shell(script: Path) -> bool:
    return script.suffix.lower() in (".bat", ".cmd")


def _comando_base(script: Path) -> tuple[list[str], Path]:
    if _es_wrapper_shell(script):
        return [str(script)], script.parent
    lab = ruta_lab()
    cwd = lab if lab.is_dir() else script.parent.parent
    return [python_ejecutable(script), str(script)], cwd


def _usar_request_file(textos: Sequence[Optional[str]]) -> bool:
    """True si conviene pasar el payload vía `--request-file` (B-35).

    Evita interpretación de metacaracteres (`&`, `|`, `%VAR%`, `>`) cuando
    `PONTEM_APU_HEADLESS` apunta a un `.bat`/`.cmd` y el límite de 8,191 chars
    en la línea de comandos de Windows.
    """
    if _es_wrapper_shell(ruta_headless()):
        return True
    total = sum(len(str(t or "")) for t in textos)
    return total > 4000


def _parsear_salida(stdout: str, stderr: str = "") -> dict[str, Any]:
    texto = (stdout or "").lstrip("\ufeff").strip()
    if not texto:
        detalle = ""
        if stderr and stderr.strip():
            ultima = stderr.strip().splitlines()[-1].strip()
            detalle = f" ({ultima[:240]})"
        raise ApuHeadlessError(
            f"apu_headless no devolvio JSON en stdout{detalle}",
            stderr=stderr,
        )
    try:
        payload = json.loads(texto)
    except json.JSONDecodeError:
        # Tolerar ruido accidental antes/despues del JSON (p. ej. un print
        # suelto de una dependencia); el contrato exige stdout puro, pero no
        # queremos romper la UI por un aviso ajeno.
        inicio = texto.find("{")
        fin = texto.rfind("}")
        if inicio < 0 or fin <= inicio:
            raise ApuHeadlessError(
                "stdout de apu_headless no es JSON valido",
                stderr=stderr,
            )
        try:
            payload = json.loads(texto[inicio : fin + 1])
        except json.JSONDecodeError as exc:
            raise ApuHeadlessError(
                f"JSON invalido de apu_headless: {exc}",
                stderr=stderr,
            ) from exc
    if not isinstance(payload, dict):
        raise ApuHeadlessError(
            "respuesta de apu_headless debe ser un objeto JSON",
            stderr=stderr,
        )
    return payload


def invocar(
    comando: str,
    args: Optional[Sequence[str]] = None,
    *,
    request: Optional[dict[str, Any]] = None,
    timeout: Optional[float] = None,
    response_file: Optional[str] = None,
) -> dict[str, Any]:
    """Ejecuta `apu_headless <comando>` y devuelve el sobre JSON.

    No lanza excepcion cuando el sobre trae `ok=false`: eso es un error de
    negocio del contrato y el llamador decide como mostrarlo. Solo lanza
    `ApuHeadlessError` si el proceso no se pudo ejecutar, expiro o la salida
    no es JSON valido.
    """
    script = ruta_headless()
    if not script.exists():
        raise ApuHeadlessError(
            f"No se encontro el CLI de Apu en {script}. "
            "Define PONTEM_APU_HEADLESS o PONTEM_APU_LAB."
        )

    argv, cwd = _comando_base(script)
    argv.extend([str(comando)])
    argv.extend(str(a) for a in (args or []))

    request_path: Optional[Path] = None
    try:
        if request is not None:
            fd, nombre = tempfile.mkstemp(prefix="apu_req_", suffix=".json")
            os.close(fd)
            request_path = Path(nombre)
            request_path.write_text(
                json.dumps(request, ensure_ascii=False), encoding="utf-8"
            )
            argv.extend(["--request-file", str(request_path)])
        if response_file:
            argv.extend(["--response-file", str(response_file)])

        env = os.environ.copy()
        env.setdefault("PYTHONUTF8", "1")
        try:
            proc = subprocess.run(
                argv,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                cwd=str(cwd),
                env=env,
                timeout=_timeout(timeout),
            )
        except subprocess.TimeoutExpired as exc:
            raise ApuHeadlessError(
                f"apu_headless {comando} excedio el timeout de {_timeout(timeout):.0f}s"
            ) from exc
        except FileNotFoundError as exc:
            raise ApuHeadlessError(
                f"No se pudo ejecutar el interprete {argv[0]!r}: {exc}"
            ) from exc
        except OSError as exc:
            raise ApuHeadlessError(f"No se pudo ejecutar apu_headless: {exc}") from exc

        stderr = proc.stderr or ""
        stdout = proc.stdout or ""
        if not stdout.strip() and response_file:
            ruta_resp = Path(response_file)
            if ruta_resp.exists():
                stdout = ruta_resp.read_text(encoding="utf-8", errors="replace")
        try:
            envelope = _parsear_salida(stdout, stderr)
        except ApuHeadlessError as exc:
            exc.exit_code = proc.returncode
            raise
        return envelope
    finally:
        if request_path is not None:
            try:
                request_path.unlink()
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Comandos del contrato (azucar tipado)
# ---------------------------------------------------------------------------

def info(timeout: Optional[float] = 60) -> dict[str, Any]:
    return invocar("info", timeout=timeout)


def generar(
    concepto: str,
    unidad: str = "m2",
    alcance: str = "ambiguo",
    clave_concepto: Optional[str] = None,
    sesion_id: Optional[str] = None,
    *,
    timeout: Optional[float] = None,
) -> dict[str, Any]:
    if _usar_request_file([concepto, unidad, clave_concepto, sesion_id]):
        req: dict[str, Any] = {
            "concepto": concepto,
            "unidad": unidad or "m2",
            "alcance": alcance,
        }
        if clave_concepto:
            req["clave_concepto"] = clave_concepto
        if sesion_id:
            req["sesion_id"] = sesion_id
        return invocar("generar", request=req, timeout=timeout)
    args = ["--concepto", concepto, "--unidad", unidad or "m2", "--alcance", alcance]
    if clave_concepto:
        args += ["--clave-concepto", clave_concepto]
    if sesion_id:
        args += ["--sesion-id", sesion_id]
    return invocar("generar", args, timeout=timeout)


def normalizar(
    texto: str,
    tipo: Optional[str] = None,
    limite: int = 8,
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    if _usar_request_file([texto, tipo]):
        req: dict[str, Any] = {"texto": texto, "limite": int(limite)}
        if tipo:
            req["tipo"] = tipo
        return invocar("normalizar", request=req, timeout=timeout)
    args = ["--texto", texto, "--limite", str(int(limite))]
    if tipo:
        args += ["--tipo", tipo]
    return invocar("normalizar", args, timeout=timeout)


def normalizar_lineas(
    texto: Optional[str] = None,
    archivo: Optional[str] = None,
    limite_por_linea: int = 8,
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    args = ["--limite-por-linea", str(int(limite_por_linea))]
    if texto is not None:
        args += ["--texto", texto]
    if archivo:
        args += ["--archivo", str(archivo)]
    return invocar("normalizar-lineas", args, timeout=timeout)


def crear_manual(request: dict[str, Any], *, timeout: Optional[float] = 120) -> dict[str, Any]:
    return invocar("crear-manual", request=request, timeout=timeout)


def obtener(
    borrador_codigo: str,
    incluir_pendientes: bool = True,
    *,
    timeout: Optional[float] = 60,
) -> dict[str, Any]:
    args = ["--borrador", borrador_codigo]
    if not incluir_pendientes:
        args.append("--sin-pendientes")
    return invocar("obtener", args, timeout=timeout)


def listar(
    estado: Optional[str] = None,
    limite: int = 50,
    *,
    timeout: Optional[float] = 60,
) -> dict[str, Any]:
    args = ["--limite", str(int(limite))]
    if estado:
        args += ["--estado", estado]
    return invocar("listar", args, timeout=timeout)


def validar(borrador_codigo: str, *, timeout: Optional[float] = 120) -> dict[str, Any]:
    return invocar("validar", ["--borrador", borrador_codigo], timeout=timeout)


def editar_componentes(
    borrador_codigo: str,
    componentes: list[dict[str, Any]],
    actor: str = "USUARIO",
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    return invocar(
        "editar-componentes",
        request={
            "borrador_codigo": borrador_codigo,
            "actor": actor,
            "componentes": componentes,
        },
        timeout=timeout,
    )


def agregar_componentes(
    borrador_codigo: str,
    componentes: list[dict[str, Any]],
    actor: str = "USUARIO",
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    return invocar(
        "agregar-componentes",
        request={
            "borrador_codigo": borrador_codigo,
            "actor": actor,
            "componentes": componentes,
        },
        timeout=timeout,
    )


def crear_insumo_faltante(
    descripcion: str,
    unidad: str,
    tipo: str = "material",
    borrador_codigo: Optional[str] = None,
    sesion_id: Optional[str] = None,
    justificacion: Optional[str] = None,
    actor: str = "USUARIO",
    *,
    timeout: Optional[float] = 60,
) -> dict[str, Any]:
    request: dict[str, Any] = {
        "descripcion": descripcion,
        "unidad": unidad,
        "tipo": tipo,
        "justificacion": justificacion,
        "actor": actor,
    }
    if borrador_codigo:
        request["borrador_codigo"] = borrador_codigo
    if sesion_id:
        request["sesion_id"] = sesion_id
    return invocar("crear-insumo-faltante", request=request, timeout=timeout)


def resolver_pendiente(
    id_temporal: str,
    clave_oficial: str,
    estado: str = "aprobado",
    *,
    timeout: Optional[float] = 60,
) -> dict[str, Any]:
    return invocar(
        "resolver-pendiente",
        ["--id-temporal", id_temporal, "--clave-oficial", clave_oficial,
         "--estado", estado],
        timeout=timeout,
    )


def aprobar(
    borrador_codigo: str,
    revisado_por: str = "USUARIO",
    aprobado_por: str = "USUARIO",
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    return invocar(
        "aprobar",
        ["--borrador", borrador_codigo, "--revisado-por", revisado_por,
         "--aprobado-por", aprobado_por],
        timeout=timeout,
    )


def rechazar(
    borrador_codigo: str,
    motivo: str = "",
    actor: str = "USUARIO",
    *,
    timeout: Optional[float] = 60,
) -> dict[str, Any]:
    if _usar_request_file([borrador_codigo, motivo, actor]):
        return invocar(
            "rechazar",
            request={
                "borrador_codigo": borrador_codigo,
                "motivo": motivo,
                "actor": actor,
            },
            timeout=timeout,
        )
    return invocar(
        "rechazar",
        ["--borrador", borrador_codigo, "--motivo", motivo, "--actor", actor],
        timeout=timeout,
    )


def exportar_excel(
    borrador_codigo: str,
    salida: Optional[str] = None,
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    args = ["--borrador", borrador_codigo]
    if salida:
        args += ["--salida", str(salida)]
    return invocar("exportar-excel", args, timeout=timeout)


def importar_excel(
    borrador_codigo: str,
    archivo: str,
    revisado_por: str = "USUARIO",
    *,
    timeout: Optional[float] = 120,
) -> dict[str, Any]:
    return invocar(
        "importar-excel",
        ["--borrador", borrador_codigo, "--archivo", str(archivo),
         "--revisado-por", revisado_por],
        timeout=timeout,
    )


def promover(
    borrador_codigo: str,
    aprobado_por: str = "USUARIO",
    confirmar: bool = False,
    *,
    timeout: Optional[float] = 180,
) -> dict[str, Any]:
    """Promocion controlada. Exige `confirmar=True` y escribe en la canonica
    segun el contrato v1.0; la UI de Presupuestos NO debe llamarla."""
    args = ["--borrador", borrador_codigo, "--aprobado-por", aprobado_por]
    if confirmar:
        args.append("--confirmar")
    return invocar("promover", args, timeout=timeout)


def promover_staging(
    borrador_codigo: str,
    aprobado_por: str = "USUARIO",
    staging_db: Optional[str] = None,
    *,
    timeout: Optional[float] = 180,
) -> dict[str, Any]:
    """Promoción controlada a `costos_staging.db` (Fase 2; nunca toca canónica)."""
    args = ["--borrador", borrador_codigo, "--aprobado-por", aprobado_por]
    if staging_db:
        args += ["--staging-db", str(staging_db)]
    return invocar("promover-staging", args, timeout=timeout)


def mensaje_error(envelope: Optional[dict[str, Any]]) -> str:
    """Resumen legible de `errores[]` de un sobre `ok=false`."""
    if not isinstance(envelope, dict):
        return "Error desconocido de Apu."
    errores = envelope.get("errores") or []
    partes: list[str] = []
    for err in errores:
        if isinstance(err, dict):
            codigo = err.get("codigo") or "error"
            mensaje = err.get("mensaje") or ""
            partes.append(f"{codigo}: {mensaje}" if mensaje else str(codigo))
        elif err:
            partes.append(str(err))
    return " | ".join(partes) or "Error desconocido de Apu."
