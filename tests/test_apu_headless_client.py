"""
test_apu_headless_client.py
===========================
Pruebas del cliente local `apu_headless` (contrato CLI v1.0).

No requiere PU_LAB ni LLM: usa un script falso configurado con
`PONTEM_APU_HEADLESS` que responde el sobre JSON del contrato.

Ejecutar:  python tests\\test_apu_headless_client.py
"""

import json
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from src import apu_headless_client as cli  # noqa: E402

FALLOS = []


def check(cond, msg):
    if cond:
        print(f"  [OK]   {msg}")
    else:
        print(f"  [FALLA] {msg}")
        FALLOS.append(msg)


FAKE_SCRIPT = r'''
import json, sys
from pathlib import Path

args = sys.argv[1:]
cmd = args[0] if args else ""
resp_file = None
req_file = None
for i, a in enumerate(args):
    if a == "--response-file" and i + 1 < len(args):
        resp_file = args[i + 1]
    if a == "--request-file" and i + 1 < len(args):
        req_file = args[i + 1]

def emit(envelope):
    texto = json.dumps(envelope, ensure_ascii=False)
    if resp_file:
        Path(resp_file).write_text(texto, encoding="utf-8")
    print(texto, flush=True)
    raise SystemExit(envelope.get("exit_code", 0))

if cmd == "info":
    emit({"schema_version": "1.0", "comando": "info", "ok": True, "exit_code": 0,
          "data": {"local": True, "rutas": {"lab_dir": "X"}}, "errores": [], "advertencias": []})

if cmd == "normalizar":
    texto = args[args.index("--texto") + 1] if "--texto" in args else ""
    emit({"schema_version": "1.0", "comando": "normalizar", "ok": True, "exit_code": 0,
          "data": {"texto": texto, "total": 1,
                   "candidatos": [{"clave": "MAT-001", "descripcion": texto}]},
          "errores": [], "advertencias": []})

if cmd in ("editar-componentes", "crear-manual", "crear-insumo-faltante"):
    data = json.loads(Path(req_file).read_text(encoding="utf-8")) if req_file else None
    emit({"schema_version": "1.0", "comando": cmd, "ok": True, "exit_code": 0,
          "data": {"ok": True, "recibido": data, "args": args}, "errores": [], "advertencias": []})

if cmd == "generar":
    concepto = args[args.index("--concepto") + 1] if "--concepto" in args else ""
    if concepto == "falla":
        emit({"schema_version": "1.0", "comando": "generar", "ok": False, "exit_code": 4,
              "data": None,
              "errores": [{"codigo": "llm_error", "mensaje": "sin conexion", "detalle": None}],
              "advertencias": []})
    emit({"schema_version": "1.0", "comando": "generar", "ok": True, "exit_code": 0,
          "data": {"borrador_codigo": "BR-test", "clave_concepto": "PRE-9999",
                   "estado": "borrador_ia", "concepto": concepto},
          "errores": [], "advertencias": []})

if cmd == "promover":
    emit({"schema_version": "1.0", "comando": "promover", "ok": True, "exit_code": 0,
          "data": {"args": args}, "errores": [], "advertencias": []})

if cmd == "ruido":
    print("aviso antes del json", flush=True)
    print(json.dumps({"schema_version": "1.0", "comando": "ruido", "ok": True,
                      "exit_code": 0, "data": {}, "errores": [], "advertencias": []}), flush=True)
    raise SystemExit(0)

emit({"schema_version": "1.0", "comando": cmd, "ok": False, "exit_code": 2,
      "data": None, "errores": [{"codigo": "entrada_invalida", "mensaje": "comando desconocido",
                                 "detalle": None}], "advertencias": []})
'''


def test_info_y_normalizar(tmp):
    print("\n1. Envoltura JSON, configuracion por entorno y comando simple")
    fake = Path(tmp) / "apu_headless_fake.py"
    fake.write_text(FAKE_SCRIPT, encoding="utf-8")
    os.environ["PONTEM_APU_HEADLESS"] = str(fake)
    try:
        r = cli.info()
        check(r["ok"] is True and r["exit_code"] == 0, "info ok")
        check(r["data"]["local"] is True, "data.local presente")
        r2 = cli.normalizar("muro de block 15 cm", limite=5)
        check(r2["data"]["candidatos"][0]["clave"] == "MAT-001",
              "normalizar devuelve candidatos sin precios")
        check("precio" not in json.dumps(r2).lower(), "respuesta de normalizar no trae precio")
    finally:
        os.environ.pop("PONTEM_APU_HEADLESS", None)


def test_request_file(tmp):
    print("\n2. Comandos estructurados via archivo de request temporal")
    fake = Path(tmp) / "apu_headless_fake.py"
    fake.write_text(FAKE_SCRIPT, encoding="utf-8")
    os.environ["PONTEM_APU_HEADLESS"] = str(fake)
    try:
        comps = [{"tipo": "material", "clave": "MAT-001", "descripcion": "Cemento",
                  "unidad": "kg", "modo_cantidad": "cantidad", "cantidad": 1.0}]
        r = cli.editar_componentes("BR-test", comps, actor="Ing. Test")
        check(r["ok"] and r["data"]["recibido"]["borrador_codigo"] == "BR-test",
              "editar-componentes envia el request")
        check(r["data"]["recibido"]["componentes"] == comps,
              "componentes llegan intactos")
        r2 = cli.crear_insumo_faltante("Poste C120", "pza", tipo="material",
                                       borrador_codigo="BR-test",
                                       justificacion="No existe")
        check(r2["data"]["recibido"]["descripcion"] == "Poste C120",
              "crear-insumo-faltante envia request")
    finally:
        os.environ.pop("PONTEM_APU_HEADLESS", None)


def test_errores_y_ruido(tmp):
    print("\n3. Sobre ok=false, ruido en stdout y script inexistente")
    fake = Path(tmp) / "apu_headless_fake.py"
    fake.write_text(FAKE_SCRIPT, encoding="utf-8")
    os.environ["PONTEM_APU_HEADLESS"] = str(fake)
    try:
        r = cli.generar("falla", "m2")
        check(r["ok"] is False and r["exit_code"] == 4, "ok=false se devuelve tal cual")
        check("llm_error" in cli.mensaje_error(r), "mensaje_error incluye codigo")
        r2 = cli.invocar("ruido")
        check(r2["ok"] is True, "tolera ruido antes del JSON en stdout")
        r3 = cli.generar("muro", "m2")
        check(r3["data"]["borrador_codigo"] == "BR-test", "generar devuelve borrador")
        check(r3["data"]["clave_concepto"] == "PRE-9999",
              "generar devuelve clave provisional")
    finally:
        os.environ.pop("PONTEM_APU_HEADLESS", None)

    os.environ["PONTEM_APU_HEADLESS"] = str(Path(tmp) / "no_existe.py")
    try:
        try:
            cli.info()
            check(False, "script inexistente debe lanzar ApuHeadlessError")
        except cli.ApuHeadlessError:
            check(True, "script inexistente lanza ApuHeadlessError")
    finally:
        os.environ.pop("PONTEM_APU_HEADLESS", None)


def test_promover_confirmacion(tmp):
    print("\n4. promover solo agrega --confirmar cuando se pide")
    fake = Path(tmp) / "apu_headless_fake.py"
    fake.write_text(FAKE_SCRIPT, encoding="utf-8")
    os.environ["PONTEM_APU_HEADLESS"] = str(fake)
    try:
        sin = cli.promover("BR-test", "Ing. Test", confirmar=False)
        con = cli.promover("BR-test", "Ing. Test", confirmar=True)
        check("--confirmar" not in sin["data"]["args"], "sin confirmar no lleva --confirmar")
        check("--confirmar" in con["data"]["args"], "confirmar=True lleva --confirmar")
    finally:
        os.environ.pop("PONTEM_APU_HEADLESS", None)


def test_script_real_info():
    print("\n5. Script real de PU_LAB (si existe en esta maquina)")
    real = cli.DEFAULT_LAB_DIR / "src" / "apu_headless.py"
    if not real.exists():
        print("  [SKIP] no hay PU_LAB en esta maquina")
        return
    try:
        with real.open("rb"):
            pass
    except PermissionError:
        print("  [SKIP] sin permiso de lectura a PU_LAB en este entorno")
        return
    previo = os.environ.pop("PONTEM_APU_HEADLESS", None)
    try:
        r = cli.info()
        check(r["ok"] is True, "info real devuelve ok=true")
        check(r.get("schema_version") == "1.0", "schema_version del contrato es 1.0")
        check("api_key" not in json.dumps(r).lower(), "info no expone API key")
        check(r["data"]["local"] is True, "info confirma ejecucion local")
    finally:
        if previo is not None:
            os.environ["PONTEM_APU_HEADLESS"] = previo


def test_venv_lab_y_request_file_seguro(tmp):
    print("\n4b. B-35: autodeteccion de venv de PU_LAB y --request-file para texto largo/.bat")
    lab_dir = Path(tmp) / "fake_pu_lab"
    venv_py = lab_dir / "venv" / "Scripts" / "python.exe"
    script_lab = lab_dir / "src" / "apu_headless.py"
    venv_py.parent.mkdir(parents=True, exist_ok=True)
    script_lab.parent.mkdir(parents=True, exist_ok=True)
    venv_py.write_text("", encoding="utf-8")
    script_lab.write_text("", encoding="utf-8")

    prev_lab = os.environ.get("PONTEM_APU_LAB")
    prev_py = os.environ.pop("PONTEM_APU_PYTHON", None)
    prev_hl = os.environ.pop("PONTEM_APU_HEADLESS", None)
    os.environ["PONTEM_APU_LAB"] = str(lab_dir)
    try:
        detectado = cli.python_ejecutable()
        check(Path(detectado).resolve() == venv_py.resolve(),
              f"autodetecta venv de PU_LAB: {detectado}")
        # Texto > 4000 chars usa --request-file
        check(cli._usar_request_file(["x" * 4500]) is True,
              "texto largo activa --request-file")
        # Wrapper .bat activa --request-file
        os.environ["PONTEM_APU_HEADLESS"] = str(lab_dir / "apu_headless.bat")
        check(cli._usar_request_file(["muro & calc"]) is True,
              "wrapper .bat activa --request-file para evitar inyeccion cmd.exe")
    finally:
        if prev_lab is not None:
            os.environ["PONTEM_APU_LAB"] = prev_lab
        else:
            os.environ.pop("PONTEM_APU_LAB", None)
        if prev_py is not None:
            os.environ["PONTEM_APU_PYTHON"] = prev_py
        if prev_hl is not None:
            os.environ["PONTEM_APU_HEADLESS"] = prev_hl
        else:
            os.environ.pop("PONTEM_APU_HEADLESS", None)


def main():
    print("============================================================")
    print("CLIENTE APU_HEADLESS - contrato CLI local v1.0")
    print("============================================================")
    with tempfile.TemporaryDirectory(prefix="apu_client_test_") as tmp:
        test_info_y_normalizar(tmp)
        test_request_file(tmp)
        test_errores_y_ruido(tmp)
        test_promover_confirmacion(tmp)
        test_venv_lab_y_request_file_seguro(tmp)
        test_script_real_info()
    print("\n" + "=" * 60)
    if FALLOS:
        print(f"FALLARON {len(FALLOS)} comprobaciones:")
        for f in FALLOS:
            print(" -", f)
        raise SystemExit(1)
    print("TODAS LAS PRUEBAS PASARON")


if __name__ == "__main__":
    main()
