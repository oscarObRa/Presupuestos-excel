# PLAN DE TRABAJO — Workbench de revisión

**Rama:** `feature/workbench-revision`
**Worktree:** `C:\Pontem_dev\Presupuestos-excel\.worktree\feature`
**Base:** `master` (`b6ad75d`)
**Último commit:** `fed9b64` — Workbench de revisión: Excel/PDF como salida final (Fase 1)

> Este archivo vive **solo en la rama de la feature** y en su worktree. Sirve
> para retomar el trabajo sin contexto previo.

---

## 1. Objetivo de la rama

Cambiar el centro de gravedad del presupuestador:

```
antes:  matchear -> generar Excel -> corregir en la hoja Revision -> re-ejecutar
ahora:  matchear -> revisar/corregir en la app -> exportar Excel + PDF
```

El **Excel/PDF es la salida final**, no el escritorio de trabajo. La app debe:

1. Mostrar las hojas reales del libro **antes** de exportarlo.
2. Permitir correcciones en la misma UI (estado, cantidad, descripción, clave,
   PU manual y desglose de cada APU).
3. Exportar Excel + PDF con exactamente lo que se revisó en pantalla.

Documento guía: `docs/funciones_futuro.md` §7 (Fase 1 ya implementada).

---

## 2. Estado actual — Fase 1 `HECHO`

Commit `fed9b64`. Suite completa en verde.

### Archivos principales

| Archivo | Qué hace |
|---|---|
| `src/workbench.py` | Modelo de sesión: correcciones por token, PU manual, overrides de APU, tablas, cálculo espejo de fórmulas, vista previa y firma. |
| `app.py` | UI en dos fases (carga → workbench) con 6 pestañas. |
| `src/constructor.py` | Soporta `apu_overrides`, estado `manual`, `pu_manual` prioritario y costo corregido en `Insumos`. |
| `tests/test_workbench.py` | 8 grupos de prueba del workbench. |
| `tests/run_all.py` | Incluye la suite nueva. |
| `README.md` | Documenta el flujo workbench y sus pestañas. |
| `docs/BACKLOG.md` | Alta `B-15` como `HECHO`. |
| `docs/funciones_futuro.md` | §7.4 Fase 1 marcada `HECHO`. |

### Pestañas de la app

| Pestaña | Para qué |
|---|---|
| **Revisión** | Filtrar y editar estado, cantidad, descripción y PU manual; aplicar candidatos; capturar conceptos manuales. |
| **Presupuesto** | Vista calculada (CD → indirectos → utilidad → IVA) antes de exportar. |
| **APU** | Desglose editable por línea (cantidad / costo); PU recalculado al instante. |
| **Hojas del libro** | Vista textual del `.xlsx` real generado en la vista previa. |
| **Validación** | Ejecuta `src/validador.py` sobre la vista previa. |
| **Exportar** | Genera y descarga `.xlsx` + `.pdf` finales. |

### Reglas de diseño vigentes

- Las correcciones **nunca mutan** el resultado original del matcher: se aplican
  sobre una copia.
- Los tokens de fila son estables: `id`, y si se repite `id#2`, `id#3`…
- El PU manual manda sobre catálogo y APU; el costo corregido de una línea de
  APU se impone al agregar `Insumos`.
- La vista previa y la exportación usan **el mismo constructor** y la misma data.
- Una firma de sesión indica si la vista quedó desactualizada.

---

## 3. Cómo trabajar aquí

Abrir una terminal **en este worktree**:

```powershell
cd C:\Pontem_dev\Presupuestos-excel\.worktree\feature
```

El worktree no trae `venv` propio (está ignorado por git). Se creó un
**junction** `venv` que apunta al entorno del repo principal:

```powershell
# Solo si se recrea el worktree:
New-Item -ItemType Junction -Path venv -Target C:\Pontem_dev\Presupuestos-excel\venv
```

Con eso, `iniciar_streamlit.bat` y cualquier comando con `venv\Scripts\...`
funcionan igual que en la carpeta principal.

### IA (DeepSeek / OpenRouter)

`src/llm.py` lee la llave de `.secrets/` **relativo al cwd**, así que el worktree
también necesita ese directorio. Se creó otro junction:

```powershell
# Solo si se recrea el worktree:
New-Item -ItemType Junction -Path .secrets -Target C:\Pontem_dev\Presupuestos-excel\.secrets
```

Comprobar que la app ve la IA (no imprime la llave):

```powershell
.\venv\Scripts\python.exe -c "from src.llm import cargar_config_llm, ClienteLLM; print(ClienteLLM(cargar_config_llm('config.yaml')).estado())"
# -> IA: deepseek / deepseek-chat
```

La IA se ejecuta **durante el análisis inicial**: hay que marcar
**"Usar IA para dudosos / sin match"** en la barra lateral **antes** de pulsar
**Analizar y abrir workbench**. Solo procesa conceptos en estado `dudoso` o
`sin_match`; con confianza >= `confianza_minima` (0.85) aplica la clave, y si no,
la deja como sugerencia visible en Revisión. `Re-matchear` no vuelve a llamar a
la IA.

Verificado con una llamada real: un muro de block en M2 devolvió `CAT-002` con
confianza `0.99`.

### Cache de matrices (evita que la UI parezca congelada)

El worktree tampoco trae `cache/` (está ignorado por git). Sin
`cache/apu_index.json`, la primera vez que se pide un APU que no está en la
canónica, `MatricesProvider` reconstruye el índice **parseando todas las
matrices `.xlsx`**, y eso bloquea la UI durante minutos. Se enlazó el cache del
repo principal:

```powershell
# Solo si se recrea el worktree:
New-Item -ItemType Junction -Path cache -Target C:\Pontem_dev\Presupuestos-excel\cache
```

Comprobar que carga rápido (no debe reconstruir):

```powershell
.\venv\Scripts\python.exe -c "import time; from src.apu_source import MatricesProvider; m=MatricesProvider(); t=time.time(); print(m.cargar_indice(), 'APUs en', round(time.time()-t,2), 's')"
# -> 9348 APUs en ~1.9 s
```

Si vuelve a tardar minutos, revisar que `cache\apu_index.json` exista y que el
meta corresponda a las matrices actuales (si las matrices cambiaron, el cache
se regenera una vez; es normal).

### Levantar la app

Doble clic en **`iniciar_streamlit.bat`** o:

```powershell
.\venv\Scripts\Activate.ps1
streamlit run app.py
```

Abre `http://localhost:8501`, sube el `.xlsx` y pulsa **Analizar y abrir workbench**.

### Correr pruebas

```powershell
python tests\run_all.py
# o solo el workbench:
python tests\test_workbench.py
```

### Git

```powershell
git status
git add -A
git commit -m "mensaje"
git push        # ya está configurado contra origin/feature/workbench-revision
```

> `master` y la carpeta principal no se tocan desde aquí. El merge a `master`
> requiere aprobación del usuario.

---

## 4. Qué sigue (fases del documento)

### Fase 2 — JSON de propuesta (contrato v1.3)

- La sesión de revisión emite un payload con **solo lo que el humano confirmó,
  corrigió o creó**.
- Incluye procedencia: quién, cuándo, en qué presupuesto.
- Dedup previo contra el canónico (avisar coincidencias altas antes de dar de
  alta un concepto nuevo).
- Ramas previstas: `feature/propuesta-json` (este repo) +
  `feature/importador-propuestas` (repo `costeo`).
- El importador de costeo corre con `--dry-run`, curaduría y `migracion_log`.

### Fase 3 — Nube de propuestas

- Los JSON aterrizan en la base `propuestas` con token de contribuidor.
- El importador de costeo consume la cola de curaduría.
- Rama prevista: `feature/nube-propuestas`.

### Pendientes menores ya registrados

- `B-12`/`B-13`: bidireccionalidad y exportador de propuestas.
- `B-14`: consumir la composición de cuadrillas de la canónica.
- Portada con retícula A:Q (`feature/portada-reticula-aq`).

---

## 5. Checklist para retomar

- [ ] Estoy en `C:\Pontem_dev\Presupuestos-excel\.worktree\feature`.
- [ ] `git status` limpio y rama `feature/workbench-revision`.
- [ ] `python tests\run_all.py` en verde.
- [ ] `streamlit run app.py` abre el workbench.
- [ ] La vista previa se genera y las 6 pestañas responden.
- [ ] Antes de merge: validar con datos reales y aprobación del usuario.

---

## 6. Referencias

- `docs/funciones_futuro.md` §7 — diseño del workbench y ciclo de enriquecimiento.
- `docs/BACKLOG.md` — `B-15` y pendientes `B-12` a `B-14`.
- `docs/especificacion-funcional.md` — hojas, columnas y fórmulas del libro.
- `README.md` — uso, estructura y comandos.
