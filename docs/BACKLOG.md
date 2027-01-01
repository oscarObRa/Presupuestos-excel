# BACKLOG — Sistema de presupuestación PONTEM

**Creado:** 2026-11-26 · **Última actualización:** 2027-01-01 (B-46 registro de precios por proyecto y prioridad en Órdenes de Cambio implementado)
**Alcance:** `C:\Pontem_dev\Presupuestos-excel` (este repo) y los requerimientos
que este repo le hace a `C:\Pontem_dev\costeo`.

Este archivo es el **registro de seguimiento**. Si algo no está en el README, en
la especificación funcional o aquí, no existe.

> **🛠️ Arreglos en curso (2026-12-03).** La prueba manual cerró y se están
> implementando los hallazgos en esta misma rama `feature/workbench-revision`,
> sin ramas hijas. Hechos: **B-16** (cola pendientes/resueltos), **B-17**
> (contadores de IA), **B-18** (aliases locales), **B-19** (ajustar el PU de
> todos), **B-21** (abrir APU desde el concepto, opción 2) y **B-22** (lenguaje
> de UI). **B-13/B-20** quedan en **borrador local**: generan y validan el JSON
> de propuesta (desde la sesión del workbench **y** desde el `.xlsx` ya editado,
> por CLI con `--exportar-propuesta`), pero el envío real sigue **bloqueado**
> por el contrato v1.3 (R-6/R-7).
>
> **📌 Implementado 2026-12-03:** **B-23** fija la coincidencia en
> **75 % confirmado / 65 % preferente / 35 % piso**, **eliminó el slider de
> calibración del frontend** y dejó el **piso de IA en 60 % fijo**.
>
> **🧪 Regla durante pruebas:** mientras el usuario esté probando la app, si
> escribe se **solo documenta aquí**; no se toca `app.py` ni `src/` y no se
> reinicia Streamlit. Cada cambio de código obliga a reiniciar la prueba desde
> cero.

---

## Estados

| Estado | Significado |
|---|---|
| `PENDIENTE` | no empezado |
| `EN CURSO` | empezado, sin cerrar |
| `HECHO` | cerrado y verificado |
| `BLOQUEADO` | depende de algo externo (otro repo, una decisión) |
| `REQUIERE COSTEO` | el trabajo es del repo `C:\Pontem_dev\costeo` |

---

## 1. Resumen

| # | Ítem | Estado | Notas |
|---|---|---|---|
| B-01 | Consumir la BD canónica y cotizar el PU oficial | `HECHO` | commit `4b34e22` (antes `d75b205`) |
| B-02 | Alinear README y mensajes con el contrato | `HECHO` | commit `e884698` |
| B-03 | Sacar `cache/apu_index.json` de git + invalidación | `HECHO` | commit `6cdbce9` |
| B-04 | Limpiar el historial del blob de 12.3 MB | `HECHO` | `git filter-repo` + force push |
| B-05 | Actualizar la documentación (spec + consumo) | `HECHO` | `docs/especificacion-funcional.md` v2.0, `docs/consumo-costos.md` |
| B-06 | Limpiar scripts obsoletos de la raíz | `HECHO` | commit `b0912da` |
| B-07 | Scripts sueltos en `tests/` con rutas absolutas | `HECHO` | commit `b0912da` |
| B-08 | `src/indexador.py`: solo lo usan scripts de prueba | `HECHO` | decisión documentada 2026-12-24: 11 scripts de `scripts/diagnostico/codigo/` lo importan; se conserva como utilidad de diagnóstico |
| B-09 | Descartes silenciosos en `src/apu_source.py` | `HECHO` | implementado 2026-12-24: contador `descartadas_sin_seccion` en `parsear_hoja`, `parsear_archivo` y `MatricesProvider.stats()` |
| B-10 | Purgar objetos no referenciados en GitHub | `PENDIENTE` | ver §5 (riesgos) |
| B-11 | Commitear el requerimiento en el repo de costeos | `HECHO` | commiteado en costeo (`5edec58`), verificado 2026-12-03 |
| B-12 | **Bidireccionalidad: devolver cambios a costeo** | `PENDIENTE` | diseño cerrado en `b0912da`; requiere R-6..R-8 (ver §3) |
| B-13 | Exportador de propuestas (`src/retorno_costeo.py`) | `HECHO` | sesión + lector del .xlsx + CLI `--exportar-propuesta` (2026-12-03); ver §3 |
| B-14 | Consumir la composición de cuadrillas de la canónica | `HECHO` | implementado 2026-12-24 en consumidor (`apu_db.cuadrilla_detalle` + `constructor.escribir_cuadrillas` con `VLOOKUP` vivo + fallback seguro); R-9 sigue en costeo para snapshot legacy |
| B-15 | **Workbench de revisión en la app (Fase 1)** | `HECHO` | rama `feature/workbench-revision`; ver §2 |
| B-16 | **Cola de revisión con progreso: lo aceptado deja de estorbar** | `HECHO` | implementado 2026-12-01; tests en verde; ver §3 |
| B-17 | **Claridad del alcance de la IA (propuestos vs pendientes vs tope 200)** | `HECHO` | implementado 2026-12-01; tests en verde; ver §3 |
| B-18 | **Aliases locales y conceptos reutilizables** | `HECHO` | `datos_locales/` opt-in; alias, LOCAL-xxxx y precios con vigencia; ver §3 |
| B-19 | **Ajustar el PU de todos los conceptos (pendientes y resueltos)** | `HECHO` | implementado 2026-12-02; tests en verde; ver §3 |
| B-20 | **Enviar APU/concepto como propuesta a la base general (costeo)** | `HECHO (borrador local)` | JSON local validado; envío real bloqueado por R-6/R-7; ver §3 |
| B-21 | **Abrir el APU desde el concepto y guardar ahí** | `HECHO` | opción 2 (botón + modal) 2026-12-03; ver §3 |
| B-22 | **Lenguaje de UI: “matcheando” → “comparando/eligiendo”** | `HECHO` | solo texto 2026-12-03; identificadores intactos; ver §3 |
| B-23 | **Regla fija de coincidencia: 75 / 65 / 35 y piso de IA 60** | `HECHO` | implementado 2026-12-03; slider de calibración eliminado; ver §3 |
| B-24 | **Procedencia de los costos de referencia (¿vienen de costeo?)** | `HECHO (verificado)` | todo el precio sale de costeo; 3 excepciones documentadas; ver §3 |
| B-25 | **Modelo vivo: la BD canónica es la única fuente (sin snapshots)** | `HECHO` | implementado 2026-12-04; `PONTEM_COSTOS_DB` de usuario; catálogo+APUs de la BD viva; ver §3 |
| B-26 | **Dimensiones como números (equivalencias m/cm/mm/pulg), no como texto** | `HECHO` | implementado 2026-12-04; `src/especificacion.py`; dimensión distinta no confirma; ver §3 |
| B-27 | **Nomenclatura de proyecto (`ZA.01`, `V-01`) como etiqueta, no como contenido** | `HECHO` | implementado 2026-12-24; `especificacion.py` + `matcher.py` + alias por spec; tests en verde; ver §3 |
| B-28 | **[P0] Doble cobro de Indirectos/Utilidad y Financiamiento ignorado** | `HECHO` | implementado 2026-12-24; APU integra CD+Ind+Fin+Util; Presupuesto suma+IVA; ver §3 |
| B-29 | **[P0] Excluir `Revision`/`Explosion` del PDF y agregar `CoInitialize` COM** | `HECHO` | implementado 2026-12-24; `pdf_export.py` + `validador.py`; tests en verde; ver §3 |
| B-30 | **[P0] Reparar `Portada`: claves de `proyecto`, hardcodes ICEL y cláusula IVA** | `HECHO` | implementado 2026-12-24; datos reales + `VisualDNA` + cláusula 2.3; ver §3 |
| B-31 | **[P0] Reparar `generar_plantilla.py` (`IndentationError` + fórmula circular)** | `HECHO` | implementado 2026-12-24; 10 cols `A:J` alineadas + añadido a `ci.yml`; ver §3 |
| B-32 | **[P0] Colisiones por `id_entrada` duplicado en constructor, workbench y LLM** | `HECHO` | implementado 2026-12-24; tokens únicos en todo el pipeline + tests; ver §3 |
| B-33 | **[P0] Endurecer `src/llm.py`: guardrails, prompts, precios, reintentos y secretos** | `HECHO` | implementado 2026-12-24; bloqueo dimensiones, sin precios, 429/5xx, reasoner, progreso; ver §3 |
| B-34 | **[P1] Estabilizar y acelerar `app.py` (caché, diálogos y temporales)** | `HECHO` | implementado 2026-12-24; caché Apu, `dialogo_apu` sin global, editor base, `finally`; ver §3 |
| B-35 | **[P1] Endurecer `apu_headless_client.py` (`venv` de `PU_LAB` + `--request-file`)** | `HECHO` | implementado 2026-12-24; autodetección `venv` + `--request-file` seguro; tests en verde; ver §3 |
| B-36 | **[P1] SQLite thread-safety y orden BD viva en `src/apu_db.py`** | `HECHO` | implementado 2026-12-24; conexiones por consulta (`closing`) + BD viva prioritaria; ver §3 |
| B-37 | **[P1] Corregir bugs de `src/matcher.py` (alcance en stopwords, `SACO`, unidad)** | `HECHO` | implementado 2026-12-24; alcance preservado, `SACO`/`SACOS`, filtro unidad; tests en verde; ver §3 |
| B-38 | **[P1] Sanitizar inyección de fórmulas Excel en textos libres** | `HECHO` | implementado 2026-12-24; `sanitizar_texto_excel` en `estilos.py`/`constructor.py`; tests en verde; ver §3 |
| B-39 | **[P1] Alinear README/CLI/CI y crear `.env.example` + `AGENTS.md`** | `HECHO` | implementado 2026-12-24; `.env.example`, `AGENTS.md`, `README.md`, `presupuestar.py`, `ci.yml`; ver §3 |
| B-40 | **[P2] Desacoplar `app.py` a capa de servicios antes de migrar a PySide6** | `HECHO` | implementado 2026-12-24; `src/sesion_service.py` + `test_sesion_service.py` + `app.py` delgado; ver §3 |
| B-41 | **[Fase 2] Cliente staging SQL (`costos_staging.db`) en Presupuestos** | `HECHO` | implementado 2026-12-24; `src/staging_client.py`, `promover_staging` en `apu_headless_client.py`, `sesion_service`, botón en `app.py`, `test_staging_client.py`; falta `promover-staging` en `PU_LAB` e importador en `costeo` |
| B-42 | **[Calidad] Suite E2E autocontenida del flujo completo** | `HECHO` | implementado 2026-12-24; `tests/test_e2e_presupuesto.py` registrado en `tests/run_all.py` |
| B-43 | **[Diseño] Alinear `Portada` a retícula 17 cols `A:Q` (`docs/ADN_ICEL.md`)** | `HECHO` | implementado 2026-12-24; `constructor.escribir_portada`, `validador.py`, `PLAN_WORKBENCH.md` retirado |
| B-44 | **[Fase 4] Cliente de escritorio PySide6 completo sobre `sesion_service.py`** | `HECHO` | implementado 2026-12-24; `desktop_app.py`, `src/ui_qt/` (flujo guiado en 5 pasos sin botones repetidos, sesiones `.pontem.json` + recientes, arrastrar y soltar, diálogos APU B-21, Catálogo/Aliases B-18, Locales y Apu `PU_LAB` + staging), `tests/test_ui_qt.py` y `tests/test_ui_qt_pytest.py` (`pytest-qt`) |
| B-45 | **[PySide6 · Pruebas] Proyectos recientes (doble clic real + borrar) y re-ejecutar IA al abrir** | `HECHO` | implementado 2026-12-26; doble clic usando `QListWidgetItem`, botones `Quitar reciente`/`Limpiar recientes`, botón destacado `Crear / editar PU con Apu` en 2 filas sin recorte y panel persistente de verificación/re-verificación en `ApuLabDialog` |
| B-46 | **[Órdenes de Cambio] Registro de precios por proyecto (`proyectos_precios.db`) y clave canónica en `APU_*`** | `HECHO` | implementado 2027-01-01; `src/proyectos_precios.py`, clave canónica en `APU_*!C2:D2`, prioridad en `workbench`/`sesion_service`/PySide6 y `tests/test_proyectos_precios.py` |

---

## 2. Hecho (contexto para no perderlo)

### B-01 · Consumo canónico y PU oficial — `HECHO`

El consumidor se ató al artefacto publicado (`dist/contrato_costos/<versión>/`):

- `src/apu_db.py` reescrito: BD canónica **read-only** (`?mode=ro`), solo vistas
  públicas (`v_concepto_pu`, `v_apu_resumen`, `v_apu_linea_costo`). **Cero
  lecturas de `costos.db`**.
- El PU cotizado es `v_concepto_pu.precio_unitario` (prioridad del modelo:
  publicado > APU > manual). Antes el libro cotizaba el PU recalculado por la
  hoja APU, que difería del oficial en **803 de 838** conceptos con APU.
- Modo alterno `--cotizar-apu` (CLI) / casilla en la app: cotiza el PU
  recalculado, para que editar `Insumos` mueva el total.
- Trazabilidad visible: Revisión con `PU oficial`, `PU APU`, `Dif. %`,
  `Origen precio`, `Fuente desglose`; hoja APU con `PU OFICIAL (CATALOGO)`.
- Validador: check **9/9** (el PU cotizado debe coincidir con el oficial; si
  difiere, advertencia con impacto en dinero).

**Impacto medido:** con el PU oficial, `10401-172` cotiza $52.97 en vez de
$791.58; `10502-081`, $100.33 en vez de $49,812.

### B-02 · README y mensajes — `HECHO`

`README.md`, `src/indexador.py`, `src/constructor.py` y el mensaje de arranque
de la CLI ya no mencionan `costos.db` ni `APU_<clave>`; el flujo documentado
son los 8 pasos reales.

### B-03 · Cache local con invalidación — `HECHO`

`cache/apu_index.json` (12.3 MB, derivado de `G:\Mi unidad\Costos\PU2026\`)
salió del control de versiones. `src/apu_source.py` lo invalida con una huella
= hash sha1 de (ruta, mtime, tamaño) de cada Excel, guardada en
`cache/apu_index.meta.json`.

Se descartó el criterio "mtime máximo": la prueba mostró que editar una matriz
que **no** sea la más reciente no lo detectaba y dejaba el cache vencido en
silencio.

Medido: 231 s la primera vez (contenido idéntico al que estaba versionado),
~1 s después, regenera al tocar cualquier matriz.

### B-04 · Limpieza del historial — `HECHO`

`git filter-repo --path cache/apu_index.json --invert-paths --force` +
force push con `--force-with-lease`. `.git` pasó de 3.8 MB a 2.8 MB; el blob ya
no existe en ninguna rama. Respaldo previo en
`C:\Users\Oscar Obregon\AppData\Local\Temp\opencode\presupuestos-excel-respaldo-pre-filter.bundle`.

**Los SHAs cambiaron** (reescritura de historia): `d75b205` → `4b34e22`,
`41af682` → `e884698`, `fc77808` → `6cdbce9`.

### B-05 · Documentación — `HECHO`

- `docs/especificacion-funcional.md` → v2.0, reescrita contra el sistema real
  (hojas, columnas, fórmulas, PU oficial vs APU, IDs locales, 9 validaciones).
- `docs/consumo-costos.md` → reescrito contra el contrato v1.2 (5 niveles; se
  quitan los niveles que el contrato prohíbe). Todos los ejemplos de API se
  **ejecutaron y verificaron**.
- `README.md` → contrato canónico, qué PU se cotiza, el cache local.

### B-15 · Workbench de revisión en la app (Fase 1) — `HECHO`

Rama `feature/workbench-revision`. El Excel/PDF deja de ser el escritorio de
trabajo y pasa a ser la **salida final**; la revisión ocurre en la UI.

- `src/workbench.py`: modelo de correcciones por token estable (`id`, `id#2`…),
  aplicación sobre copia (nunca muta el matcher), PU manual, overrides de líneas
  de APU, tablas de Revisión/Presupuesto/Desglose, cálculo espejo de las
  fórmulas del libro, vista previa y firma de sesión.
- `src/constructor.py`: parámetro `apu_overrides`, estado `manual`, `pu_manual`
  con máxima prioridad y propagación del costo corregido a `Insumos`.
- `app.py`: flujo en dos fases (carga → workbench) con pestañas Revisión,
  Presupuesto, APU, Hojas del libro, Validación y Exportar. La vista previa
  construye el `.xlsx` real en un directorio temporal y muestra sus hojas.
- `tests/test_workbench.py`: 8 grupos de prueba, incluido el libro de vista
  previa y la llegada del PU manual / costo corregido al Excel.

---

## 3. Pendiente en este repo

### B-06 · Limpieza de scripts obsoletos — `HECHO`

| Archivo | Qué era | Qué se hizo |
|---|---|---|
| `fix_insumos.py` | parche one-off que reescribía `src/constructor.py` con `str.replace`; ya aplicado | `git rm` |
| `fix_insumos_v2.py` | ídem, segunda versión | `git rm` |
| `test_run.py` | prueba manual de la CLI con stdin simulado; superseded por `tests/run_all.py` | `git rm` |
| `test_match.py` | script de depuración del matcheo (untracked) | borrado |
| `test_match2.py` | ídem (untracked) | borrado |
| `test_match3.py` | ídem (untracked) | borrado |

Verificado antes de borrar: `tests/run_all.py` solo corre 3 suites y ningún
módulo de `src/` ni el workflow de CI importaban estos archivos.

### B-07 · Scripts sueltos en `tests/` — `HECHO`

`tests/` tenía **68 archivos versionados**; la suite real son 5
(`run_all.py`, `fixtures.py` y las 3 suites). El resto se movió:

| Destino | Qué |
|---|---|
| `scripts/diagnostico/codigo/` | 29 scripts de inspección y depuración |
| `scripts/diagnostico/datos/` | 10 catálogos y entradas de ejemplo |
| `scripts/diagnostico/salidas/` | 22 salidas generadas (PDF, PNG, `.xlsx`, logs) — **ignorada por git** |

Los scripts que importan `src.*` recibieron un bootstrap
(`sys.path.insert(0, str(Path(__file__).resolve().parents[3]))`) y sus rutas
relativas se actualizaron de `tests/...` a `scripts/diagnostico/...`.

**Advertencia documentada en `scripts/diagnostico/README.md`:** estos scripts
**pueden estar desactualizados** (usan rutas absolutas a `G:\`, `H:\` y a la
API anterior). Por ejemplo `test_paso3.py` pide una clave `formato` que
`validar_entrada()` no devuelve: bug **preexistente**, no causado por el
movimiento. No son un contrato.

Se añadieron `tests/README.md` y `scripts/diagnostico/README.md`.

### B-08 · `src/indexador.py` — `HECHO`

Se auditó su uso en el repo (2026-12-24): **11 scripts** en
`scripts/diagnostico/codigo/` importan `from src.indexador import ...`. Se
conserva `src/indexador.py` en su ruta actual con su docstring de utilidad de
diagnóstico para no romper herramientas existentes; el flujo de producción usa
`src/costeo_client.py`.

### B-09 · Descartes silenciosos en `src/apu_source.py` — `HECHO`

Instrumentado (2026-12-24): `parsear_hoja`, `parsear_archivo` y
`MatricesProvider.stats()` ahora registran el contador `descartadas_sin_seccion`
para hacer visibles las filas ignoradas por falta de encabezado de sección.

### B-12 · Bidireccionalidad: devolver cambios al repo de costeos — `PENDIENTE`

**Pedido del usuario (2026-11-26):** el consumo no puede ser de una sola vía. Si
durante la presupuestación aparece algo nuevo (un precio, un concepto, una
cuadrilla, un rendimiento), debe poder copiarse de regreso a
`C:\Pontem_dev\costeo`.

**Estado:** diseño cerrado y documentado el 2026-11-26 (commit `b0912da`).
La implementación depende del contrato v1.3 y del importador en costeo
(R-6, R-7, R-8).

#### Decisión de diseño: el consumidor NO escribe en la BD canónica

Dos razones, ambas verificables:

- La BD canónica es **regenerable**: `actualizar_catalogo.py --con-migracion`
  la reconstruye desde cero y **borra los cambios manuales**
  (`C:\Pontem_dev\costeo\costos_unitarios\herramientas\actualizar_catalogo.py:84-91`).
- El contrato vigente lo prohíbe textualmente: *"❌ Escribir en la BD canónica"*
  (`C:\Pontem_dev\costeo\docs\CONTRATO_CONSULTA_COSTOS_SQL.md:250`).

#### Patrón elegido: artefacto de propuesta (JSON) + importador en costeo

Es el mismo patrón que ya funciona en sentido contrario:
`C:\Pontem_dev\costeo\costos_unitarios\herramientas\importar_catalogo_externo.py`
importa un JSON de catálogo externo, hace UPSERT por clave en `conceptos` y
deja rastro en `migracion_log`. El consumidor produciría ese JSON; **costeo lo
aplicaría**. Así el retorno es explícito, auditable, reversible y no depende de
que el consumidor tenga acceso de escritura a la BD.

#### Qué se devuelve (payload), por prioridad

| Sección | Qué | Dónde vive hoy en el libro | Tabla destino en la canónica |
|---|---|---|---|
| `conceptos[]` | conceptos nuevos o con PU corregido | hoja `Presupuesto` (filas `sin_match`) y hoja `Revisión` | `conceptos.precio_unitario_manual` |
| `insumos[]` | costo unitario corregido de un material o equipo | hoja `Insumos` col E (valor editable) + col I (clave global) | `insumo_precios` (con `fecha_vigencia_desde`) |
| `cuadrillas[]` | `$ / Jornal` y composición por categoría | hoja `Cuadrillas` col I (editable) | `cuadrilla_integrantes` + `categorias_mo.salario_base_diario` |
| `hallazgos[]` | divergencias y faltantes, sin cambiar precios | hoja `Revisión` (Dif. %, Origen precio, Fuente desglose) + vistas de diagnóstico | ninguno: es informational |

**No se devuelve:** cantidades de obra (son del proyecto, no del catálogo), ni
el libro completo, ni APUs corregidos (ver trampa 2).

#### Detección de qué cambió el usuario (detalle de diseño)

El libro **no guarda el costo original**: materiales, equipos y herramientas se
escriben como valor editable en `Insumos` col E (`src/constructor.py:448-451`),
y las cuadrillas como fórmula `VLOOKUP` a `Cuadrillas!I`
(`src/constructor.py:443-447`). Por eso el exportador debe **re-leer el `.xlsx`
ya editado** y comparar contra la canónica (usando la clave global de la col
I) o contra el índice de matrices cuando `fuente="matrices"`. El retorno es un
paso **posterior** a la edición del libro, no parte de la construcción.

#### Trampas ya detectadas

1. **El PU devuelto no mandaría.** Con la prioridad `publicado > APU > manual`
   (`C:\Pontem_dev\costeo\sql\README.md:334-335`), un PU manual devuelto solo
   aplica a conceptos **sin APU**. Para los 838 con APU hay que limpiar
   `precio_unitario_publicado` (congelado) o registrar un override: es una
   decisión de costeo (R-8). Contexto: hoy **806 de 838** conceptos con APU
   tienen un PU publicado que difiere >1 % del calculado por su APU.
2. **No hay importador de APU.** `importar_catalogo_externo.py` solo importa
   conceptos con precio manual, sin desglose. Devolver un APU corregido exige
   un importador nuevo: fuera del alcance de la primera versión.
3. **La composición de cuadrillas ya existe en la BD viva** (363 filas en
   `cuadrilla_integrantes`, 33 en `categorias_mo`) pero **no está publicada** y
   este repo no la consulta: solo usa la tasa consolidada de la línea de APU.
   Publicarla es R-9; consumirla es B-14.

#### Orden de implementación (propuesta)

1. **R-6** (importador en costeo) + **R-7** (contrato v1.3 con el formato del
   payload): sin contrato no hay retorno confiable.
2. **B-13** (exportador en este repo) + test.
3. **R-8** (política de prioridad) antes de que se devuelva el primer PU.
4. **R-9** (publicar 1.3.0 con cuadrillas y consumos) y **B-14**.

### B-13 · Exportador de propuestas (`src/retorno_costeo.py`) — `HECHO`

**Implementado 2026-12-03 (borrador desde la sesión + lector del .xlsx).**
`src/retorno_costeo.py` arma, valida y escribe un JSON de propuesta **local**:

- `construir_propuesta(resultados, tokens, correcciones, apus, proyecto)`:
  genera `meta` (formato, versión, estado `borrador`, contrato destino v1.3,
  fecha, origen, proyecto, presupuesto) + secciones `conceptos[]`, `insumos[]`,
  `cuadrillas[]` y `hallazgos[]`.
- `validar_propuesta(payload)`: valida tipos, claves, descripción, unidad y
  montos no negativos.
- `exportar_propuesta(payload, carpeta=None, ruta_destino=None)`: escribe en
  `datos_locales/propuestas/` de forma atómica e **idempotente** (hash sin la
  fecha; no duplica el mismo borrador), o en la ruta exacta que se le pida.
- `resumen_propuesta(payload)`: conteos para la UI.
- **`leer_propuesta_desde_xlsx(ruta_xlsx, ...)`** (nuevo): re-lee el
  presupuesto `.xlsx` **ya editado** y arma el payload desde las hojas
  `Revision`, `Insumos`, `Cuadrillas` y las hojas de APU de cada concepto
  (detectadas por contenido, no por nombre). Devuelve `conceptos[]` con su
  desglose, `insumos[]` con el costo editable, `cuadrillas[]` con el $/Jornal y
  `hallazgos[]` (sin coincidencia, “desglosar APU = S”, sugerencia de IA).
- **CLI**: `python presupuestar.py --exportar-propuesta salida.json
  [--proyecto NOMBRE] presupuesto.xlsx`. Es un **modo aparte** que no genera
  presupuesto; el uso normal `presupuestar.py archivo.xlsx` sigue igual.
- App: botón **“Generar borrador de propuesta”** en Exportar y **“Proponer este
  concepto”** en el modal del APU. El botón **“Enviar a costeo”** queda
  **deshabilitado** hasta que exista el contrato v1.3 (R-6/R-7).
- Tests: `tests/test_retorno_costeo.py` (payload, idempotencia, validación, que
  un payload inválido no crea archivos, y **lectura desde un .xlsx construido en
  la prueba**: concepto CAT-002 con desglose, insumos MAT-001/MAT-002 y
  cuadrilla 1A1P).

Limitaciones conocidas (documentadas a propósito):

- El libro **no guarda el valor anterior del catálogo**, así que en la lectura
  desde `.xlsx` los campos `*_actual` quedan en `None`: la propuesta dice “esto
  es lo que dejé en mi revisión”, y costeo lo contrasta con su catálogo.
- Los importes y PU que en el libro son **fórmulas** solo tienen valor si
  Excel/LibreOffice recalculó y guardó el archivo; si no, se usan los valores
  literales (Insumos, Cuadrillas y la trazabilidad de precio de `Revision`).

### B-14 · Consumir la composición de cuadrillas de la canónica — `HECHO`

Implementado (2026-12-24): `src/apu_db.py` agrega `cuadrilla_detalle(clave)`
(solo lectura sobre `v_cuadrilla_detalle`, caché en memoria, retorno vacío
seguro si la vista no existe) y `src/constructor.py::escribir_cuadrillas`
escribe `Cant. 1..3`, `Categoría 1..3` y fórmula `VLOOKUP` viva contra
`Calculo_categoria!A5:A50` cuando todas las categorías existen en la plantilla;
en caso contrario cae con seguridad a la tasa consolidada `$/Jornal` anotando
la composición parcial en notas. Verificado con `test_composicion_real_cuadrillas_b14`
y `test_e2e_presupuesto.py`. **R-9** sigue abierto en `costeo` únicamente para
quien consuma snapshots legacy.

### B-16 · Cola de revisión con progreso: lo aceptado deja de estorbar — `HECHO`

**Hallazgo de la prueba manual (2026-12-01).** Al aceptar un candidato, marcar
confiable o capturar un PU, la fila sigue apareciendo en la misma lista. La
sensación es que “nunca termina uno”, aunque el trabajo sí se esté guardando.

Requisitos:

- Filtro por defecto **Pendientes** = conceptos que aún requieren decisión
  (`dudoso`, `sin_match`; opcionalmente `manual` sin precio).
- Al aceptar/confirmar/capturar, la fila **sale de Pendientes** de inmediato y
  pasa a **Resueltos** (visible con un filtro/segmento aparte).
- Contadores visibles y consistentes: `pendientes`, `resueltos`,
  `sin precio`, `total`. Deben actualizarse al aceptar, sin recargar la sesión.
- La corrección no se pierde al desaparecer de la lista: sigue en
  `session_state["correcciones"]` y se puede reabrir para editarla o deshacerla.
- Acción **Deshacer** (o “volver a pendientes”) por si se aceptó por error.
- Si un concepto ya resuelto cambia por una corrección posterior (p. ej. se le
  quita la clave), vuelve a Pendientes.

Criterio de aceptación: aceptar 10 conceptos seguidos reduce el contador de
pendientes en 10 y la lista ya no los muestra; el filtro Resueltos los conserva.

**Implementado (2026-12-01).** En `src/workbench.py`: `ESTADOS_PENDIENTES`,
`ESTADOS_RESUELTOS`, `es_pendiente()` y `estado_grupo()`; `resumen_estados()`
ahora devuelve `pendientes` y `resueltos`. En `app.py` (pestaña Revisión):
métricas `Pendientes / Resueltos / Total / Sin precio ($0)`, segmento
`⏳ Pendientes · ✅ Resueltos · 📋 Todos` (por defecto Pendientes), y botón
`⏳ Volver a pendientes` en el detalle. El editor usa una clave estable por
segmento + huella de filas para no mezclar ediciones cuando cambia la lista.
Tests: `test_cola_revision` en `tests/test_workbench.py`; suite completa en
verde.

### B-17 · Claridad del alcance de la IA: propuestos vs pendientes vs tope 200 — `HECHO`

**Hallazgo de la prueba manual (2026-12-01).** No queda claro si la IA está
proponiendo los 200 conceptos o solo los que realmente considera cambiar; la
lista parece no terminar.

Comportamiento actual (verificado en `src/llm.py`):

- La IA solo recibe conceptos en estado `dudoso` o `sin_match`; nunca los ya
  confirmados.
- `max_items` (default **200**) es un **tope por corrida**, no el total del
  presupuesto. `lote` (default 8) es el tamaño de cada llamada.
- Cada sugerencia puede aplicarse (`confirmado_ia`) o quedar solo como
  propuesta visible en Revisión, según `confianza_minima` (default 0.85; **B-23**
  lo fija en **0.60 no configurable**, ver §3).

Requisitos de UI:

- Mostrar el universo explícito: `total` → `pendientes` → `enviados a IA` →
  `sugerencias recibidas` → `aplicadas` → `quedan pendientes`.
- Decir claramente si se alcanzó el tope de 200 y cuántos pendientes quedaron
  fuera de esa corrida.
- Progreso por lote durante la llamada (no solo “Consultando IA…”), con opción
  de cancelar o continuar después.
- Distinguir en la tabla: **propuesto por IA** vs **aplicado** vs **pendiente**.
- No mezclar “200 propuestos” con “200 pendientes”: son cosas distintas.

Criterio de aceptación: al terminar una corrida, la UI responde sin ambigüedad
“la IA revisó X de Y pendientes, aplicó Z, quedan W”, y W excluye lo ya resuelto.

**Implementado (2026-12-01).** `ClienteLLM.resolver(..., stats=dict)` llena
`pendientes`, `enviados`, `sin_enviar`, `tope`, `tope_alcanzado`,
`omitidos_sin_candidatos` y `sugerencias` (retrocompatible). `app.py` persiste
esos contadores en `session_state["ia_stats"]` y los muestra en el workbench con
un expander: `Pendientes → Enviados a IA → Sugerencias → Aplicadas → Quedan`,
con aviso si se alcanzó el tope y aviso de pendientes sin candidatos. En la tabla
de Revisión, lo **propuesto** por IA sin aplicar se distingue de lo **aplicado**
(`confirmado_ia`). Tests: `test_ia_stats`; suite completa en verde.

### B-18 · Aliases locales y conceptos reutilizables — `HECHO`

**Implementado 2026-12-03.** Aprendizaje **local y opt-in** en
`datos_locales/` (ignorado por git). Nada se escribe al catálogo canónico de
`C:\Pontem_dev\costeo`.

Qué quedó:

1. **Alias texto+unidad → clave.** En **Revisión → Guardar este texto como
   alias local** se elige la clave destino (catálogo o `LOCAL-xxxx`) y un
   motivo. El `Matcher` consulta el alias **antes** de exacto/fuzzy/IA y
   devuelve `metodo="alias"` con score 100. La llave es
   `normalizar(texto) + "||" + normalizar_unidad(unidad)`: el mismo texto en KG
   y TON no comparte alias.
2. **Conceptos locales `LOCAL-xxxx`.** “Capturar como concepto manual” ahora
   crea/actualiza un concepto local persistente (descripción, unidad, PU,
   desglose) y un alias implícito texto+unidad → `LOCAL-xxxx`. En próximas
   comparaciones se reutiliza sin volver a capturarlo.
3. **Precios locales con vigencia.** Desde el modal **Abrir APU** se puede
   “Recordar este PU para la clave en próximos presupuestos”, con `desde`,
   `hasta` y motivo. Al comparar, los precios vigentes se aplican como
   `pu_manual` de sesión; el catálogo se muestra aparte.
4. **Gestión local.** Expander **Aprendizaje local** en Revisión: lista y
   permite borrar aliases, conceptos locales y precios locales.

Archivos: `src/local_data.py` (almacenes atómicos y tolerantes a archivos
corruptos), `src/matcher.py` (`aliases`/`locales`, `metodo="alias"` y conteo en
`stats_matcheo`), `app.py` (UI), `presupuestar.py` (CLI usa los mismos
almacenes). Tests: `tests/test_local_data.py` (normalización por unidad,
persistencia, vigencia, alias aplicado, alias obsoleto ignorado, concepto
local reutilizado). Suite completa en verde.

Reglas de diseño respetadas:

- Llave = texto normalizado + unidad (nunca `id_entrada`).
- Sin escritura automática: el alias/precio se guarda solo si el usuario lo
  pide explícitamente.
- Procedencia: texto, unidad, clave, origen, fecha, presupuesto y proyecto.
- Revalidación: si el alias apunta a una clave que ya no existe, se ignora y
  se avisa; no se aplica a ciegas.
- Un alias **tampoco puede cambiar la unidad**: si la clave destino está en otra
  unidad (p.ej. alias de KG hacia una clave en TON), se ignora y se avisa para
  no reintroducir el error de precios entre unidades.
- El alias local es un borrador local; su envío a costeo será **B-20**.

**Decisión de sesión (2026-12-01):** va en **esta misma rama**
(`feature/workbench-revision`), sin ramas hijas.

### B-19 · Ajustar el PU de todos los conceptos (pendientes y resueltos) — `HECHO`

**Precisión del usuario (2026-12-02).** No es solo “los resueltos”: quiere poder
**ajustar el PU de cualquier concepto**, esté pendiente o ya confirmado, en un
solo lugar.

Lo que **sí** se podía antes (verificado en el código):

- Pestaña **Revisión**: columnas `PU catálogo`, `PU manual` y `PU efectivo`; se
  podía editar `PU manual` fila por fila, pero mezclado con la cola de
  pendientes.
- Pestaña **APU**: desglose editable por concepto.

Lo que **faltaba**:

- Una vista única para **ajustar el PU de todos** sin depender del segmento
  Pendientes/Resueltos.
- Distinguir claramente **PU catálogo** (oficial, solo lectura) de **PU local**
  (ajuste de sesión).
- Volver al precio de catálogo borrando el ajuste.

Requisitos (implementados):

- En **Presupuesto**, sección **“💲 Ajustar PU de todos los conceptos”**: tabla
  con `id`, `concepto`, `unidad`, `clave`, `PU catálogo`, **`PU local`
  (editable)** y `PU efectivo` para **todos** los conceptos.
- Editar `PU local` guarda `pu_manual` en `correcciones` **sin cambiar el estado
  del match** (`fusionar_pu` solo toca el PU).
- Vaciar `PU local` restaura el PU de catálogo/APU.
- El catálogo oficial **no** se modifica; es ajuste de sesión (B-20 lo convierte
  en propuesta).
- El ajuste se refleja en la vista previa y en los totales.

Criterio de aceptación: se ajusta el PU de un concepto pendiente y de uno
resuelto desde la misma vista, ambos cambian en Presupuesto/Vista previa, y el
catálogo queda intacto.

### B-20 · Enviar APU/concepto como propuesta a la base general (costeo) — `HECHO (borrador local)`

**Implementado 2026-12-03 como borrador local.** Acción **“Proponer este
concepto”** en el modal del APU y **“Generar borrador de propuesta”** en
Exportar. Se apoya en **B-13** (`src/retorno_costeo.py`): arma, valida, resume y
exporta el JSON a `datos_locales/propuestas/`; **nunca** escribe en
`C:\Pontem_dev\costeo`.

Cubre:

- Concepto existente con **PU corregido** → `tipo="actualizacion_precio"`.
- Concepto con **APU/desglose corregido** → `tipo="actualizacion_apu"` con su
  `desglose[]`.
- Concepto **nuevo/local** (`LOCAL-xxxx`, B-18) → `tipo="alta"` con descripción,
  unidad, PU y desglose.
- Insumos con costo corregido y cuadrillas con jornal corregido.
- Hallazgos informativos (avisos y conceptos sin coincidencia).
- Procedencia en `meta` y en cada registro; estados `borrador` → `exportada`
  (el archivo local es el borrador exportado); **nunca** “publicada” desde este
  repo.
- Idempotencia por hash: el mismo contenido no duplica archivos.

**Envío real deshabilitado:** el botón **“Enviar a costeo”** se muestra
deshabilitado con el mensaje de que falta el contrato v1.3. Sin **R-6**
(importador en costeo) y **R-7** (formato del payload publicado y CLI del
importador) no se puede cumplir el criterio “costeo lo puede importar”; por eso
el alcance entregado es el borrador local validado, no el envío.

### B-21 · Abrir el APU desde el concepto y guardar ahí — `HECHO` (opción 2)

**Implementado 2026-12-03 (opción 2).** En **Revisión**, al elegir un concepto
en “Concepto para revisar” aparece el botón **“🧾 Abrir APU de este concepto”**.
Abre un `st.dialog` (modal ancho) con:

- Encabezado: id, concepto, clave, estado, unidad y cantidad.
- Métricas: **PU catálogo**, **PU efectivo** e **importe**.
- **Desglose del APU editable** (insumos, cantidades, costo unitario) reutilizando
  `tabla_desglose`; el importe se recalcula en la vista.
- **Ajuste de PU local** opt-in (checkbox) con número, separado del catálogo.
- **💾 Guardar** escribe `lineas` y/o `pu_manual` en `session_state["correcciones"]`
  y refresca Presupuesto/Vista previa; **Cerrar** sale sin guardar.

El **doble clic real** sigue sin implementarse: Streamlit 1.67 no expone
`dblclick` en tablas; requeriría un componente propio con `st.components.v2`.
La opción 2 (selección + botón) es la implementación nativa acordada.

**Preferencia de UX del usuario (2026-12-01).** En vez de ir a la pestaña APU y
buscar el concepto en un `selectbox`, quiere **abrir el APU del concepto** desde
la revisión y guardar ahí mismo. Se cumple con el botón + modal.

Flujo deseado:

1. Doble clic (o clic de selección + “Abrir”) sobre una fila de Revisión.
2. Se abre un panel del concepto (modal o detalle inline) con:
   - Encabezado: clave, descripción, unidad, cantidad, **PU catálogo vs PU
     efectivo** y estado.
   - **Desglose del APU editable** (insumos/cantidades/costos) si existe.
   - Campos de ajuste: **PU manual**, **Descripción**, **Estado**.
   - Botones: **Guardar cambios** (local), **Proponer a la base general**
     (B-20; deshabilitado si falta B-13/R-6/R-7) y **Cerrar/Volver**.
3. **Guardar** escribe la corrección de sesión (`session_state["correcciones"]`)
   y refresca Presupuesto/Vista previa. **No** toca el catálogo ni el canónico.

Realidad técnica (Streamlit **1.67.0** instalado):

- `st.data_editor` **no expone un evento de doble clic**. Sí hay **selección de
  fila** (`on_select="rerun"` + `selection_mode="single-row"`), que es de **un
  clic**.
- Opción recomendada y de bajo riesgo: **selección de fila + botón “Abrir APU”**
  (o una columna de botón por fila). Cumple el objetivo sin componentes extra.
- **Doble clic real**: requiere un componente propio con `st.components.v2` que
  capture `dblclick` y devuelva el `id`/token de la fila; es factible, pero suma
  mantenimiento y hay que cuidar el rerun. Se puede dejar como mejora opcional
  después de la opción de selección.

Criterio de aceptación: abrir un concepto (doble clic, o selección + “Abrir”)
muestra su APU editable; **Guardar** refleja el cambio en Presupuesto/Vista
previa y deja la fila como resuelta; nada se escribe al canónico.

### B-22 · Lenguaje de UI: “matcheando” → “comparando/eligiendo” — `HECHO`

**Implementado 2026-12-03.** “Matcheando” no existe en español. Se cambiaron
los textos **visibles** por español natural; los identificadores internos
quedaron intactos:

| Archivo | Antes | Ahora |
|---|---|---|
| `app.py` | `Matcheando conceptos...` | `Comparando conceptos...` |
| `app.py` | botón `🔄 Re-matchear` | `🔄 Volver a comparar` |
| `app.py` | spinner `Re-matcheando...` | `Volviendo a comparar...` |
| `app.py` | error `No se pudo re-matchear` | `No se pudo volver a comparar` |
| `app.py` | `Sin match` / `sin match` (texto) | `Sin coincidencia` / `sin coincidencia` |
| `app.py` | help “marcar un match” | “marcar una coincidencia” |
| `presupuestar.py` | `Matcheando...`, `matcheo`, `sin match` (texto) | `Comparando...`, `comparación`, `sin coincidencia` |
| `src/constructor.py` | “REVISIÓN DE MATCHEO” / “resultados del matcheo” | “REVISIÓN DE COMPARACIÓN” / “resultados de la comparación” |
| `README.md` | “matchea” / “Resultado del matcheo” | “compara” / “Resultado de la comparación” |
| `docs/especificacion-funcional.md` | “MATCHEO” / “Matcheando” | “COMPARACIÓN” / “Comparando” |

Reglas (se conservaron):

- **No se renombraron identificadores internos**: `Matcher`, `matcher`,
  `resultados_matcheo`, `stats_matcheo`, ni los valores de estado
  `sin_match` / `metodo="sin_match"`. Solo cambió el **texto visible**;
  renombrar el estado rompería tests y correcciones guardadas.
- Se revisaron también `README.md`, `docs/especificacion-funcional.md` y los
  `help=` de los widgets.

### B-23 · Regla fija de coincidencia: 75 / 65 / 35 y piso de IA 60 — `HECHO`

**Implementado 2026-12-03.** La regla quedó **fija** y el control de calibración
**desapareció del frontend**.

Qué se cambió:

| Archivo | Cambio |
|---|---|
| `src/matcher.py` | Constantes `UMBRAL_CONFIRMADO = 75`, `UMBRAL_PREFERENTE = 65`, `PISO_BUSQUEDA = 35`; `Matcher` usa 75/35 por defecto (los tests pueden pasarlos explícitos). |
| `src/llm.py` | Constantes `CONFIANZA_OBJETIVO_IA = 0.75` y `CONFIANZA_MIN_IA = 0.60` (fijas). `cargar_config_llm` **ignora** cualquier `confianza_minima` del config. `aplicar_sugerencias`: ≥75 % → `confirmado_ia`; 60–75 % → se aplica pero queda `dudoso`; <60 % → se descarta. |
| `app.py` | **Se quitó el slider “Umbral de match”**; en su lugar una leyenda fija “≥75 % confirmado · 65–75 % preferente · 35 % piso · IA mín. 60 %”. `_matcher_con_locales()` ya no recibe `umbral`; el `help` de “Volver a comparar” dice “regla fija”. |
| `presupuestar.py` | Se quitó el prompt “Umbral (0-100)”; se imprime la regla fija. La IA usa `CONFIANZA_MIN_IA`. |
| `config.yaml` | Se eliminó `matcher.umbral_fuzzy` (55). Ya no hay perilla de umbral. |
| `README.md`, `docs/especificacion-funcional.md` | Descripción de estados y política de IA con 75/65/35 y piso 60. |
| `tests/test_matcher.py` | Prueba de la **política fija** (75/65/35 y 0.60/0.75) y del default del `Matcher`. |
| `tests/test_workbench.py` | Prueba de la IA: 0.80 → `confirmado_ia`, 0.65 → aplica y queda `dudoso`, 0.59 → se descarta. |

Verificación: suites completas en verde; AppTest sin excepciones en inicio y
workbench, **sin sliders** en la barra lateral y con la leyenda visible.

**Decisión del usuario (2026-12-03).** Elegir un umbral a mano “es tonto”.
Siempre se quiere lo exacto, pero es imposible; el sistema debe trabajar con una
**regla fija**, no con un slider. Sustituye el actual `Umbral de match` de la
barra lateral y el `piso=40` del CLI.

#### Escala léxica (sin IA)

| Score | Decisión |
|---|---|
| **≥ 75 %** | **Confirmado**. Es el objetivo por defecto: el código siempre intenta estar arriba de 75. |
| **65 – 75 %** | Se prefiere esto antes que bajar más: **dudoso**, candidato principal. |
| **35 – 65 %** | Si no hubo nada ≥ 65, se sigue buscando hacia abajo: **dudoso** con el mejor candidato disponible. |
| **< 35 %** | **No encontrado** (`sin_match`, PU 0). No se propone candidato. |

Regla de búsqueda, en orden:

1. Buscar siempre el mejor candidato **≥ 75 %** → `confirmado`.
2. Si no hay ≥ 75 %, buscar el mejor **≥ 65 %** → `dudoso`.
3. Si tampoco, seguir bajando hasta el **piso duro de 35 %** → `dudoso`.
4. Por debajo de **35 %** no hay coincidencia: queda **no encontrado**.

Los tres números (**75**, **65**, **35**) son **fijos**: no se exponen en la UI,
no se leen de `config.yaml` y no se pasan por CLI. Se conservan los nombres
internos `umbral` y `piso` para no romper tests ni correcciones guardadas, pero
con esos valores fijos.

#### Segunda pasada: IA

La IA entra **después** de la búsqueda léxica y trabaja sobre **todo lo que quedó
debajo de 75 %** (dudosos de 65–75, dudosos de 35–65 y no encontrados).

- Objetivo de la IA: **llevar cada pendiente a ≥ 75 %**.
- Si no puede llegar a 75 %, el **mínimo para aceptar su propuesta es 60 %**.
- **El 60 % es fijo**: no se mueve, no es variable, no se configura ni se pide en
  la UI. Hoy `confianza_minima` vale 0.85 y es configurable; debe quedar en
  **0.60** fijo.
- Resultado de la IA:
  - **≥ 75 %** → se aplica (`confirmado_ia`).
  - **60 – 75 %** → se conserva como propuesta aplicable, pero la fila sigue
    marcada para revisión (`dudoso`); nunca se descarta por debajo de 75 si
    llegó a 60.
  - **< 60 %** → se descarta; el concepto sigue **no encontrado**.
- La IA **debe volver a buscar**, no solo releer los candidatos léxicos: puede
  proponer una clave que el fuzzy no ranked primero. La clave propuesta se
  re-valida contra el catálogo y contra la **unidad** antes de aplicarse.

#### Cambios obligatorios en el frontend (`app.py`)

El usuario lo pidió explícito: **el control para calibrar el umbral debe
desaparecer**, porque con B-23 ya no es una decisión suya.

- [x] **Eliminar el slider** `st.slider("Umbral de match", min_value=30,
  max_value=90, ...)` de la barra lateral (hoy en `app.py`, sección
  “Sidebar: datos del proyecto”). No debe quedar ningún widget, número editable
  ni opción de “calibrar” la coincidencia.
- [x] Sustituirlo por una **leyenda no editable**:
  `Regla fija: ≥75 % confirmado · 65–75 % preferente · 35 % piso · IA mín. 60 %`.
- [x] `_matcher_con_locales(...)` deja de recibir `umbral`; el `Matcher` se crea
  siempre con las constantes `UMBRAL_CONFIRMADO = 75` y `PISO_BUSQUEDA = 35`
  (definidas una sola vez, p. ej. en `src/matcher.py`).
- [x] Quitar del botón **Volver a comparar** el `help` que dice “con el umbral
  actual”; debe decir “con la regla fija”.
- [x] `st.session_state` no debe guardar ni exponer ningún umbral.

#### Cambios en CLI, configuración, textos y pruebas

- [x] `presupuestar.py`: quitar el prompt `"Umbral (0-100)"` y el texto de
  “score mínimo”; construir el matcher con 75/35 fijos.
- [x] `config.yaml`: eliminar `matcher.umbral_fuzzy` (hoy 55). No debe existir
  una perilla de umbral.
- [x] IA fija en **0.60**, no configurable: `src/llm.py` deja de usar
  `cfg.get("confianza_minima", 0.85)` y usa la constante
  `CONFIANZA_MIN_IA = 0.60`; `app.py` y `presupuestar.py` dejan de leer
  `confianza_minima` de `config.yaml` y pasan esa constante.
- [x] `README.md` (“umbral (por defecto 55)” y “piso (40)”) y
  `docs/especificacion-funcional.md` (“bajo el umbral”) se actualizan a la regla
  fija 75 / 65 / 35 y al 60 de IA.
- [x] Tests: los unitarios del `Matcher` pueden seguir pasando `umbral`/`piso`
  explícitos para probar el scoring; agregar una prueba de la **política fija**
  (constantes 75 / 35 y `CONFIANZA_MIN_IA = 0.60`) y otra de que la app **no
  expone** el slider.

#### Efecto en la cola de revisión

- La cola de **Pendientes** pasa a ser: todo lo que quedó **< 75 %** y no se
  resolvió (incluye lo que la IA no pudo subir a 60 %).
- Los contadores deben distinguir: **confirmados ≥75**, **dudosos 60–75**,
  **dudosos 35–60**, **no encontrados <35** y **rescatados por IA**. No mezclar
  “propuesto por IA” con “aplicado”.
- El tope de 200 por corrida de IA (**B-17**) se mantiene; si quedan pendientes
  fuera del tope, se muestran y se puede continuar en otra corrida.

#### Criterio de aceptación

Con scores `80 / 70 / 50 / 34` y sin IA:

- `80` → confirmado.
- `70` → dudoso (preferente, ≥65).
- `50` → dudoso (bajó hasta 35).
- `34` → no encontrado.

Con IA y confianza `0.80 / 0.65 / 0.59`:

- `0.80` → se aplica.
- `0.65` → se aplica pero queda `dudoso` para revisión.
- `0.59` → se descarta; sigue no encontrado.

Ningún valor de umbral se puede cambiar desde la UI, `config.yaml` ni CLI.

**Estado:** implementado y verificado (2026-12-03). La app ya no expone ningún
control de calibración: la regla 75/65/35 y el piso de IA 60 % son fijos.

---

### B-24 · Procedencia de los costos de referencia — `HECHO (verificado 2026-12-03)`

Pregunta del usuario: **“los costos de referencia que toma el código deben venir
de costeo. ¿vienen?”** — Sí, en lo esencial. Verificado **en vivo** (no por
suposición): comprobando las rutas que el código abre realmente.

| Dato que entra al presupuesto | ¿Viene de costeo? | Ruta real |
|---|---|---|
| **PU del catálogo** (precio de referencia del concepto) | **Sí** — paquete publicado | `dist/contrato_costos/1.2.0/catalogo_costos.json` (12,927 conceptos) |
| **Desglose de APU** (materiales, equipo, $/Jornal de cuadrillas) | **Sí** — paquete publicado, read-only | `dist/contrato_costos/1.2.0/costos_canonico.db` (838 APUs, 3,982 líneas) |
| **Fallback del desglose** (conceptos sin APU en la canónica) | Ruta definida por costeo, pero **se lee en vivo de Drive** | `G:\Mi unidad\Costos\PU2026` (vía `costos_unitarios/rutas_costos.py` de costeo) |
| **Overrides del usuario** (B-18) | **No** — local | `datos_locales/precios.json` → `pu_manual` |
| **Conceptos `LOCAL-xxxx`** (B-18) | **No** — local | `datos_locales/conceptos.json` |
| **Base de la plantilla** (salarios nominales, CUAD001..CUAD010) | **No** — congelada en este repo | `plantillas/machote.xlsx` + `generar_plantilla.py` |
| **Indirectos / utilidad / IVA / financiamiento** | **No** — supuestos editables del proyecto | `plantillas/machote.xlsx` → hoja `Variables` |

Reglas que el código ya respeta:

- **Prioridad del PU** (`src/constructor.py::_pu_oficial`):
  `pu_manual` (usuario) > `apu.pu_oficial` (canónica) > `pu_sugerido` (catálogo).
- **El PU nunca sale de las matrices**: `ProveedorAPU.apu_de()` fuerza el
  `pu_oficial` de la canónica aunque el desglose venga de matrices; queda marcado
  `fuente: "matrices"` para que se vea.
- Consumo **read-only** (`?mode=ro`) y solo por vistas públicas
  (`v_concepto_pu`, `v_apu_resumen`, `v_apu_linea_costo`).
- Los overrides locales se muestran **aparte** (columna “PU manual” vs “PU
  catálogo”), se pueden **rechazar** y solo se **proponen** a costeo: nunca se
  escriben en el canónico.

**Excepciones y puntos abiertos:**

1. `datos_locales/` está **vacío** hoy: en este momento **el 100 % del precio
   viene de costeo**. Los overrides solo aparecen si el usuario los captura.
2. El **fallback de matrices** lee una carpeta de Drive, no un artefacto
   publicado: si el drive no está montado, el concepto se queda **sin desglose**
   (el PU oficial sigue estando). Es la única fuente de costo fuera del paquete.
   → candidato natural a **R-10**: publicar el índice de matrices.
3. La **plantilla congela salarios base** (`Calculo_categoria` B5:B18: Oficial
   Albañil 925, Ayudante General 675, …) y las cuadrillas `CUAD001..CUAD010`.
   **Hoy no afectan el precio final**: `escribir_cuadrillas()` escribe las
   cuadrillas que usa la obra con la tasa que trae la fuente (canónica o
   matrices) y con **ID local `INS-xxx`**; el VLOOKUP de `Insumos` apunta a esos
   IDs, no a las CUAD base. Aun así están **fuera del control de costeo** →
   decisión pendiente: **(a)** documentarlos como fuente congelada (editable por
   el usuario en el libro), o **(b)** regenerar la plantilla desde costeo.
4. Los parámetros de indirectos/utilidad/IVA son **supuestos del proyecto**
   (editables en `Variables`), no costos de referencia: no deben venir de costeo.

> **Actualizado 2026-12-04 (B-25):** el camino por defecto ya no es el paquete
> publicado, sino la **BD canónica viva**. La tabla de arriba describe el origen
> de cada dato; la fila del "paquete publicado 1.2.0" debe leerse como "BD viva"
> (hoy 20,396 conceptos · 6,693 APUs). El snapshot quedó como respaldo legacy.

---

### B-25 · Modelo vivo: la BD canónica es la única fuente — `HECHO`

**Decisión del usuario (2026-12-04).** Los repos son locales y personales: una
sola fuente de verdad, sin copias, sin versiones, sin snapshots.

```
C:\Pontem_dev\costeo\costos_canonico.db
```

`PONTEM_COSTOS_DB` se define como **variable de entorno de usuario**
(`[Environment]::SetEnvironmentVariable(..., "User")`) para que **todos los
repos la hereden** sin tocar código.

| Archivo | Cambio |
|---|---|
| `src/costeo_client.py` | Nuevo **modo BD**: el catálogo se lee de `v_concepto_publicado` (`?mode=ro`). `ruta_bd_canonica()` resuelve `PONTEM_COSTOS_DB` → `<repo>/costos_canonico.db`. `info_fuente_costos()` describe la fuente (modo, ruta, conceptos, APUs, esquema). `por_clave()` cae a `pontem_costos.consultas_sql.obtener_concepto` para claves nuevas. |
| `src/apu_db.py` | `_descubrir_db()` ahora prefiere la **BD viva** del repo antes que el snapshot publicado (que queda como respaldo). |
| `app.py` | La barra lateral muestra **“Catálogo vivo (BD canónica)”** con `6,693 APUs · 20,396 conceptos · MXN · read-only` y la ruta. Se quitó el requisito de `indice_path` (en modo BD no hay JSON). |
| `presupuestar.py` | El chequeo de disponibilidad ya no exige JSON. |
| Tests | `tests/test_costeo_client.py`: modo BD, prioridad de `PONTEM_COSTOS_DB` sobre el snapshot, BD del repo sin variable, y ausencia de fuente (no inventa catálogo). |

**Rendimiento (medido):** `v_concepto_publicado` materializa varias vistas y
cuesta **~3.4 s por consulta** (plan: `MATERIALIZE v_apu_subtotales`,
`v_insumo_costo_base`, `v_equipo_costo_hora`, `v_apu_costo_expandido`…). Por eso
el catálogo se carga **una vez por sesión** (~1.4 s) y la búsqueda se hace en
memoria con descripciones ya normalizadas (**~15 ms**); si se buscara con la API
en cada concepto serían minutos por archivo. La API `consultas_sql` se usa para
claves que no estaban al cargar.

**Verificado end-to-end (2026-12-04):** `ClienteCosteo` → 20,396 conceptos;
`ProveedorAPU` → 6,693 APUs / 23,986 líneas; matcher 0.64 s; libro construido y
validado con **0 errores**; AppTest sin excepciones y con la leyenda de la BD
viva. El proceso de Streamlit se reinició: liberó el archivo bloqueado
`dist/contrato_costos/1.2.0/costos_canonico.db` (ya se puede borrar el snapshot).

**Pendiente en Costeo (nuevo R-11):** `v_concepto_publicado` es caro de
materializar por consulta; conviene una vista delgada (solo columnas del
catálogo) o un índice/FTS que no arrastre las vistas de costos. Mientras tanto,
el consumidor cachea en memoria.

---

### B-26 · Dimensiones como números, no como texto — `HECHO`

**Problema.** El tokenizador parte `1.80` en `1` y `80`: las dimensiones
contaminaban el score de palabras, y `1.80 x 1.80 x 0.20` no se reconocía como
la misma medida que `180 x 180 x 20 cm` o `1800 x 1800 x 200 mm`.

**Solución (`src/especificacion.py`):**

- `extraer_dimensiones(texto)` reconoce grupos de 2–4 números separados por
  `x`, `×` o `*`, con unidad opcional por componente; la unidad final aplica a
  todo el grupo (`180x180x20 cm` = 180×180×20 cm).
- Equivalencias a milímetros: `mm`, `cm`, `m`, `mts`, pulgadas (`"`, `pulg`) y
  pies (`'`, `ft`).
- `comparar_dimensiones()` devuelve `"iguales"`, `"distintas"` o `""` (no
  comparable). Tolerancia: **0.2 %** (sin piso absoluto, para no confundir
  1.80 m con 2.00 m). Si un lado no trae unidad, admite un factor de escala
  consistente (1/10/100/1000) — cubre `1.8` vs `180` (m vs cm).
- `limpiar_dimensiones()` quita los grupos numéricos del texto que se usa para
  puntuar (conserva código, `f'c=250` y `No 5`).

**Política en el `Matcher`:**

- `dimensiones == "iguales"` → **+10** al score (misma medida aunque cambie el
  formato).
- `dimensiones == "distintas"` → **nunca confirma** (tope en 74) y se agrega un
  aviso con la medida de la entrada y la del candidato.
- El filtro duro por **unidad** se mantiene: una zapata `PZA` o `M` no toma el
  precio de una entrada `M3` (ni al revés).

**Verificado:** `1.80x1.80x0.20` == `180x180x20 cm` == `1800x1800x200 mm`;
`12"` == `30.48 cm`; `1.80` ≠ `2.00`; `4"x8"` ≠ `10x20 cm`. En el matcher, una
zapata de 2.00 no se confirma contra una de 1.80 aunque el texto sea casi
idéntico. Suites completas en verde.

---

### B-27 · Nomenclatura de proyecto como etiqueta — `HECHO`

**Decisión de diseño (2026-12-04).** Códigos como `ZA.01`, `ZA-01`, `V01`,
`V-01` son **nomenclatura del proyecto**: no identifican el concepto, la
**especificación técnica** sí (tipo, dimensiones, refuerzo, resistencia).

Reglas acordadas:

1. **Clasificar tokens**: `código` · `medida` · `refuerzo` · `resistencia` ·
   `palabra`. El código no entra en la cobertura.
2. **Normalizar el formato**: `ZA.01` = `ZA-01` = `ZA 01` = `ZA01`.
3. **Dos pasadas de score**: completo y sin códigos; se toma el mayor y se
   registra el motivo (“coincide ignorando la nomenclatura”).
4. **Desempate**: si hay varios conceptos con la misma spec y distinto código,
   el código del input decide; si ninguno coincide, queda **preferente** (no
   confirmado a ciegas).
5. **Alias por especificación** (B-18): la llave del alias deja de ser el texto
   completo y pasa a ser la spec sin código + unidad, para que `ZA.01` aprenda
   y `ZA.08` (misma spec) caiga solo.

Casos de prueba definidos: `ZA.01`/`ZA-01`/`ZA01`, `V-01`/`V01`, spec igual con
código distinto y spec distinta con código igual.

**Estado:** implementado y verificado (2026-12-24). `src/especificacion.py`
agrega `normalizar_codigo`, `extraer_codigos`, `limpiar_codigos` y
`clasificar_tokens`; `src/matcher.py` ejecuta doble pasada (completo y sin
códigos) con desempate por código del input (o preferente a 74 si hay empate
ambiguo); `src/local_data.py::clave_alias` indexa aliases por especificación
sin nomenclatura (con respaldo a texto completo). Tests en
`tests/test_matcher.py` y `tests/test_local_data.py` en verde.

---

### B-28 · [P0] Doble cobro de Indirectos/Utilidad y Financiamiento ignorado — `HECHO`

**Hallazgo de auditoría (2026-12-24).** Error financiero en la cadena de cálculo
de `Presupuesto` y `workbench`:

- `src/constructor.py` (`_escribir_hoja_apu`, líneas 801–824) calcula en cada
  hoja APU `PU DE VENTA = CD + Indirectos + Utilidad` (~1.2852 × CD).
- En modo por defecto (`usar_pu_oficial=False`), `escribir_presupuesto` liga la
  columna `P.U.` de `Presupuesto` a ese `PU DE VENTA` y luego el pie de totales
  (líneas 1538–1567) suma los importes como `"Costo Directo"` y **vuelve a
  aplicar Indirectos y Utilidad** (`1.2852 × 1.2852 = 1.6517× CD`, +28.5 % de
  sobrecargo duplicado). `src/workbench.py::tabla_presupuesto` replica el mismo
  doble cobro.
- Si `usar_pu_oficial=True`, ocurre lo mismo si `v_concepto_pu.precio_unitario`
  ya viene como PU de venta.
- Además, `Financiamiento` (`Variables!B14`, default `1.35 %`) se captura en
  UI/CLI y se escribe en `Variables`, pero **no entra en ninguna fórmula** de
  APU, `Presupuesto` ni `workbench.py`.

**Acción requerida:**

- Definir la convención financiera única con el usuario:
  **(A)** cada APU entrega `PU DE VENTA` (CD + Indirectos + Financiamiento +
  Utilidad) y `Presupuesto` suma Importes + IVA sin volver a cargar sobrecosto;
  o **(B)** los conceptos cotizan a Costo Directo y el sobrecosto (Indirectos +
  Financiamiento + Utilidad) se aplica una sola vez al pie de `Presupuesto`.
- Alinear `src/constructor.py`, `src/workbench.py`, `src/validador.py` y los
  tests de cuadre aritmético (`test_constructor.py`, `test_workbench.py`,
  `test_validador.py`).

**Criterio de aceptación:** en modo APU y en modo oficial, Indirectos,
Financiamiento y Utilidad se aplican **exactamente una vez** y coinciden entre
hoja APU, `Presupuesto`, `Portada` y vista previa del workbench.

---

### B-29 · [P0] Excluir `Revision`/`Explosion` del PDF y agregar `CoInitialize` COM — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- `src/pdf_export.py::_hojas_a_imprimir` (líneas 25–39) selecciona hojas por
  exclusión usando un conjunto `fijas` que **no incluye `"revision"` ni
  `"explosion"`**. Como `app.py` exporta con `incluir_revision=True`, el PDF
  entregable al cliente imprime la hoja interna `Revision` (scores, confianza y
  motivos de IA, diferencias `PU oficial vs PU APU`).
- Tanto `src/pdf_export.py` como `src/validador.py::_recalcular_excel` usan
  `win32com.client.DispatchEx("Excel.Application")` sin
  `pythoncom.CoInitialize()` / `CoUninitialize()`, lo cual puede fallar al
  invocarse desde hilos secundarios de Streamlit.

**Criterio de aceptación:** el PDF final contiene solo `Portada`, `Presupuesto`
y hojas `APU_*` (nunca `Revision` ni `Explosion`); test unitario sobre
`_hojas_a_imprimir`; llamadas COM protegidas con `CoInitialize`/`CoUninitialize`.

---

### B-30 · [P0] Reparar `Portada`: claves de `proyecto`, hardcodes ICEL y cláusula IVA — `HECHO`

**Hallazgo de auditoría (2026-12-24).** En `src/constructor.py::escribir_portada`
(líneas 913–936 y 1170–1245):

- Lee `proyecto["cliente_nombre"]`, `proyecto["proyecto_nombre"]` y
  `proyecto["ciudad_fecha"]`, pero `app.py` y `presupuestar.py` pasan
  `cliente`, `nombre` y `fecha`. Resultado: `Att'n:` sale en blanco y la fecha
  queda fija en `"Chihuahua, Chih., 22 de noviembre de 2026"`.
- Datos fiscales, dirección, texto introductorio y firmante (`Ing. Noé J. Sáenz
  Chávez`) están hardcodeados a ICEL en vez de leerse de `self.dna` /
  `proyecto`.
- Cláusula `2.3` dice *"Los precios incluyen IVA (16%)"*, contradiciendo el
  bloque Subtotal + IVA (16%) = Total justo arriba.

**Criterio de aceptación:** la `Portada` refleja los datos reales del proyecto
(`cliente`, `nombre`, `fecha`), toma identidad corporativa de `VisualDNA`, y
las condiciones comerciales son consistentes con el desglose de IVA.

---

### B-31 · [P0] Reparar `generar_plantilla.py` (`IndentationError` + fórmula circular) — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- `python -m py_compile generar_plantilla.py` falla con
  `IndentationError: unexpected indent` en la línea 583.
- En la misma función (líneas 541–558), `formula_jornal` se escribe en la
  columna `C` pero referencia `C{r}` (referencia circular) y busca categorías en
  columnas desfasadas respecto a las columnas escritas.
- El fallo pasó desapercibido porque `.github/workflows/ci.yml` no incluye
  `generar_plantilla.py` en `compileall`.

**Criterio de aceptación:** `generar_plantilla.py` compila y genera
`plantillas/machote.xlsx` válido (verificado con `validador.py` y sin
referencias circulares), y el CI valida su compilación.

---

### B-32 · [P0] Colisiones por `id_entrada` duplicado en constructor, workbench y LLM — `HECHO`

**Hallazgo de auditoría (2026-12-24).** Aunque `src/workbench.py` introduce
tokens únicos (`id`, `id#2`…) para filas con el mismo `id_entrada`:

- `src/workbench.py::overrides_apu` (líneas 298–308) colapsa por `id_entrada`.
- `src/constructor.py::preparar_apus` (líneas 183–202) indexa `apu_por_clave`,
  `apu_sheet` y `apu_pu_cell` por `id_entrada`.
- `src/llm.py::resolver` y `aplicar_sugerencias` (líneas 473, 520, 745) indexan
  por `id_entrada`.

Si el archivo de entrada repite un `id` (o viene vacío), la segunda fila
sobreescribe el APU o la sugerencia de IA de la primera.

**Criterio de aceptación:** todo el flujo (LLM, overrides de workbench y
constructor de hojas APU) identifica cada concepto por token único; prueba
automatizada con dos filas compartiendo `id_entrada`.

---

### B-33 · [P0] Endurecer `src/llm.py`: guardrails, prompts, precios, reintentos y secretos — `HECHO`

**Hallazgo de auditoría (2026-12-24).** Revisión completa del pipeline de IA en
dos etapas (`src/llm.py` + `config.yaml`):

1. **Guardrail programático de dimensiones:** `SYSTEM_PROMPT` Regla 4 prohíbe
   elegir candidatos con `dimensiones == "distintas"`, pero
   `aplicar_sugerencias()` no lo valida en código. Debe rechazar o topar debajo
   de `CONFIANZA_MIN_IA` si `c_cand.get("dimensiones") == "distintas"`.
2. **No enviar precios al LLM:** `_payload_candidato()` (línea 696) envía
   `precio_unitario` a APIs de terceros (DeepSeek/OpenRouter) sin que el prompt
   lo use. Eliminarlo alinea este repo con la regla financiera de `PU_LAB`.
3. **Defensa contra prompt injection:** añadir instrucción explícita en
   `EXPANSION_SYSTEM_PROMPT` y `SYSTEM_PROMPT` tratando el JSON de conceptos
   solo como datos no confiables e ignorando instrucciones embebidas.
4. **Reintentos HTTP 429/5xx y visibilidad de fallos parciales:** `_peticion()`
   solo reintenta excepciones de red, no `429`/`500`/`502`/`503`/`504`. Si el
   primer lote pasa y los demás fallan, `resolver()` no avisa ni registra
   `lotes_fallidos` en `stats`.
5. **Truncamiento JSON y compatibilidad `deepseek-reasoner`/`r1`:** `max_tokens`
   en 2048 es estrecho para lotes de 8 conceptos con alternativas y ajustes, y
   los modelos de razonamiento fallan o se truncan con `temperature: 0` /
   `response_format: json_object` / 2048 tokens.
6. **Eliminar doble expansión redundante:** `llm.resolver()` llama a
   `expandir_consulta_determinista` (3 consultas) y recorta `max_consultas=6`
   descartando la mitad de las 4–8 consultas pedidas en el prompt; además cada
   consulta llama a `matcher.candidatos_para_ia()`, que vuelve a ejecutar
   `expandir_consulta_determinista` adentro (3× trabajo redundante).
7. **Progreso por lote (pendiente de B-17):** agregar callback opcional
   `on_progreso(lote_actual, total_lotes)` en `resolver()` para mostrar barra
   de progreso real en Streamlit/CLI.
8. **Rutas de secretos relativas al repo:** `_leer_env_archivo()` lee `.env` y
   `.secrets/` relativos al `cwd` en vez de a la raíz del repo
   (`Path(__file__).resolve().parents[1]`).

**Criterio de aceptación:** tests unitarios en `tests/test_llm.py` cubriendo
bloqueo de `dimensiones == "distintas"`, ausencia de `precio_unitario` en el
payload enviado al LLM, manejo de HTTP 429/5xx con registro de errores
parciales en `stats`, y carga de secretos desde otro `cwd`.

---

### B-34 · [P1] Estabilizar y acelerar `app.py` (caché, diálogos y temporales) — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- `dialogo_completar_con_apu` (línea 983) ejecuta `apu_headless_obtener(codigo)`
  (subproceso completo a `PU_LAB`) en **cada rerun** del diálogo al escribir o
  editar celdas. Cachear la respuesta en `st.session_state` por código y
  refrescar solo tras escrituras o botón "Recargar".
- `dialogo_apu` (líneas 722–735) referencia la variable global `df_rev` definida
  550 líneas después dentro de `tab_rev`: pasar los valores requeridos como
  argumentos o calcularlos dentro del diálogo.
- Evitar recalcular `tabla_presupuesto` dos veces por rerun (`tab_pres` y
  `tab_exp`) y cachear cargas de `datos_locales/` y `config.yaml`.
- En `tab_pres` (líneas 1732–1736), `firma_pu` incluye los valores editados en
  el `key` de `st.data_editor`, reseteando scroll y foco en cada edición.
- En el editor de líneas de APU (líneas 696–719 y 1785–1806), comparar las
  ediciones contra el APU **original** sin overrides para permitir revertir un
  campo a su valor original limpiando el override.
- En fase 1 (líneas 447–513), envolver el `.xlsx` temporal en `try ... finally`
  para no dejar archivos huérfanos si falla el análisis o se ejecuta `st.stop()`.

---

### B-35 · [P1] Endurecer `apu_headless_client.py` (`venv` de `PU_LAB` + `--request-file`) — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- `python_ejecutable()` usa `sys.executable` (el `venv` de `Presupuestos-excel`)
  cuando `PONTEM_APU_PYTHON` no está definida, lo que rompe si `PU_LAB` tiene
  dependencias propias en su `venv`. Autodetectar `PU_LAB/venv/Scripts/python.exe`
  (y `.venv`) antes de caer a `sys.executable`.
- Comandos con texto libre (`generar`, `normalizar`, `rechazar`) pasan textos
  del usuario como argumentos CLI; si se invoca `apu_headless.bat`, `cmd.exe`
  interpreta metacaracteres (`&`, `|`, `%VAR%`, `>`) y limita a 8,191 chars.
  Enviar payloads por `--request-file` JSON (como ya hacen `editar-componentes`
  y `crear-insumo-faltante`).

---

### B-36 · [P1] SQLite thread-safety y orden BD viva en `src/apu_db.py` — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- `CanonicoProvider` guarda un `sqlite3.Connection` persistente en `self._conn`
  dentro de `st.session_state["apu_provider"]`: riesgo de
  `sqlite3.ProgrammingError` entre hilos de Streamlit y fuga del handle de
  archivo en Windows al reiniciar sesión (`nueva_sesion()` no llama `cerrar()`).
  Abrir y cerrar la conexión por consulta (o usar `contextlib.closing`) una vez
  que las vistas ya se cachean en memoria.
- En `_descubrir_db(repo=None)` (líneas 118–125), `_version_snapshot(r2)` se
  agrega **antes** que `Path(r2) / "costos_canonico.db"`, invirtiendo la
  prioridad del modelo vivo (B-25).

---

### B-37 · [P1] Corregir bugs de `src/matcher.py` (alcance en stopwords, `SACO`, unidad) — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- `STOPWORDS` (líneas 67–93) tiene el mismo bloque pegado **3 veces seguidas** e
  incluye palabras críticas de alcance (`suministro`, `instalacion`,
  `colocacion`), lo que permite que el matcher auto-confirme *"Suministro de X"*
  contra *"Suministro y colocación de X"* antes de llegar al LLM (contradiciendo
  la Regla 5 de `SYSTEM_PROMPT`).
- `normalizar_unidad` (línea 62) mapea `"SACO": "SAC"` pero `"SACOS": "SACO"`,
  dejando singular y plural incompatibles entre sí.
- `_emparejar_uno` (línea 253) llama `self.cliente.buscar(desc_entrada,
  limite=10)` sin pasar `unidad=unidad_entrada`, perdiendo candidatos válidos
  cuando el top-10 pertenece a otras unidades.

---

### B-38 · [P1] Sanitizar inyección de fórmulas Excel en textos libres — `HECHO`

**Hallazgo de auditoría (2026-12-24).** Ni `src/estilos.py::escribir_celda` ni
`src/constructor.py` sanean textos libres (descripciones de entrada del cliente,
notas, `motivo_ia`, `ajustes_ia`) que inicien con `=`, `+`, `-` o `@`. Agregar
un helper `sanitizar_texto_excel(valor)` (prefijando `'` cuando corresponde) en
las celdas de texto no-fórmula.

---

### B-39 · [P1] Alinear README/CLI/CI y crear `.env.example` + `AGENTS.md` — `HECHO`

**Hallazgo de auditoría (2026-12-24).**

- **`.env.example` inexistente:** lo citan `README.md`, `config.yaml` y
  `presupuestar.py`, pero falta en el repo (y `secrets.env` en raíz no lo lee
  `src/llm.py`). Crear `.env.example` documentando `LLM_PROVIDER`, `LLM_MODEL`,
  `DEEPSEEK_API_KEY` / `OPENROUTER_API_KEY` y las variables `PONTEM_*`.
- **Alinear `README.md` con el código real:** dependencias reales
  (`requirements.txt` vs `pydantic`/`formulas`/`anthropic`), modo PU por defecto
  (`cotizar_apu=True` vs texto que dice PU oficial por defecto), `incluir_revision`
  en CLI (`presupuestar.py:444` usa `False` mientras avisa revisar `Revision`),
  carpeta de salida CLI (`usar_timestamp=False` en carpeta origen vs `salidas/`),
  documentar o retirar `plantilla_presupuesto.py` y retirar `PLAN_WORKBENCH.md`
  de `main`.
- **Completar CI (`.github/workflows/ci.yml`):** instalar `pandas` y `requests`,
  compilar `generar_plantilla.py` y añadir chequeo de linter (`ruff`).
- **Instrucciones para agentes (`AGENTS.md`):** crear un `AGENTS.md` conciso en
  raíz con las invariantes del proyecto (read-only a canónica, política fija
  75/65/35/60, no enviar precios al LLM, `VisualDNA`, convención de sobrecosto)
  para evitar regresiones entre sesiones.

---

### B-40 · [P2] Desacoplar `app.py` a capa de servicios antes de migrar a PySide6 — `HECHO`

**Decisión de auditoría (2026-12-24).** **No conviene migrar a PySide6 todavía**
mientras falten los arreglos P0/P1 del core y la definición del contrato de
staging SQL (Fase 2). Para no desperdiciar trabajo en Streamlit y preparar la
migración sin fricción:

- Extraer de `app.py` una capa de servicios (`src/sesion_service.py` o ampliar
  `src/workbench.py`) que encapsule análisis, aplicación de IA, edición de APU,
  operaciones con `apu_headless` y exportación, dejando `app.py` como vista
  delgada.
- Ejecutar la migración a PySide6 (Fase 4) una vez cerrados B-28..B-39,
  `costos_staging.db` (Fase 2) y validación con presupuestos reales (Fase 3).

---

### B-45 · [PySide6 · Pruebas] Proyectos recientes (doble clic + borrar) y re-ejecutar IA al abrir — `HECHO`

**Hallazgo en prueba manual (2026-12-26).** Reportado durante las pruebas del
cliente de escritorio PySide6:

1. **Proyectos recientes en `1. Proyecto`:**
   - Debe abrir el proyecto de forma confiable con **doble clic** sobre el
     elemento de la lista (revisar por qué falló o no disparó la carga en la
     prueba en vivo; si no aporta utilidad real, retirar la lista).
   - Debe existir una forma clara de **borrar** proyectos recientes
     (seleccionado o limpiar historial) en `datos_locales/recientes.json`.
2. **Re-ejecutar IA al abrir un proyecto reciente o sesión guardada:**
   - Una vez abierto un proyecto desde recientes (`.xlsx` o `.pontem.json`),
     debe poder **volverse a correr con IA** sobre los conceptos pendientes sin
     quedar bloqueado (asegurar que `cost_client`, `matcher` y el botón
     `Consultar IA (pendientes)` queden activos, y considerar si al abrir un
     reciente `.xlsx` aplica la casilla de IA automática).

---

## 4. Requerimientos al repo `C:\Pontem_dev\costeo` — `REQUIERIE COSTEO`

Documento completo (con métricas verificadas):
**`C:\Pontem_dev\costeo\docs\REQUERIMIENTOS_CARRIL_APUS.md`** — **ya commiteado
en ese repo** (commit `5edec58`, árbol limpio); B-11 cerrado.

| # | Requerimiento | Impacto medido |
|---|---|---|
| R-1 | El loader debe tolerar el nombre de la hoja (`MATRICES` **y** `Sheet`) | +7,396 APUs |
| R-2 | Las claves de insumo sin guion deben resolverse, no descartarse | +30,984 líneas (51.8 %) |
| R-3 | El parser no debe depender de offsets fijos de columna | 595 de 838 APUs con CD mal |
| R-4 | Poblar `cuadrilla_integrantes` y `categorias_mo` | **hecho en la BD viva** (363 y 33); falta publicarlo (R-9) y consumirlo (B-14) |
| R-5 | `costos.db` → snapshot de la canónica; borrar `esquema.sql` (0 KB) | elimina la ambigüedad |
| R-6 | Importador de propuestas de retorno: `costos_unitarios/herramientas/importar_propuesta.py` (JSON → UPSERT en `conceptos` / `insumo_precios` / `cuadrilla_integrantes`, con validación, `--dry-run` y registro en `migracion_log`) | habilita B-13 |
| R-7 | Publicar la superficie de retorno en el contrato (versión **1.3**): formato del payload + CLI del importador | el consumidor necesita un contrato, no una convención |
| R-8 | Política de prioridad para un PU devuelto (limpiar el publicado congelado / registrar override / solo alertar) | hoy un PU devuelto **no mandaría**: `publicado > APU > manual` |
| R-9 | Publicar una versión nueva (1.3.0) con lo que ya está en la BD viva y no en el snapshot 1.2.0: `cuadrilla_integrantes` 363, `categorias_mo` 33, `equipo_consumos` 105 | **ya no bloquea** al consumidor: B-25 lee la BD viva; queda para quien use el paquete legacy |
| R-10 | Publicar el **índice de matrices** (`PU2026`) como artefacto de Costeo | es la única fuente de costo que sigue viviendo fuera del repo (Drive) |
| R-11 | Vista delgada del catálogo: `v_concepto_publicado` materializa `v_apu_subtotales`, `v_insumo_costo_base`, `v_equipo_costo_hora` y `v_apu_costo_expandido` → **~3.4 s por consulta** | el consumidor debe cachear 20k conceptos por sesión; una vista/FTS delgado lo haría instantáneo |

**Contexto:** la BD viva tiene 20,396 conceptos publicados, 6,693 APUs,
23,986 líneas y 26,825 insumos (medido 2026-12-04). El consumidor ya la usa
directamente (B-25); el snapshot quedó como respaldo legacy.

**Prioridad para el repo de costeos (propuesta):**
R-11 > R-3 > R-2 > R-1 > R-8 > R-6 > R-7 > R-10 > R-4 > R-5.

> Nota: R-6, R-7, R-8, R-9, R-10 y R-11 son **nuevos** (2026-11-26 / 2026-12-04)
> y nacen de la bidireccionalidad (B-12) y del modelo vivo (B-25).

---

## 5. Riesgos y decisiones vigentes

### Decisiones

| Decisión | Motivo |
|---|---|
| `usar_pu_oficial=True` por defecto | es la regla del modelo canónico; el libro cotizaba distinto del oficial en 803 de 838 |
| `--cotizar-apu` / casilla en la app | quien quiera recálculo vivo lo pide explícitamente |
| Fallback de matrices **solo para desglose**, marcado `matrices` | cubre 8,510 conceptos sin APU en la canónica, sin contaminar el PU |
| IDs locales + clave global de trazabilidad | el `VLOOKUP` liga por ID local (único); la clave global queda para rastrear |
| El `$/Jornal` de `Cuadrillas` es editable a mano | la canónica publicada no trae la composición de las cuadrillas (R-4/R-9) |
| **El retorno a costeo es un artefacto JSON, no escritura directa en la canónica** | la BD es regenerable (`--con-migracion` borra cambios manuales) y el contrato prohíbe escribir en ella |
| **El exportador lee el `.xlsx` editado, no el modelo en memoria** | el dato nuevo lo deja el usuario en el libro; el libro no guarda el costo original, hay que compararlo contra la canónica |
| **El consumidor aplica, costeo decide** | cada cambio de precio pasa por revisión humana en el repo dueño del modelo |
| **Posponer migración a PySide6 hasta cerrar P0/P1 y Fase 2 (staging)** | migrar antes duplicaría trabajo con contratos en movimiento y trasladaría bugs del core al nuevo frontend; primero se extrae capa de servicios (B-40) |

### Riesgos

| Riesgo | Impacto | Mitigación |
|---|---|---|
| Doble aplicación de Indirectos/Utilidad y Financiamiento omitido (B-28) | presupuestos inflados ~28.5 % en modo APU por defecto | definir convención única y alinear constructor/workbench/validador |
| Hoja `Revision` incluida en el PDF cliente (B-29) | expone scores internos, IA y divergencias al cliente | agregar `revision` y `explosion` a `fijas` en `pdf_export.py` |
| `generar_plantilla.py` con `IndentationError` y fórmula circular (B-31) | instalaciones limpias o regeneración de plantilla fallan | reparar script e incluirlo en `ci.yml` |
| `precio_unitario` enviado al LLM y falta de guardrail para `dimensiones == "distintas"` (B-33) | fuga de precios internos a APIs externas y auto-confirmación con medidas distintas | eliminar precio del payload LLM y validar dimensiones en código |
| Subprocesos `apu_headless` en cada rerun y `sys.executable` del repo equivocado (B-34/B-35) | UI lenta en el diálogo de Apu y posibles `ModuleNotFoundError` en `PU_LAB` | cachear en `session_state` y autodetectar `venv` de `PU_LAB` |
| GitHub conserva los objetos no referenciados tras el force push (hasta ~90 días) | el blob de 12.3 MB puede seguir accesible por SHA | B-10: pedir purga a soporte de GitHub |
| La canónica trae 6,693 APUs (2026-12-04); el fallback de matrices cubre el resto | sin acceso a `G:\Mi unidad\Costos\PU2026\` se pierde el desglose fallback | R-1..R-3 y R-10 |
| El `$/Jornal` se edita a mano | error humano en el costo de mano de obra | el validador avisa si una cuadrilla queda en $0 |
| Un cambio de Costeo se ve al instante en el consumidor | si Costeo está a media carga, el consumidor puede leer un estado intermedio | la lectura es read-only y por transacción (WAL); B-25 quitó el snapshot a propósito |
| `cache/` se regenera en ~231 s la primera vez | la primera ejecución con fallback es lenta | es local y automático |
| `v_concepto_publicado` cuesta ~3.4 s por consulta | buscar contra la vista en cada concepto haría la app inusable | el consumidor cachea el catálogo una vez por sesión; R-11 propone una vista delgada |
| Un PU devuelto por el consumidor no tendría efecto | `publicado > APU > manual` deja al precio congelado por encima | R-8: definir la política antes del primer retorno |
| El retorno sin contrato se vuelve un acuerdo informal | cada consumidor inventaría su propio formato | R-7: publicarlo en el contrato v1.3 |

---

## 6. Cómo se mantiene

- Al cerrar un ítem: moverlo a §2 (Hecho) con el commit y la métrica.
- Al abrir uno nuevo: añadirlo a §1 y a §3 (o §4 si es del repo de costeos).
- Los números de este backlog se **miden**, no se estiman: si cambia el
  contrato publicado (v1.3.0), hay que re-medir y actualizar §4.
- Las cifras de la canónica se miden sobre la **BD viva** (modelo vigente desde
  B-25): `C:\Pontem_dev\costeo\costos_canonico.db` (2026-12-04: 20,396
  conceptos · 6,693 APUs · 23,986 líneas · 26,825 insumos). El consumidor usa
  la BD viva por defecto (`src/apu_db.py::_descubrir_db`); el snapshot
  `dist/contrato_costos/<versión>/` solo se usa como respaldo.
