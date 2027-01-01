# Sistema de Presupuestación PONTEM

Sistema automatizado para construir presupuestos de construcción en Excel a partir del catálogo de precios unitarios del repositorio PONTEM. Genera un archivo `.xlsx` con fórmulas nativas, de modo que cualquier modificación en insumos, cuadrillas o variables recalcula automáticamente los Análisis de Precios Unitarios (APU) y el presupuesto completo.

---

## Objetivo

Un script Python (`presupuestar.py`) que construye un presupuesto de construcción en un único archivo `.xlsx` a partir de:

- Un archivo de entrada con los conceptos a cotizar.
- El catálogo de precios unitarios del repo PONTEM (12,927 conceptos).
- El archivo de parámetros FASAR (categorías, cuadrillas y variables).
- Una plantilla `.xlsx` de presentación.

El resultado es un libro de Excel autocontenido, con dependencias encadenadas en fórmulas nativas, sin necesidad de ejecutar el script nuevamente al ajustar valores.

---

## Alcance funcional

1. **CLI interactiva**: solicita las rutas del archivo de entrada, repo PONTEM, plantilla y archivo FASAR.
2. **Copia segura de la plantilla**: nunca modifica el archivo original; trabaja sobre una copia con timestamp en `salidas/`.
3. **Indexación del catálogo**: carga e indexa `costos_unitarios/catalogo_costos.json`.
4. **Lectura de entrada**: procesa un `.xlsx` con columnas `id`, `concepto`, `unidad`, `cantidad`.
5. **Lectura FASAR**: extrae parámetros, categorías y cuadrillas del archivo de cálculo FASAR.
6. **Emparejamiento automático**: compara cada concepto de entrada contra el catálogo PONTEM (exacto, fuzzy y opcionalmente con LLM).
7. **Construcción del libro**: escribe las hojas `Presupuesto`, `Variables`, `Insumos`, `Categorías`, `Cuadrillas`, `APU_<id>` y `Revisión`.
8. **Validación**: revisa integridad de fórmulas, referencias y totales antes de la entrega.
9. **Archivo único de salida**: `salidas/<timestamp>/presupuesto.xlsx`.

---

## Hojas del libro generado

| Hoja | Contenido |
|---|---|
| **Presupuesto** | Partidas con conceptos, cantidades, PU integrado e importes. Cada PU ya incluye indirectos, financiamiento y utilidad; el pie suma `SUBTOTAL (SIN IVA)`, `IVA` y `GRAN TOTAL`. Por defecto usa fórmula viva a la hoja APU (`--cotizar-apu`); con `--pu-oficial-estatico` congela el PU oficial del catálogo. |
| **Variables** | Parámetros globales editables: UMA, indirectos, financiamiento, utilidad, IVA, ISN, días de trabajo, rendimiento default. |
| **Insumos** | Tabla maestra única: materiales, equipo, herramienta, cuadrillas, categorías y conceptos del repo. Columna de costo como valor editable o fórmula según el tipo. |
| **Categorías** | Cálculo FASAR de costos por categoría de mano de obra, ligado a `Variables`. |
| **Cuadrillas** | Composición de cuadrillas (categorías + cantidades) y su $/jornal calculado con fórmulas. |
| **APU_\<id\>** | Desglose completo de cada concepto: insumos, cantidades, importe, costo directo, indirectos, financiamiento, utilidad, `PU DE VENTA` y `PU OFICIAL (CATALOGO)`. |
| **Revisión** | Resultado de la comparación: clave sugerida, score, método, estado, columna para marcar desglose de APU y la **trazabilidad del precio**: `PU oficial`, `PU APU`, `Dif. %`, `Origen precio`, `Fuente desglose`. |

### Dependencias entre hojas

```
Variables ──► Categorías ──► Cuadrillas ──┐
                                          ├──► Insumos ──► APU_<id> ──► Presupuesto
Insumos (materiales, equipo, herramienta) ┘
Repo PONTEM ──► Insumos (tipo=concepto_repo) ──► Presupuesto
```

### IDs locales (liga dentro del libro)

Todo lo que se copia de la base general (catálogo/matrices) recibe un **ID local**
del libro y **todas las referencias lo usan**:

| Hoja | Columna | Contenido |
|---|---|---|
| **Insumos** | A `Id local` | `INS-001`, `INS-002`… generado para esta obra |
| **Insumos** | I `Clave origen` | clave de la base general (trazabilidad) |
| **APU_\<id\>** | A `Id local` | el mismo `INS-xxx` que en Insumos (liga por VLOOKUP) |
| **APU_\<id\>** | G `Clave origen` | clave de la base general |
| **Cuadrillas** | A `Id local` | el mismo `INS-xxx`, para que el VLOOKUP del $/Jornal resuelva |
| **Presupuesto** | A `Id` | id local del concepto (ej. `CIM-01`), que es el nombre de su hoja APU |

Con esto el libro es **autocontenido**: ninguna fórmula depende de claves que
existen solo en la base general. Las cuadrillas copiadas se agregan a la hoja
`Cuadrillas` con su $/Jornal de origen (columna I) para que la mano de obra no
quede en `$0`.

---

## 🔌 Integración con otros repos

El catálogo de costos PONTEM se consume por su **superficie publicada**
(`dist/contrato_costos/<versión>/`). Hay cinco niveles de integración, de más
simple a más integrado:

| Nivel | Método | Ideal para |
|---|---|---|
| **1** | Leer `catalogo_costos.json` directamente | Cualquier lenguaje (JS, Go, Rust); cero dependencias |
| **2** | `pip install` del paquete PONTEM | API limpia en Python con scoring: `buscar("muro de block")` |
| **3** | Copiar `buscador_costos.py` (stdlib-only) | Portabilidad máxima, sin instalar nada ni acceder a GitHub |
| **4** | La BD canónica (`costos_canonico.db`, read-only) | **APU, rendimientos, cuadrillas, costo horario y el origen del precio** |
| **5** | Script de sincronización + Task Scheduler | Integración desacoplada con actualización semanal automática |

→ Detalle completo en [`docs/consumo-costos.md`](docs/consumo-costos.md).

---

## 📚 Documentación

| Documento | Qué es |
|---|---|
| [`README.md`](README.md) | Guía de uso (este archivo) |
| [`docs/especificacion-funcional.md`](docs/especificacion-funcional.md) | Especificación vigente: hojas, columnas, fórmulas, validaciones |
| [`docs/consumo-costos.md`](docs/consumo-costos.md) | Cómo consumir el contrato de costos desde otros repos |
| [`docs/BACKLOG.md`](docs/BACKLOG.md) | **Registro de seguimiento**: qué está hecho, qué falta, riesgos |
| [`docs/plan.md`](docs/plan.md) | Bitácora histórica del proyecto (no se actualiza) |

---

## Requisitos

- Python 3.10+
- Dependencias (ver `requirements.txt`):

```
openpyxl>=3.1
pandas>=2.0
rapidfuzz>=3.0
typer>=0.12
rich>=13.0
pyyaml>=6.0
streamlit>=1.57
pywin32>=306
pypdf>=4.0
requests>=2.31
```

---

## Estructura del proyecto

```
Presupuestos-excel/
├─ AGENTS.md                # Invariantes de arquitectura y reglas para agentes
├─ .env.example             # Plantilla de variables de entorno (IA y rutas)
├─ presupuestar.py          # CLI (línea de comandos)
├─ app.py                   # Interfaz web (Streamlit)
├─ desktop_app.py           # Cliente de escritorio base (PySide6, Fase 4)
├─ generar_plantilla.py     # Genera plantillas/machote.xlsx
├─ plantilla_presupuesto.py # Generador alternativo de plantilla OMA (referencia)
├─ instalar.bat              # Instalación inicial (venv + deps + plantilla)
├─ iniciar_streamlit.bat     # Abre la interfaz web
├─ iniciar_desktop.bat       # Abre el cliente de escritorio PySide6
├─ presupuestar.bat          # Abre la CLI
├─ config.yaml               # Configuración general
├─ requirements.txt          # Dependencias Python (CLI + Streamlit)
├─ requirements-desktop.txt  # Dependencias extra para el cliente PySide6
├─ src/
│  ├─ estilos.py             # Colores, fuentes, bordes y sanitización Excel
│  ├─ visual_dna/            # Tokens visuales (DNA) de la marca (retícula A:Q)
│  ├─ indexador.py           # Índice local para scripts de diagnóstico
│  ├─ lector_entrada.py      # Lee el .xlsx de entrada (partidas/subpartidas)
│  ├─ costeo_client.py       # Cliente del repo de costos (BD viva / Nivel 1-3)
│  ├─ normalizacion.py       # Canonicaliza texto y expande consultas de búsqueda
│  ├─ especificacion.py      # Dimensiones numéricas y nomenclatura de proyecto
│  ├─ matcher.py             # Emparejamiento exacto / oficial / fuzzy + expansión
│  ├─ llm.py                 # IA en dos etapas: expansión de consultas y selección
│  ├─ apu_db.py              # APUs y composición de cuadrillas (BD canónica ro)
│  ├─ apu_source.py          # Fallback: APUs desde las matrices .xlsx (no contractual)
│  ├─ apu_headless_client.py # Cliente subproceso + JSON hacia PU_LAB (Apu)
│  ├─ staging_client.py      # Bandeja staging SQL (costos_staging.db, Fase 2)
│  ├─ proyectos_precios.py   # Historial de precios por proyecto (Órdenes de Cambio, B-46)
│  ├─ constructor.py         # Construye el .xlsx (Portada A:Q, Presupuesto, APU...)
│  ├─ workbench.py           # Sesión de revisión: correcciones + vista previa del libro
│  ├─ sesion_service.py      # Capa de servicios UI-agnóstica (análisis, IA, exportación)
│  ├─ ui_qt/                 # Vistas, modelos y workers PySide6 (Fase 4)
│  ├─ local_data.py          # Aprendizaje local (aliases por spec, locales, precios)
│  ├─ retorno_costeo.py      # Propuestas JSON hacia la base general (borrador local)
│  ├─ validador.py           # Validación de integridad del libro generado
│  ├─ formulas.py            # Helpers para fórmulas Excel
│  └─ pdf_export.py          # Exporta Portada + Presupuesto + APUs a PDF
├─ plantillas/
│  └─ machote.xlsx           # Plantilla base (FASAR + Variables)
├─ cache/                    # Índice local de matrices (NO se versiona; se regenera)
├─ scripts/
│  └─ diagnostico/           # Scripts de inspección y depuración (no son la suite)
├─ salidas/                  # Salidas generadas (desde la app web)
└─ tests/                    # Suite de pruebas (autocontenida; ver tests/README.md)
```

---

## Instalación (una sola vez)

```bat
python -m venv venv
venv\Scripts\Activate.ps1
pip install -r requirements.txt
python generar_plantilla.py
```

> En PowerShell, si bloquea la activación del entorno, ejecuta antes:
> ```powershell
> Set-ExecutionPolicy -Scope Process -ExecutionPolicy RemoteSigned
> ```

---

## Comandos

### Interfaz web (Streamlit)

```bat
venv\Scripts\Activate.ps1
streamlit run app.py
```

Se abre en `http://localhost:8501`. El flujo es un **workbench**:

1. Sube el `.xlsx` de conceptos y pulsa **Analizar y abrir workbench**.
2. Revisa y corrige en pantalla: estado, cantidad, descripción, clave, PU manual
   y el desglose de cada APU (cantidad / costo por línea).
3. **Actualizar vista** reconstruye el libro real en un directorio temporal y
   muestra sus hojas tal como se exportarán (Presupuesto, Insumos, Cuadrillas,
   Variables, Revisión y cada `APU_*`).
4. **Exportar** genera el `.xlsx` y el `.pdf` finales con las correcciones aplicadas.

El Excel/PDF es la salida final; las correcciones viven en la sesión de la app y
nunca modifican el resultado original del matcher.

O simplemente haz doble clic en **`iniciar_streamlit.bat`**.

### Cliente de escritorio (PySide6, Fase 4)

```bat
venv\Scripts\Activate.ps1
pip install -r requirements-desktop.txt
python desktop_app.py
```

O haz doble clic en **`iniciar_desktop.bat`**. Consume la misma capa
`src/sesion_service.py` y `src/workbench.py` con workers en segundo plano
(`QThread`), arrastrar y soltar (`.xlsx` y `.pontem.json`), sesiones guardables
y proyectos recientes, y un flujo guiado en 5 pasos sin botones repetidos
(`1. Proyecto`, `2. Revisión`, `3. Presupuesto`, `4. Libro y Validación`,
`5. Entregar`). Pruebas interactivas: `pytest tests/test_ui_qt_pytest.py -q`.

### Línea de comandos (CLI)

```bat
venv\Scripts\Activate.ps1
python presupuestar.py
```

También acepta la ruta del archivo como argumento:

```bat
python presupuestar.py "C:\ruta\a\mi_archivo.xlsx"
```

Y puedes usar **`presupuestar.bat`** con doble clic o pasando la ruta:

```bat
presupuestar.bat "C:\ruta\a\mi_archivo.xlsx"
```

#### Extraer una propuesta a la base general (borrador local)

A partir de un presupuesto `.xlsx` **ya editado** (el que revisaste en Excel)
se genera el JSON de propuesta que costeo curaría. No se escribe nada en el
catálogo canónico:

```bat
python presupuestar.py --exportar-propuesta "C:\ruta\propuesta.json" --proyecto "Mi obra" "C:\ruta\presupuesto.xlsx"
```

Lee las hojas `Revision`, `Insumos`, `Cuadrillas` y las hojas de APU de cada
concepto, y arma el JSON con `conceptos[]`, `insumos[]`, `cuadrillas[]` y
`hallazgos[]`.

### Regenerar la plantilla base

```bat
venv\Scripts\Activate.ps1
python generar_plantilla.py
```

### Pruebas

Las pruebas son autocontenidas (no necesitan el repo de costos ni las matrices):

```bat
venv\Scripts\Activate.ps1
python tests\run_all.py
```

O una suite individual:

```bat
python tests\test_matcher.py
python tests\test_constructor.py
python tests\test_validador.py
python tests\test_workbench.py
```

El CI (`.github/workflows/ci.yml`) ejecuta `tests/run_all.py` en cada push.

### Validar un libro ya generado

```bat
python -m src.validador "salidas\presupuesto.xlsx"
```

Devuelve 0 si el libro no tiene errores y 1 si tiene alguno.

---

## Uso

```bash
python presupuestar.py
```

El archivo de entrada `.xlsx` puede tener dos formatos (las columnas pueden venir en cualquier orden siempre que los nombres sean los mismos):

**Formato A — columnas con partida explícita** (`id | partida | concepto | unidad | cantidad`)

**Formato B — partidas incrustadas como filas** (`id | concepto | unidad | cantidad`).
Las filas de encabezado agrupan los conceptos siguientes y nunca se toman como conceptos:
- empiezan con `PARTIDA` o `SUBPARTIDA` en la columna `id`, **o**
- tienen texto en `id`, `partida` o `concepto` pero no tienen unidad ni cantidad (p. ej. `1.1 | PRELIMINARES | |`), **o**
- vienen en la columna `partida` como encabezado o celda combinada (el valor se propaga a las filas del grupo).

Los códigos jerárquicos (`1.1`, `1.1.1`) se tratan como subpartida; `1.0` como partida de primer nivel. Las columnas vacías tipo `Unnamed` se descartan y una columna extra con datos se rechaza.

```
ID                              | Concepto              | Unidad | Cantidad
PARTIDA 01: CIMENTACIÓN         |                       |        |
CIM-01                          | Excavación en cepa... | m3     | 9.75
CIM-02                          | Relleno y compact...  | m3     | 0.50
SUBPARTIDA 01.1: ZAPATAS        |                       |        |
CIM-03                          | Zapata aislada ZA-1   | pza    | 4.00
PARTIDA 02: MUROS               |                       |        |
MPB-01                          | Castillos de concreto | ml     | 54.00
```

El sistema genera automáticamente en la hoja `Presupuesto`:
- Un **encabezado** por cada partida.
- Los conceptos agrupados bajo su partida.
- Un **subtotal por partida** (y por subpartida, si existen).
- El gran total que suma los subtotales de todas las partidas.

También puedes pasar la ruta como argumento:

```bash
python presupuestar.py "ruta/al/archivo.xlsx"
```

Si pasas una carpeta, busca los `.xlsx` dentro y te deja elegir.

### Cómo se buscan los precios (modelo vivo)

El presupuestador **consume la BD canónica de Costeo directamente**, en modo
**read-only**. Una sola fuente de verdad:

```
C:\Pontem_dev\costeo\costos_canonico.db
```

- **Sin copias, sin versiones, sin snapshots.** Cuando Costeo actualiza la BD,
  el consumidor ve el cambio al instante (en la siguiente lectura).
- La ruta se toma de `PONTEM_COSTOS_DB` (variable de entorno **de usuario**, para
  que la hereden todos los repos) o, si no está definida, de
  `<repo de costeo>/costos_canonico.db`.
- El catálogo y los APUs salen de **esa misma BD**, por las **vistas públicas**;
  nunca tablas internas y nunca los Excel de `PU2026/`.
- El paquete publicado (`dist/contrato_costos/<versión>/`) queda **solo como
  respaldo** si no hay BD viva (o si se fuerza con `PONTEM_COSTOS_JSON`).

| Superficie | Para qué la usa el presupuestador |
|---|---|
| `v_concepto_publicado` | catálogo de conceptos (clave, descripción, unidad, PU) |
| `v_concepto_pu` | **el PU que manda** y su origen |
| `v_apu_resumen` / `v_apu_linea_costo` | desglose del APU valuado (cantidad o rendimiento) |

Reglas que respeta el código:

- La BD se abre **read-only** (`?mode=ro`) y solo se consultan **vistas
  públicas**; nunca tablas internas.
- **No** se leen los Excel de `PU2026/` ni las tablas planas de `costos.db`.
- Se respeta la **prioridad del PU del modelo canónico**:
  `publicado > APU > manual`. Es decir, el PU cotizado es
  `v_concepto_pu.precio_unitario`.
- Si la canónica no trae el APU de un concepto, el **desglose** se completa con
  el índice de matrices (fuente *no contractual*): la hoja Revisión lo marca
  como `matrices` y el PU sigue siendo el oficial. Se desactiva con
  `PONTEM_COSTOS_SIN_MATRICES=1`.
- El catálogo se carga **una vez por sesión** (~1.5 s) porque
  `v_concepto_publicado` materializa varias vistas y cuesta ~3.4 s por consulta;
  la búsqueda posterior se hace en memoria con las descripciones ya
  normalizadas (~15 ms). Las claves que no estaban al cargar se consultan a la
  API oficial (`pontem_costos.consultas_sql`, read-only).

> **El índice de matrices (`cache/apu_index.json`) es local y no se versiona.**
> Es un artefacto derivado de `G:\Mi unidad\Costos\PU2026\` (12 MB), así que
> queda fuera de git (`.gitignore`). Se regenera solo cuando cambian las
> matrices: el código guarda una huella (hash de ruta + fecha + tamaño de cada
> Excel) en `cache/apu_index.meta.json` y rehace el índice si no coincide.
> La primera vez tarda ~4 minutos; después, ~1 segundo.
> Para forzarlo:
> ```python
> from src.apu_source import MatricesProvider
> MatricesProvider().cargar_indice(forzar=True)
> ```

Variables de entorno:

| Variable | Para qué |
|---|---|
| `PONTEM_COSTOS_DB` | ruta exacta de la BD canónica **viva** (modelo vigente) |
| `PONTEM_COSTOS_JSON` | ruta exacta de un catálogo JSON (modo legacy, explícito) |
| `PONTEM_COSTOS_SIN_MATRICES` | `1` desactiva el fallback de matrices |

**Cómo se busca y decide cada concepto:**

1. **Descubre el repo de costeo** entre carpetas hermanas y usa su BD viva.
   Excluye la propia carpeta. La app muestra la fuente en la barra lateral
   (`Catálogo vivo (BD canónica) · 6,693 APUs · 20,396 conceptos`).
2. Cada concepto de entrada se **re-rankea** con: normalización canónica
   (`block`→`bloque`, `cms`→`cm`, `f'c`→`fc`, `pzas`→`pza`), variantes de
   consulta deterministas (incluido quitar medidas sueltas), stopwords,
   filtro/penalización por unidad, dimensiones numéricas y cobertura ponderada
   por rareza (IDF).
3. Resultado por concepto (regla **fija**, B-23):
   - **confirmado** — score **≥ 75**. Precio tomado del catálogo.
   - **dudoso** — score entre **35 y 75**. Precio del catálogo pero **revisar**; se prefiere el mejor ≥ 65 antes de bajar más.
   - **sin_match** — score **< 35**. Se muestra en el presupuesto con **PU $0 y fila roja** para completarlo.
   - No hay umbral configurable: no se expone en la app, `config.yaml` ni la CLI.
4. Las líneas dudosas con un precio anómalo (>12× la mediana de su unidad) se dejan en **$0** para no inflar el total.
5. **Nada se pierde:** el `Presupuesto` incluye todos los conceptos. Las filas rojas son las que debes completar en la hoja `Revisión`.

> Puedes forzar un repo específico pasando su ruta como `repo_path` (app web) o editando la ruta en la CLI.

### Qué PU se cotiza (oficial vs. APU)

El modelo canónico de costos define que **manda el PU publicado** mientras el
APU no esté validado. El presupuesto lo respeta:

| Modo | PU cotizado | Cuándo usarlo |
|---|---|---|
| **Por defecto** (`--cotizar-apu` / casilla marcada en la app) | el PU integrado (`PU DE VENTA`) que recalcula la hoja APU (CD + Indirectos + Financiamiento + Utilidad) | Quiero Excel vivo: editar `Insumos` o `Variables` recalcula PU y total |
| `--pu-oficial-estatico` (CLI) / desmarcar casilla en la app | `v_concepto_pu.precio_unitario` congelado (oficial del catálogo) | Cotizar exactamente el precio publicado como valor estático |

En **ambos** modos la diferencia queda a la vista:

- La hoja **Revisión** trae `PU oficial`, `PU APU`, `Dif. %`, `Origen precio` y
  `Fuente desglose` (resaltada si el desglose no vino de la canónica).
- Cada hoja **APU** muestra el `PU DE VENTA` (recalculado) y el
  `PU OFICIAL (CATALOGO)` uno debajo.
- El **validador** (check 9/9) avisa cuando el PU cotizado difiere del oficial,
  con el impacto en dinero.

> Ejemplo real: `10401-172` tiene PU oficial **$52.97** y su APU calcula
> **$607.72** (+1047%). Con el modo oficial se cotiza $52.97; la diferencia
> queda registrada en la Revisión y en la hoja APU.

### IA para conceptos dudosos (opcional)

El matching automático no siempre acierta en descripciones libres. Con IA, el
flujo es automático y en **dos etapas** (no es un chat interactivo):

1. **Expansión de consultas (recall):** el modelo recibe el concepto y propone
   varias consultas de búsqueda y equivalencias técnicas; **no elige claves ni
   precios**. Se combinan con variantes deterministas (texto original,
   canonicalizado y sin medidas sueltas) y se consultan contra el matcher/BD.
2. **Selección estricta:** con los candidatos recuperados de la BD, el modelo
   elige solo entre ellos y devuelve clave, confianza, motivo, alternativas y
   ajustes sugeridos. Nunca inventa claves (se valida antes de aplicar).

**Proveedores** (ambos OpenAI-compatibles):

| Provider | Modelo por defecto | Llave |
|---|---|---|
| `deepseek` (directo) | `deepseek-chat` (o `deepseek-reasoner`) | `DEEPSEEK_API_KEY` |
| `openrouter` | `deepseek/deepseek-chat` (o `deepseek/deepseek-r1`) | `OPENROUTER_API_KEY` |

**Configuración:**

```bat
copy .env.example .env
```

Edita `.env`:

```env
LLM_PROVIDER=deepseek
LLM_MODEL=deepseek-chat
DEEPSEEK_API_KEY=sk-...
```

**Uso:** al ejecutar la CLI o la app, cuando hay conceptos dudosos/sin match aparece la opción de usar IA. Las sugerencias se escriben en la hoja **`Revisión`** (columnas `Clave IA`, `Confianza IA`, `Motivo IA`, `Alternativas IA` y `Ajustes IA`). Si `auto_aplicar: true` en `config.yaml`, la clave elegida se usa en el presupuesto con estado `confirmado_ia`.

- La IA **solo puede elegir entre los candidatos recuperados del catálogo**; nunca inventa claves ni recibe precios (`precio_unitario`) en su payload, y se bloquean programáticamente cambios de unidad o dimensiones distintas.
- Sin llave configurada, todo funciona igual: los dudosos quedan para revisión manual.
- Parámetros en `config.yaml` → sección `llm` (`lote`, `max_items`, `max_candidatos`, `expansion`, `max_consultas`, `auto_aplicar`, `temperature`).

### Salida

El script genera en la **misma carpeta del archivo de origen**:

- `presupuesto.xlsx` — libro completo con fórmulas nativas.
- `presupuesto.pdf` — PDF con **solo la hoja Presupuesto y cada APU en su página individual** (ideal para imprimir).

La hoja `Presupuesto` sigue el formato de catálogo tipo OMA: encabezado con nombre del proyecto, cliente, fecha, cotización y revisión; tabla WBS con `Id / Descripción / Cantidad / Unidad / P.U. / Importe / %`; partidas en azul con subtotales y porcentaje del total; pie con `SUBTOTAL (SIN IVA)`, `IVA` y `GRAN TOTAL` (cada PU ya integra indirectos, financiamiento y utilidad).

### App web (workbench)

```bash
streamlit run app.py
```

Sube el archivo, llena los datos del proyecto y trabaja en las pestañas:

| Pestaña | Para qué sirve |
|---|---|
| **Revisión** | Filtra por estado/partida/texto; edita estado, cantidad, descripción y PU manual; aplica candidatos o captura conceptos manuales. |
| **Presupuesto** | Vista calculada de la hoja Presupuesto (`Subtotal sin IVA → IVA → Gran Total`) antes de exportar. |
| **APU** | Desglose editable por línea (cantidad y costo); recalcula el PU de venta al instante. |
| **Hojas del libro** | Vista textual del `.xlsx` real generado en la vista previa, hoja por hoja. |
| **Validación** | Ejecuta `src/validador.py` sobre la vista previa. |
| **Exportar** | Genera y descarga el `.xlsx` y el `.pdf` finales. |

El estado de la vista previa se marca como **al día** o **desactualizado** según
una firma de la sesión: si corriges algo, actualízala antes de exportar.

---

## Flujo de ejecución

```
[1/8] Copiando plantilla...              ✓ machote.xlsx
[2/8] Escribiendo Variables...            ✓ indirectos, utilidad, IVA
[3/8] Preparando APUs...                  ✓ N APUs (BD canónica)
[4/8] Escribiendo Cuadrillas...           ✓ N cuadrillas (IDs locales)
[5/8] Escribiendo Insumos...              ✓ N insumos
[6/8] Creando hojas APU...                ✓ N hojas
[7/8] Escribiendo Presupuesto...          ✓ fórmulas escritas
[8/8] Escribiendo Portada...              ✓ resumen del proyecto
Guardando...                              ✓ ./salidas/.../presupuesto.xlsx
Validando libro...                        ✓ 0 errores, 0 advertencias
[✓] PDF generado                          ✓ Presupuesto + APUs
```

---

## Política del LLM

- Solo se invoca si el usuario lo activa. Trabaja sobre **todo** lo que quedó
  debajo de 75 %, no solo sobre los `sin_match`.
- Primero propone consultas de búsqueda (expansión) y luego elige solo entre
  los candidatos recuperados del catálogo; nunca inventa claves ni escribe
  fuera de `Revisión`.
- Devuelve la clave, confianza, motivo, alternativas y ajustes sugeridos.
- **Piso de confianza fijo en 60 %** (B-23): ≥ 75 % se aplica como
  `confirmado_ia`; 60–75 % se aplica pero la fila queda `dudoso`; < 60 % se
  descarta. El 60 % no se configura.
- Siempre requiere confirmación humana antes de construir.
- Si no se activa, los casos dudosos quedan como `sin_match` para resolverse manualmente.

---

## Validaciones

Al terminar de construir el libro, `src/validador.py` lo revisa y reporta el
resultado en la salida de la CLI. Las verificaciones son:

1. Toda clave usada en un `VLOOKUP` a Insumos/Cuadrillas existe en esa hoja.
2. Toda clave de insumo de las hojas APU existe en Insumos.
2b. Los IDs locales de Insumos son únicos (si no, el VLOOKUP tomaría el costo
   de otro insumo).
3. Toda categoría usada en Cuadrillas existe en `Calculo_categoria`.
4. Consistencia de unidades entre `Presupuesto`, las hojas APU e `Insumos`.
5. Ausencia de ciclos de referencia entre hojas.
6. Sintaxis válida de las fórmulas (paréntesis balanceados, sin `#REF!`, sin
   referencias a hojas inexistentes).
7. Cuadre de totales: se verifica la cadena de fórmulas (CD → indirectos →
   utilidad → IVA → gran total) y, si hay Excel disponible, se recalcula una
   copia del libro y se comparan los importes con la suma de los conceptos.
8. Ninguna cuadrilla queda en `$0` (el `IFERROR` del VLOOKUP lo ocultaría y el
   presupuesto quedaría subvaluado) y la tabla de la Portada suma el Costo
   Directo del Presupuesto.
9. El **PU cotizado coincide con el PU oficial del catálogo**: si difiere, se
   reporta como advertencia con el impacto en dinero (se omite si la BD
   canónica no está disponible).

Si el libro tiene errores, además se guarda una copia como
`presupuesto_con_errores.xlsx` en la misma carpeta para depuración.

---

## Plan de implementación

| Fase | Entregable | Criterio |
|---|---|---|
| F0 | Estructura, `config.yaml`, `requirements.txt` | `pip install -r` sin errores |
| F1 | `indexador.py` y `lector_entrada.py` | Carga los 12,927 conceptos y el archivo de entrada |
| F2 | `lector_fasar.py` | Extrae parámetros, categorías y cuadrillas |
| F3 | `matcher.py` sin LLM | ≥90% de la entrada mapeada o marcada |
| F4 | `constructor.py`: hojas base | Abre en Excel/LibreOffice sin errores |
| F5 | `constructor.py`: `Presupuesto` y `Revisión` | Fórmulas `VLOOKUP` funcionan |
| F6 | `constructor.py`: `APU_<id>` | Cambiar un insumo recalcula el PU |
| F7 | `validador.py` | Reporte limpio en caso feliz; detección de errores inyectados |
| F8 | `llm.py` | Sugerencias en `Revisión` sin tocar otras hojas |
| F9 | CLI final y pruebas end-to-end | Corre con archivos de ejemplo reales |

---

## Plan futuro: Apu, staging SQL y migración a PySide6

**Estado (2026-12-24):**
- **Fase 1 — HECHO en PU_LAB:** contrato CLI local v1.0 (`apu_headless`) —
  `C:\Pontem_dev\PU_LAB\src\apu_headless.py`,
  `C:\Pontem_dev\PU_LAB\docs\CONTRATO_CLI_APU.md` y wrapper `apu_headless.bat`.
- **Fase 2 — HECHO en Presupuestos-excel (pendiente importador en `costeo` y `promover-staging` en `PU_LAB`):**
  cliente seguro `src/staging_client.py` (`PONTEM_STAGING_DB`, tabla `propuesta_costeo`,
  guardrail que impide escribir en `costos_canonico.db`), integración en
  `src/sesion_service.py` y botón de promoción en `app.py` (solo borradores `aprobado`).
- **Fase 3 — HECHO en Presupuestos-excel:** cliente local
  (`src/apu_headless_client.py`), botón **“Completar con Apu”** en `app.py` y
  suite E2E autocontenida (`tests/test_e2e_presupuesto.py`).
- **Fase 4 — BASE IMPLEMENTADA:** cliente de escritorio PySide6
  (`desktop_app.py`, `src/ui_qt/`, `requirements-desktop.txt`, `iniciar_desktop.bat`)
  sobre `src/sesion_service.py`, listo para instalarse con `pip install -r requirements-desktop.txt`.

La secuencia es deliberada: **no se migra el frontend hasta que Apu esté
integrado y el flujo completo esté validado**. Streamlit se queda como
laboratorio de pruebas, no como destino final.

### Fase 1 — Exponer Apu como CLI + API (`apu_headless`)

- El Streamlit de `PU_LAB` (`apps/laboratorio_app.py`) queda como **banco de
  pruebas** para validar generación, revisión y aprobación. No se invierte más
  en su interfaz.
- El contrato vigente es un **CLI local por subproceso + JSON** (sin servidor
  HTTPS ni Streamlit):
  ```text
  otro repo/front end --(subprocess + JSON)--> apu_headless.py --> PU_LAB
  ```
  - **stdout**: un único JSON UTF-8 con `schema_version=1.0`, `comando`, `ok`,
    `exit_code`, `data`, `errores[]`, `advertencias[]`.
  - **stderr**: progreso/diagnóstico del agente (no se parsea como JSON).
  - Soporta `--request-file`/`--request-json` y `--response-file`.
  - Comandos: `info`, `generar`, `normalizar`, `normalizar-lineas`,
    `crear-manual`, `obtener`, `listar`, `validar`, `editar-componentes`,
    `agregar-componentes`, `crear-insumo-faltante`, `resolver-pendiente`,
    `aprobar`, `rechazar`, `exportar-excel`, `importar-excel`, `promover`.
  - **Regla financiera:** ni el LLM ni las respuestas de `generar`/`normalizar`
    exponen precios ni costos unitarios.
- Comandos de referencia (desde `PU_LAB` o con ruta absoluta):
  ```bat
  python C:\Pontem_dev\PU_LAB\src\apu_headless.py info
  python C:\Pontem_dev\PU_LAB\src\apu_headless.py generar --concepto "muro de tablaroca de 1/2 pulgada" --unidad m2 --alcance ambiguo
  python C:\Pontem_dev\PU_LAB\src\apu_headless.py obtener --borrador BR-xxxx
  python C:\Pontem_dev\PU_LAB\src\apu_headless.py aprobar --borrador BR-xxxx --revisado-por "Ing. ..." --aprobado-por "Ing. ..."
  ```
- La integración con este repo se hace por **subproceso + JSON** a través de
  `src/apu_headless_client.py`, no importando `PU_LAB\src` directamente (ambos
  repos usan el nombre `src`). Variables de entorno opcionales:
  `PONTEM_APU_HEADLESS`, `PONTEM_APU_LAB`, `PONTEM_APU_PYTHON`,
  `PONTEM_APU_TIMEOUT`.
- La **API local FastAPI** queda como opción posterior si PySide6 necesita
  desacoplar procesos/streaming; el contrato CLI actual ya permite consumir Apu
  desde cualquier front end local.
- En el contrato v1.0 `promover --confirmar` escribe directo a
  `costos_canonico.db`; por eso **no se expone desde la UI de Presupuestos** y
  se usará únicamente cuando exista el staging SQL de la Fase 2.

### Fase 2 — Staging SQL con la estructura de la canónica

- Crear `costos_staging.db` (ruta configurable con `PONTEM_STAGING_DB`) con el
  **mismo esquema que `costos_canonico.db`**: tablas, vistas, triggers y
  `esquema_meta` (versión actual v1.8). Se parte de un clon/snapshot reciente de
  la canónica.
- Añadir solo una tabla de control, `propuesta_costeo`, con:
  `borrador_codigo`, `clave_concepto`, `accion`, `estado_costeo`
  (`pendiente | aprobada | rechazada | importada`), `aprobado_por_lab`, fechas,
  hash del payload y notas.
- **Solo borradores `aprobado` se escriben al staging**, de forma atómica. La
  promoción desde Apu apunta al staging por defecto; la escritura directa a
  `costos_canonico.db` queda deshabilitada. *(Pendiente: el contrato CLI v1.0
  todavía ofrece `promover --confirmar` contra la canónica; habrá que añadir el
  destino staging o un comando `promover-staging`.)*
- El staging puede llevar conceptos provisionales `PRE-XXXX`, versiones nuevas
  de APU y altas de insumos. Los `insumo_pendiente` sin resolver deben quedar
  bloqueados o viajar con clave provisional marcada para revisión de Costeo.
- **Costeo es el único que importa a la canónica**, con un proceso separado:
  1. revisa propuestas pendientes del staging;
  2. valida versión de esquema, colisiones de claves, unidades, cantidades,
     PU calculado en vistas y outliers;
  3. aprueba o rechaza y hace el merge transaccional a `costos_canonico.db`;
  4. registra la aprobación y marca la propuesta como `importada`.
- El merge se hace **por claves naturales** (`conceptos.clave`,
  `insumos.clave`, `cuadrillas.clave`, `equipos.clave`,
  `apus.codigo`/`concepto_id + version`), nunca copiando IDs entre bases.
- El staging es una bandeja de propuestas, no una fuente de verdad.

### Fase 3 — Integrar Apu en el Streamlit actual de Presupuestos

- **Implementación inicial en curso:** sin migrar todavía la UI de este repo.
  En la pestaña **Revisión**, para la fila seleccionada (destacado si está
  `sin_match` o con PU $0) existe el botón **“Completar con Apu”**.
- Al pulsarlo se invoca `src/apu_headless_client.py` → `apu_headless`:
  descripción, unidad, alcance y clave opcional. Apu crea el borrador y
  devuelve `borrador_codigo` y la clave provisional `PRE-XXXX`.
- El diálogo permite además: ver componentes/alertas/supuestos, editar la
  matriz (`editar-componentes`), normalizar insumos (`normalizar`),
  crear insumos faltantes (`crear-insumo-faltante`), validar, exportar Excel,
  aprobar o rechazar el borrador.
- La relación `token → borrador_codigo` se conserva en la sesión y se muestra
  el estado (`borrador_ia → en_revision → aprobado`). La UI no aplica precios
  del borrador ni escribe en la canónica; cuando exista staging, el estado se
  ampliará a `en_staging → en_canonica`.
- Una vez que Costeo importa el APU a la canónica, la siguiente carga del
  catálogo vivo lo encuentra automáticamente. Hasta entonces sigue siendo una
  propuesta en staging (puede mostrarse como PU local temporal claramente
  etiquetado, sin confundirlo con el oficial).
- Validación de la fase: concepto real sin match → borrador Apu → aprobación →
  staging → importación de prueba en una copia de la canónica → siguiente
  presupuesto lo encuentra.

### Fase 4 — Migrar el frontend a PySide6

- Se hace **solo después** de que Apu esté integrado y la Fase 3 esté validada.
- Cliente de escritorio **PySide6** que consume la misma FastAPI (o la misma
  capa de servicios, sin duplicar lógica de negocio):
  - cola de solicitudes/borradores con estados;
  - matriz de APU editable con `QTableView` + `QAbstractTableModel`;
  - alertas, supuestos, diffs y guardrails;
  - aprobar/rechazar y promover a staging;
  - progreso de tareas LLM en segundo plano con `QThread`/señales Qt.
- El CLI y la API se conservan como contrato y automatización; las pruebas de
  UI se hacen con `pytest-qt`/QtTest en modo offscreen y el empaquetado con
  PyInstaller/Nuitka.
- Streamlit queda como prototipo/laboratorio histórico, no como aplicación
  de producción.

### Reglas de arquitectura para estas fases

- `laboratorio_apu.db`: estado operativo del laboratorio (borradores, revisión,
  correcciones, bitácora).
- `canonico_lab.db` / `costos_canonico.db`: lectura de referencia y consumo;
  nunca escritura desde la UI de Presupuestos.
- `costos_staging.db`: propuestas aprobadas esperando verificación de Costeo.
- `costos_canonico.db`: solo la escribe el importador de Costeo.
- Un mismo núcleo y contrato de servicios para CLI, FastAPI, Streamlit de
  pruebas y PySide6.