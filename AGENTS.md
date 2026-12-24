# AGENTS.md — Reglas del repositorio Presupuestos-excel

Guía obligatoria para agentes de código y LLMs que trabajen en este repo.

## 1. Reglas de arquitectura (invariantes)

1. **BD canónica solo lectura (`?mode=ro`)**:
   - `C:\Pontem_dev\costeo\costos_canonico.db` se consulta únicamente por vistas públicas (`v_concepto_publicado`, `v_concepto_pu`, `v_apu_resumen`, `v_apu_linea_costo`).
   - **Nunca** escribir en la BD canónica ni leer tablas internas.
   - El retorno a Costeo solo ocurre vía propuestas JSON locales (`src/retorno_costeo.py`) o futuro staging SQL (`costos_staging.db`).
2. **Integración con `PU_LAB` (`Apu`)**:
   - Nunca importar `PU_LAB/src` directamente (ambos repos usan el paquete `src`).
   - Invocar únicamente vía `src/apu_headless_client.py` (subproceso + JSON, contrato CLI v1.0).
   - **Nunca** invocar `promover --confirmar` desde la UI de Presupuestos.
3. **Convención financiera única (B-28)**:
   - Cada hoja **APU** integra `Costo Directo → Indirectos (Variables!B12+B13) → Financiamiento (Variables!B14) → Utilidad (Variables!B15) → PU DE VENTA`.
   - La hoja **Presupuesto** suma los importes (`Cantidad × PU integrado`) en `SUBTOTAL (SIN IVA)` y aplica `IVA (Variables!B18)` una sola vez hasta `GRAN TOTAL (IVA INCLUIDO)`. Nunca volver a cobrar indirectos ni utilidad al pie de `Presupuesto`.
   - `src/workbench.py`, `src/constructor.py` y `src/validador.py` deben mantenerse sincronizados en esta fórmula.
4. **PDF entregable al cliente (B-29)**:
   - `src/pdf_export.py` solo incluye `Portada`, `Presupuesto` y hojas `APU_*`. Nunca incluir `Revision`, `Explosion`, `Insumos`, `Cuadrillas` ni `Variables`.
   - Toda llamada Excel COM (`win32com`) debe envolverse en `pythoncom.CoInitialize()` / `CoUninitialize()`.
5. **Política fija de coincidencia e IA (B-23, B-33)**:
   - Umbrales fijos no configurables: `UMBRAL_CONFIRMADO = 75`, `UMBRAL_PREFERENTE = 65`, `PISO_BUSQUEDA = 35`, `CONFIANZA_MIN_IA = 0.60`, `CONFIANZA_OBJETIVO_IA = 0.75`. No exponer sliders ni perillas de umbral.
   - **Nunca** enviar `precio_unitario` ni costos internos al LLM (`_payload_candidato` en `src/llm.py`).
   - **Nunca** auto-aplicar candidatos de otra unidad o con `dimensiones == "distintas"`.
   - No meter palabras de alcance (`suministro`, `colocacion`, `instalacion`) en `STOPWORDS` de `src/matcher.py`.
6. **Tokens únicos y seguridad**:
   - Identificar filas de entrada por token único (`id`, `id#2`…) en `workbench.py`, `constructor.py` y `llm.py` para evitar colisiones con `id_entrada` repetidos (B-32).
   - Neutralizar textos libres en Excel con `sanitizar_texto_excel` (`src/estilos.py`) para evitar inyección de fórmulas (`=`, `+`, `-`, `@`) sin tocar fórmulas intencionales (B-38).
   - Nunca imprimir ni versionar `.env`, `secrets.env` ni `.secrets/`.
7. **Identidad visual (`VisualDNA`)**:
   - No hardcodear colores, razón social, RFC, domicilio ni firmante en `src/constructor.py`; consumir `self.dna` (`src/visual_dna/`).

## 2. Verificación antes de cerrar cambios

- Compilar módulos: `python -m compileall -q src presupuestar.py app.py generar_plantilla.py`
- Ejecutar suite de pruebas autocontenida: `python tests/run_all.py`
- Actualizar `docs/BACKLOG.md` al cerrar o abrir ítems.
