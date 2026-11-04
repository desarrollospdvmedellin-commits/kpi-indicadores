# Indicadores KPI · Centro de Servicio PDV Medellín

Tablero de indicadores del centro de servicio de Incolmotos Yamaha (PDV Medellín). Incluye promesa de entrega, ingresos, facturación, TEMO y eficiencia, presupuesto, PYG y NPS.

- Página: GitHub Pages (`index.html`).
- Datos: Google Sheets a través de Apps Script (`apps-script/Codigo.gs`). La URL de la aplicación web va en `config.js`.
- Cálculos: `engine.js`. Aplica las reglas acordadas para cada base.

## Carga mensual
En la pestaña **Cargar mes** se suben estas 5 bases:
1. Base PDV (incolmotos_pdvs).
2. Detalle de Facturación y Consumos por Técnico.
3. Facturación Servicio Técnico sin IVA.
4. Horas disponibles de técnicos.
5. Service Item List IY (alistamientos).

Después se oprime **Calcular**, se revisa el resultado y se oprime **Guardar mes**.

## Primera vez
Con la hoja de Google Sheets vacía, el tablero ofrece un botón para cargar las metas, el personal y el histórico de enero a octubre de 2026 (`datos-iniciales.json`).
