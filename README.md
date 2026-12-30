# Indicadores KPI · Centro de Servicio PDV Medellín

Tablero de indicadores del centro de servicio de Incolmotos Yamaha (PDV Medellín). Incluye promesa de entrega, ingresos, facturación, TEMO y eficiencia, presupuesto, PYG y NPS.

- Página: GitHub Pages (`index.html`).
- Datos: Google Sheets a través de Apps Script (`apps-script/Codigo.gs`). La URL de la aplicación web va en `config.js`.
- Cálculos: `engine.js`. Aplica las reglas acordadas para cada base.

## Carga mensual
En la pestaña **Cargar mes** se suben estas bases:
1. Base PDV (incolmotos_pdvs).
2. Detalle de Facturación y Consumos por Técnico.
3. Facturación Servicio Técnico sin IVA.
4. Horas disponibles de técnicos.
5. Service Item List IY (alistamientos).
6. Base de datos de comisión (solo para la pestaña Comisiones). Si el mes ya está guardado, se puede subir sola.

Después se oprime **Calcular**, se revisa el resultado y se oprime **Guardar mes**.

## Informe final
La pestaña **Informe final** suma los meses cargados y los compara con el presupuesto de enero a diciembre: ingresos, mano de obra, repuestos y facturación total. También resume facturación e ingresos por servicio, eficiencia, TEMO, promesa, NPS y utilidad bruta. Se actualiza sola al guardar un mes. Mientras falten meses, avisa cuáles y muestra además el cumplimiento a la fecha.

## Comisiones
La pestaña **Comisiones** calcula la comisión mensual de técnicos, recepción y supervisor, y la descarga en Excel con fórmulas. No pide archivos: usa los que se subieron en **Cargar mes**. Las reglas están en `comision.js` y la pantalla en `comision-ui.js`.

Las comisiones por persona no se guardan en Google Sheets ni en este repositorio, porque ambos son de lectura pública. El resumen de las bases, las categorías y los valores quedan en el navegador. Las categorías se modifican en la tabla **Categorías del personal**; para usar otro computador se traen de la hoja "Informacion tecnicos" del último Excel descargado.

## Primera vez
Con la hoja de Google Sheets vacía, el tablero ofrece un botón para cargar las metas, el personal y el histórico de enero a octubre de 2026 (`datos-iniciales.json`).

## Descargar Excel
El botón **Descargar Excel** entrega el informe con el mismo formato del Excel oficial: parte de `plantilla/KPI_PDV_2026.xlsx` (mismas hojas, fórmulas y gráficos) y escribe en sus celdas de datos los meses calculados desde las bases (septiembre en adelante) y el NPS. Enero–agosto quedan como están en la plantilla. Excel recalcula todo al abrir el archivo. La lógica está en `plantilla.js`.

Si cambias el formato del informe, reemplaza `plantilla/KPI_PDV_2026.xlsx` por el nuevo archivo, sin mover las filas de cada mes.
