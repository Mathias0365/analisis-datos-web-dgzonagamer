# Análisis de Datos Web — DGZONAGAMER

Proyecto académico de Inteligencia de Negocio / Análisis de Datos Web sobre la
página DGZONAGAMER, basado en métricas reales extraídas de **Google Analytics 4 (GA4)**
y **PageSpeed Insights**.

## Contenido

- `01_Documentos/` — informe final, estructura del proyecto y métricas por semana.
- `02_Evidencias/` — capturas de pantalla de los dashboards/evidencias.
- `03_Reportes_GA4/` — scripts de consulta y graficado de GA4:
  - `consulta_ga4.py` — consulta métricas y dimensiones a la propiedad GA4.
  - `graficos_ga4.py` — genera los gráficos PNG (`graficos/`).
  - `build_informe.py` — construye el informe Word con las tablas reales.
  - `_psi_evidencia.py` — genera la tarjeta de evidencia de Core Web Vitals.
- `04_Presentacion/` — exposición final y recursos de la presentación.

## Nota sobre los datos

Los números del informe corresponden a consultas reales a la propiedad GA4
`536370367`. Para regenerar los reportes se requieren credenciales de acceso a
Google Analytics (cuenta de servicio) y el archivo `reporte_ga4.xlsx` resultante
de la consulta, los cuales no se incluyen por privacidad.

## Dependencias

```bash
pip install pandas google-analytics-data matplotlib python-docx
```
