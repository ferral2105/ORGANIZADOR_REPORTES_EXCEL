# Organizador de Reportes Excel (Estructura de Dos Hojas)

Aplicación visual para reorganizar reportes Excel en formato institucional **sin alterar el reporte original** y **sin conocimientos de programación ni edición de archivos JSON**.

## Estructura obligatoria del archivo generado (`REPORTE_ORGANIZADO.xlsx`)

1. **HOJA 1: `ORIGINAL`**
   - Copia íntegra e intacta del archivo cargado por el usuario.
   - Mantiene todos los registros, todas las columnas, encabezados originales, orden original, valores, códigos (con ceros a la izquierda), fechas, fórmulas y formatos.
2. **HOJA 2: `REPORTE FINAL`**
   - Contiene únicamente las columnas seleccionadas por el usuario en el orden definido.
   - Aplica encabezados institucionales propuestos o personalizados.
   - Soporta encabezados agrupados y subencabezados (por ejemplo: `UBICACIÓN GEOGRÁFICA DEL PROYECTO` → `DEPARTAMENTO`, `PROVINCIA`, `DISTRITO`).
   - Aplica formato institucional configurable (estilos Llamkasun Verde/Azul, Azul Ejecutivo o Gris Corporativo, fila opcional de totales `=SUM(...)` y columna opcional `N°`).

## Cómo iniciar la aplicación

- **Opción recomendada (Windows):** Hacer doble clic en `INICIAR_ORGANIZADOR.bat`.
- **Desde terminal:**
  ```powershell
  py app.py
  ```
- Abrir en el navegador: `http://127.0.0.1:5050`

## Funcionalidades principales

- **Formatos de entrada compatibles:** `.xlsx`, `.xls` (binario o SpreadsheetML XML) y `.xml` (Excel 2003 SpreadsheetML y XML tabular de Excel). La exportación siempre se genera en `.xlsx`.
- **Modelo institucional PIR-09 predeterminado:** Al cargar cualquier reporte del sistema, marca automáticamente solo las columnas del modelo institucional en su orden oficial, encabezados finales, agrupación geográfica, formatos y anchos; todas las demás columnas permanecen visibles y desmarcadas.
- **Interfaz visual con casillas de verificación (checkbox):**
  - Muestra la totalidad de encabezados originales detectados (ej. los 146 encabezados), sin ocultar ninguno.
  - Casilla de verificación (`checkbox`) al inicio de cada fila para marcar/desmarcar individualmente qué columnas irán a `REPORTE FINAL`.
  - Diferenciación visual clara entre **Orden institucional**, **Orden original Excel** y **Orden personalizado**.
  - Subir (`▲`), bajar (`▼`), escribir el número de orden directamente o **arrastrar y soltar (`⠿`)** con renumeración automática inmediata.
  - Recuperar el modelo institucional completo con un clic (`↺ Recuperar orden predeterminado`).
- **Vista previa en vivo:** Visualiza la Hoja 2 (`REPORTE FINAL`) con encabezados agrupados, orden definitivo y datos reales antes de exportar.
- **Configuraciones persistentes:**
  - Protege el modelo institucional base y permite guardar cualquier orden personalizado como una nueva configuración sin alterar las demás.

## Pruebas obligatorias

Para ejecutar la verificación automática sobre `pruebas/reporte sistema.xlsx` y `pruebas/LISTADO PIR-09 (71 PI).xlsx`:

```powershell
py tests/test_obligatorio.py
```
