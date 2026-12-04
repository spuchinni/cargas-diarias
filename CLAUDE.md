# Gestión de Cargas

- Antes de cada commit que cambie la app (`index.html`, `css/`, `js/`), correr `node herramientas/nueva-version.cjs`:
  actualiza `js/version.js` y `version.json`, y así a los usuarios les aparece el aviso "Hay una versión nueva" con el botón Actualizar.
- Probar las pantallas: `node herramientas/probar-pantallas.cjs <Planilla_HR.xlsx> <carpeta-capturas>` (modo demo).
- La macro `herramientas/diario/CargasDiarias.bas` copia el cruce de `js/cruce.js` y `js/reporte.js`: si cambia el visado, cambiarlo en los dos.
