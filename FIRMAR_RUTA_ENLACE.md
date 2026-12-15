# Pendiente de firma: 🔗 enlazar files con el EXP que ya está en BASE MAESTRA

- Archivo NUEVO: `apps-script/RutaEnlace.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar): `rutaSugerirExp` (sugiere el EXP por proyecto + unidad + cliente, o DNI) y `rutaEnlazar` (PR → VALIDADO con ese EXP, sin escribir en BASE MAESTRA; queda en RUTA_LOG).
- Portal: `index.html` (Files para validar: aviso por file, botón por file y "Enlazar los N") y `sw.js` → `mg-v118`.

Pasos: firmar manifest (RutaEnlace.gs nuevo), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
