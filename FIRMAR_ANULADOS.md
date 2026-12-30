# Pendiente de firma: 🚫 ventas anuladas (lista con motivos) y motivos rápidos

- Archivo NUEVO: `apps-script/Anulados.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar): `anuladosLista(token)`, solo lectura de la hoja ANULADOS para Contratos.
- Portal: `index.html` (botón 🚫 Ventas anuladas en el inicio con filtros por motivo, búsqueda y Excel; motivos rápidos al anular) y `sw.js` → `mg-v125`.

Pasos: firmar manifest (Anulados.gs nuevo), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo. Luego, en el portal: 👥 Accesos → 🛠️ Actualizar sistema.
