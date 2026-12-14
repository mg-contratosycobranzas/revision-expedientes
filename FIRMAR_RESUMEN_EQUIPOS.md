# Pendiente de firma: Resumen diario para Contratos por equipo de ventas (Excel + PDF)

- Archivo NUEVO: `apps-script/ResumenContratos.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar).
- `apps-script/Avisos.gs`: `aviResumen_` usa `rcoArmar_`; el resumen se envía con adjuntos; nueva prueba `avisosPrueba(token,'CONTRATOS')`.
- Portal: `index.html` (botón "📨 Prueba: resumen para Contratos") y `sw.js` → `mg-v111`.

Pasos: firmar manifest (ResumenContratos.gs nuevo + Avisos.gs), subirlos al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
