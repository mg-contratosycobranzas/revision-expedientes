# Pendiente de firma: botón 📥 Reenviarme lo enviado hoy

- Archivo NUEVO: `apps-script/Reenvio.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar): `avisosReenviarHoy(token)` manda solo a la administradora una copia de los resúmenes que salieron hoy (vendedores, jefes, gerencia según AVISOS_CORREO), con Excel y PDF, agrupados de 5 en 5 y una vez por día.
- Portal: `index.html` (botón en 🚀 Enviar ahora) y `sw.js` → `mg-v116`.

Pasos: firmar manifest (Reenvio.gs nuevo), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
