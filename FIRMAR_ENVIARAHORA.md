# Pendiente de firma: botones 🚀 Enviar ahora en Avisos por correo

- Archivo NUEVO: `apps-script/EnviarAhora.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar): `avisosEnviarAhora(token, que)` envía ya, a los destinatarios reales, el resumen de Contratos, los resúmenes a vendedores, jefes, gerencia o los recordatorios de plazo; queda anotado con la clave del día para que la tarea programada no lo repita.
- Portal: `index.html` (sección 🚀 Enviar ahora con confirmación) y `sw.js` → `mg-v114`.

Pasos: firmar manifest (EnviarAhora.gs nuevo), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
