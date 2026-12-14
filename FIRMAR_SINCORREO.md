# Pendiente de firma: lista de TODOS los usuarios activos sin correo en Avisos por correo

- `apps-script/Avisos.gs`: `avisosConfig` devuelve, además de quienes tienen avisos hoy (📌), a todos los usuarios activos de ACCESO_WEB sin correo (jefes, gerentes, asistentes, cumplimiento…).
- Portal: `index.html` (título "n usuarios sin correo" y marca 📌) y `sw.js` → `mg-v110`.

Pasos: firmar manifest (Avisos.gs), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
