# Pendiente de firma: 🎉 felicitación automática cuando la venta queda completa

- Archivo NUEVO: `apps-script/Felicita.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar): tarea cada 10 min (`felicitaTick`) que detecta ventas que pasan a COMPLETO y felicita al vendedor (cc jefe opcional y copias), con su avance del cierre y el puesto de su equipo; `felicitaConfig`, `felicitaGuardar`, `felicitaPrueba`.
- `apps-script/Revisados.gs`: si la felicitación está activa, no manda además "aprobada" por la misma venta completa.
- Portal: `index.html` (sección 🎉 en Avisos por correo) y `sw.js` → `mg-v123`.

Pasos: firmar manifest (Felicita.gs nuevo + Revisados.gs), subirlos al motor "Ventas MG API", unir la rama a `main` y borrar este archivo. Luego, en el portal: 👥 Accesos → 🛠️ Actualizar sistema.
