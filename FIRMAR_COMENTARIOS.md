# Pendiente de firma: "Comentario para el vendedor" también por correo

- Archivo NUEVO: `apps-script/Comentarios.gs` (agregarlo a `archivos` en `apps-script/manifest.json` y firmar): `comentarioAviso(token, id, texto)` envía al vendedor el comentario con copia a las copias del aviso de revisión y a quien escribió.
- Portal: `index.html` (después de guardar la ficha o la revisión con comentario, llama a `comentarioAviso`) y `sw.js` → `mg-v112`.

Pasos: firmar manifest (Comentarios.gs nuevo), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
