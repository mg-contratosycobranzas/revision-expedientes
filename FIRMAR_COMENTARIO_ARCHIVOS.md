# Pendiente de firma: 💬 comentario para el vendedor con archivos (imagen, PDF, Word, Excel)

- `apps-script/Comentarios.gs`: `comentarioAviso` acepta hasta 5 archivos (imagen, PDF, Word, Excel, CSV; 8 MB c/u y 15 MB en total). Van adjuntos al correo (la primera imagen también dentro del correo) y quedan copiados en la carpeta privada de Drive.
- Portal: `index.html` (botón 📎 Adjuntar archivo con selección múltiple y recuadro para soltar archivos) y `sw.js` → `mg-v121`.

Pasos: firmar manifest (Comentarios.gs), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo. Luego, en el portal: 👥 Accesos → 🛠️ Actualizar sistema.
