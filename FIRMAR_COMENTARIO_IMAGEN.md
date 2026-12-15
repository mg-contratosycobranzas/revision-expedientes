# Pendiente de firma: 💬 comentario para el vendedor con imagen y emojis

- `apps-script/Comentarios.gs`: `comentarioAviso(token, id, texto, img)` acepta una imagen opcional (hasta 4 MB): va dentro del correo y adjunta, y queda copia privada en la carpeta de Drive "Comentarios a vendedores - imágenes".
- Portal: `index.html` (barra de emojis y botón 📷 Adjuntar imagen bajo el comentario; en el portal queda la nota "📎 imagen enviada por correo") y `sw.js` → `mg-v120`.

Pasos: firmar manifest (Comentarios.gs), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo. Luego, en el portal: 👥 Accesos → 🛠️ Actualizar sistema.
