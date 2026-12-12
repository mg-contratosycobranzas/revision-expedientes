# Firmar: Avisos.gs · resumen a jefes con tarjeta del equipo y PDF

Cambio en `apps-script/Avisos.gs` (solo el resumen para jefes, `aviJefes_`):
- Arriba del correo, tarjeta del equipo como en el portal: "Equipo X · n/m ventas completas", barra y conteo
  (funciones nuevas `aviConteo_` y `aviTarjeta_`).
- Nuevo adjunto PDF "Observaciones <jefe> - <cierre>.pdf" (`aviPdf_`): por vendedor, cada venta con la
  observación completa de SBS y de Cierre y su plazo. Se suma al Excel que ya se enviaba.
- Si el PDF falla, el correo sale igual con el Excel.
- No cambia cuándo se envía ni a quién (configuración actual de Avisos por correo).

Pasos: firmar Avisos.gs (actualizar manifest.json), subir al motor, unir a main y quitar este archivo.
