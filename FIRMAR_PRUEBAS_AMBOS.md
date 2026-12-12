# Firmar: Avisos.gs · pruebas a ambos correos

Cambio en `apps-script/Avisos.gs`:
- Configuración nueva `pruebaAmbos` (sí/no) y `pruebaOtro` (correos extra; por defecto contratosycobranzas.mg@gmail.com),
  guardadas en `avisosGuardar`.
- `avisosPrueba(token, tipo, op)`: si está activado, la prueba sale a tu correo de Accesos y además a los correos extra.
  `op` = { ambos, otro } lo manda el portal con lo que está marcado en pantalla (no hace falta Guardar antes).
  Sin `op` usa lo guardado. No cambia ningún aviso real (vendedores, jefes, copias).

El portal (index.html, sw v106) va en la misma rama y se publica después de firmar.

Pasos: firmar Avisos.gs (actualizar manifest.json), subir al motor, unir a main y quitar este archivo.
