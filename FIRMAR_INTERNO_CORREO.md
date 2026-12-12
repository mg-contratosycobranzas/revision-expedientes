# Firmar: Interno.gs · alerta por correo

Cambio en `apps-script/Interno.gs`:
- Al guardar la nota INTERNO (SBS) con texto nuevo o cambiado, se envía una alerta por correo a
  `INT_ALERTA` (mvalles@grupomg.pe, cjibaja@grupomg.pe). Al borrar la nota no se envía nada.
- Si el correo falla, la nota igual se guarda y queda `SBS_INTERNO_CORREO_ERROR` en LOG_WEB.
- Usa `expRef_` (Avisos.gs) para identificar el expediente si existe.

Pasos: firmar Interno.gs (actualizar manifest.json), subir al motor, unir a main.
