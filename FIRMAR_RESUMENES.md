# Firmar: Resumenes.gs (nuevo) + Avisos.gs · resúmenes con Excel y PDF

Archivos del motor:
- `apps-script/Resumenes.gs` (NUEVO, agregarlo a `archivos` del manifest):
  - Generador .xlsx copiado del portal (avxZip/avxHoja/avxLibro; sin Drive): Ventas · Observaciones pendientes · Resumen.
  - Resumen para VENDEDOR (`resVendedores_`), adjuntos del JEFE (`resAdjJefe_`) y GERENCIA / ASISTENTE COMERCIAL (`resGerencia_`), cada uno con Excel + PDF.
  - Mensaje motivador según urgencia (`resMotiva_`): vencido / por vencer (0–2 días) / a tiempo, con indicación de subsanar vía portal y avisar por correo y/o WhatsApp.
  - Envío diario `resEnviar_` (uno por persona y día, anotado en AVISOS_CORREO; si pasa de 4,5 min sigue con `avisosSigue`), prueba `resPrueba_`.
- `apps-script/Avisos.gs`: configuración `vendedores`, `venCopia`, `gerencia`, `gerCopia`; `avisosTick` llama a `resEnviar_`;
  `avisosVista` los incluye; `avisosPrueba` acepta 'VENDEDOR' y 'GERENCIA'; `aviTarjeta_` con título opcional;
  el resumen del jefe usa `resAdjJefe_` (Excel con todas las ventas del equipo) y muestra el mensaje motivador.

Portal: index.html (secciones nuevas y 3 botones de prueba) y sw v107 van en esta rama.

Pasos: firmar Avisos.gs y Resumenes.gs (manifest.json con el archivo nuevo), subir al motor, unir a main y quitar este archivo.
