# Pendiente de firma: aviso "No responder" en todos los correos automáticos

- Archivos modificados: `apps-script/Avisos.gs` (nuevo `aviNR_`: remitente «Contratos y Cobranzas MG · No responder», replyTo a la copia fija, recuadro 📵 y línea en texto plano), `Etapas.gs`, `Resumenes.gs`, `Revisados.gs`, `Interno.gs` (sus `MailApp.sendEmail` pasan por `aviNR_`).
- Sin cambios en el portal.

Pasos: firmar manifest con los 5 archivos, subirlos al motor "Ventas MG API", unir la rama a `main` y borrar este archivo.
