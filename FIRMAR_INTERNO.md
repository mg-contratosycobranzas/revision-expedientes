Firma la actualización del motor que está en la rama `interno-sbs-pendiente-firma` del repo mg-contratosycobranzas/revision-expedientes.

- Archivo nuevo: `apps-script/Interno.gs` (sha256 7568ee7919b7dbc952ecc81cccd6b7b84a7b4adfa964c1289a982a1828055e6d)
- Agrégalo a `archivos` y `sha256` de `apps-script/manifest.json`, versión **2026.12.01-2**, notas: "SBS: columna INTERNO (no comercial) en la ficha".
- Qué hace: agrega `sbsInternoVer` y `sbsInternoGuardar` a API_PUBLICA (`sbsInternoVer` también a SOLO_LECTURA).
  - Ubica la columna INTERNO de la hoja SBS por su título en la fila 5.
  - Solo ADMIN o quien puede editar SBS (`puedeArea_(u, "SBS", "edit")`), y nunca roles comerciales. Además exige acceso al expediente.
  - Guarda texto de máx. 500 caracteres, sin pisar fórmulas, con LockService, y deja el cambio en LOG_WEB.
- Revisa el código, firma el manifest, haz commit en esa misma rama e instala en el motor (👥 Accesos → 🛠️ Actualizar sistema).
