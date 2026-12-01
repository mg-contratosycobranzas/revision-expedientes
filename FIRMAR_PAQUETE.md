Firma la actualización del motor que está en la rama `paquete-continua-pendiente-firma` del repo mg-contratosycobranzas/revision-expedientes.

- Archivo cambiado: `apps-script/Paquete.gs` (sha256 d8296c2fe12870df711d9a7884ea4f9dfe4c177481658bc96aca594b1d6a8239)
- Actualiza su hash en `apps-script/manifest.json`, versión **2026.12.01-1**, notas: "Modo instantáneo: el paquete continúa donde quedó cuando Google está lento".
- Problema que corrige (diagnóstico 1/12): con Google lento (~2.3 s por expediente) el armado se cortaba a los 150 s con 66 de 223 expedientes, no se guardaba y cada consulta empezaba de cero. Nunca terminaba: `paquete` 163 s y `paqVerificar` 198 s.
- Cambios:
  - Lo avanzado se guarda en `paqc_ultimo` (6 h) aunque quede a medias, y la siguiente consulta continúa desde ahí (a los 20 s).
  - Un paquete a medias va con la versión `v~t`, así el portal lo vuelve a pedir.
  - El repaso de 30 min ahora es por expediente: como máximo 15 s por armado, en vez de rehacer todo.
  - Cada armado dura como máximo 60 s (antes 150 s).
  - `paqVerificar` ya no obliga a armar todo de nuevo.
- Simulación (223 expedientes a 2.3 s cada uno): se completa en 9 consultas, con 0 diferencias frente al armado completo. Las pruebas anteriores dan los mismos resultados que con la versión vigente.
- Revisa el código, firma el manifest, haz commit en esa misma rama e instala en el motor (👥 Accesos → 🛠️ Actualizar sistema).
