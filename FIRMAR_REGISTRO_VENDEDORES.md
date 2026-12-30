# Pendiente de firma: lista de VENDEDOR en ① Registro

- `apps-script/Registro.gs`: la lista de VENDEDOR se arma con todos los vendedores vigentes de CATÁLOGOS (tabla viva, fila 91), porque la lista del Sheet llegaba vacía y el portal solo mostraba al vendedor actual. Un dato que no cambia ya no se valida contra la lista.

Pasos: firmar manifest (Registro.gs), subirlo al motor "Ventas MG API", unir la rama a `main` y borrar este archivo. Luego, en el portal: 👥 Accesos → 🛠️ Actualizar sistema.
