# Carpeta de equipos

App web de Salva Energy para guardar equipos y materiales solares por carpetas: inversores, paneles, tableros, protecciones, cables, baterías y estructura. Cada ficha lleva marca, referencia, notas, archivos y un enlace, y el buscador revisa todas las carpetas.

- `index.html`: la app.
- `sharepoint.js`: inicio de sesión con Microsoft 365 y guardado en SharePoint.

## Dónde se guarda
En el sitio de SharePoint donde están las demás listas de la app:

- **Carpeta Equipos**: una fila por ficha.
- **Carpeta Equipos Carpetas**: carpetas y subcarpetas.
- **Carpeta Equipos Archivos**: biblioteca con los adjuntos.

El repositorio no contiene datos. Solo entran cuentas de la empresa con permiso en esas listas.

## Publicar
GitHub Pages desde la rama `main`, carpeta raíz. El inicio de sesión usa la dirección de retorno de `generador-preventas/auth.html`; si ese repositorio se elimina, hay que registrar otra en Microsoft Entra y cambiarla en `sharepoint.js`.
