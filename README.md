# Carpeta de equipos

App web de Salva Energy para guardar equipos y materiales solares por carpetas: inversores, paneles, tableros, protecciones, cables, baterías y estructura. Cada ficha lleva marca, referencia, notas, archivos y un enlace, y el buscador revisa todas las carpetas.

- `index.html`: la app.
- `sharepoint.js`: inicio de sesión con Microsoft 365 y guardado en SharePoint.

## Dónde se guarda
En la biblioteca de documentos de `salvaenergy.sharepoint.com`, carpeta **Carpeta de equipos**: las fichas en `datos.json` y los adjuntos en `Archivos/`. El repositorio no contiene datos. Solo entran cuentas de la empresa con permiso de edición en ese sitio.

## Publicar
GitHub Pages desde la rama `main`, carpeta raíz. El inicio de sesión usa la dirección de retorno de `generador-preventas/auth.html`; si ese repositorio se elimina, hay que registrar otra en Microsoft Entra y cambiarla en `sharepoint.js`.
