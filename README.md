# Carpeta de equipos

Explorador de archivos de Salva Energy para equipos solares: carpetas y subcarpetas, subir, abrir, renombrar, mover, descargar, eliminar y buscar dentro de los documentos.

- `index.html`: la app.
- `sharepoint.js`: inicio de sesión con Microsoft 365, archivos y lectura del contenido.

## Dónde se guarda
En SharePoint, en el sitio donde están las demás listas de la app:

- Biblioteca **Carpeta Equipos Archivos**: los archivos, en carpetas reales. Una carpeta nueva creada allí sale sola en la app.
- Lista **Carpeta Equipos**: las palabras de cada archivo, para el buscador. No hay que editarla; si se borra una fila, la app vuelve a leer ese archivo.

El repositorio no contiene archivos ni datos. Entran las cuentas de la empresa con permiso en esa biblioteca, normalmente sin escribir nada, con la sesión de Microsoft abierta en el navegador.

## Buscador
Al subir un archivo, el navegador lee su contenido (PDF; Word, Excel y PowerPoint, también `.doc`, `.xls` y `.ppt`; texto e imágenes). En los PDF lee primero el texto y después, página por página y sin límite, los escaneos y las imágenes grandes; si se cierra la app, sigue donde iba la próxima vez. Los archivos puestos directo en SharePoint se leen la próxima vez que alguien con permiso de edición abra la app. Los equivalentes español-inglés están en `IGUAL`, en `index.html`.

## Conexión
App en Entra ID: `Generador de preventas solares`, permiso delegado `Sites.ReadWrite.All` con consentimiento de administrador. El inicio de sesión usa la dirección de retorno de `generador-preventas/auth.html`; si ese repositorio se elimina, hay que registrar otra y cambiarla en `sharepoint.js`.
