# Tareas de medidores: puesta en marcha

Es un sistema NUEVO e independiente del anterior: usa su propia planilla de Google y su propio repositorio.

1. Planilla nueva en Google Sheets > Extensiones > Apps Script. Pegar `Code.gs`, cambiar las dos claves
   (CLAVE_CAMPO para los operarios, CLAVE_PANEL para quien asigna), guardar.
2. Implementar > Nueva implementación > Aplicación web (Ejecutar como: Yo, Acceso: Cualquier usuario). Copiar la URL /exec.
3. En `config.js` pegar esa URL.
4. Subir todos los archivos a un repositorio nuevo de GitHub y activar Pages.
5. Panel: `.../panel.html`. Pide la clave del panel. Botón "Importar Excel" para cargar las tareas, luego seleccionarlas y asignarlas por nombre.
6. App de campo: `.../index.html`, instalar desde Chrome. En el engranaje carga su nombre (igual al de la asignación) y la clave de campo.
