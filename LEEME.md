# Tareas de medidores: puesta en marcha

Sistema independiente del de relevamiento libre: usa su propia planilla de Google y su propio repositorio.

1. Planilla nueva en Google Sheets > Extensiones > Apps Script. Pegar `Code.gs`, cambiar las dos claves
   (CLAVE_CAMPO para los operarios, CLAVE_PANEL para quien asigna), guardar. El script crea solo las hojas
   Tareas, Relevamientos y Usuarios.
2. Implementar > Nueva implementación > Aplicación web (Ejecutar como: Yo, Acceso: Cualquier usuario). Copiar la URL /exec.
   Si ya tenías una implementación: Administrar implementaciones > lápiz > Nueva versión > Implementar.
3. En `config.js` pegar esa URL.
4. Subir todos los archivos a un repositorio de GitHub con Pages activado.
5. Operarios: abren `.../index.html`, instalan la app y se registran con un nombre, un PIN (4 a 8 números) y la clave de campo.
   Desde ese momento aparecen en la pestaña "Usuarios" del panel.
6. Panel (`.../panel.html`, pide la clave del panel): Importar Excel, seleccionar tareas, elegir el operario en el desplegable
   y tocar "Asignar seleccionadas". Métricas en `.../metricas.html`.
