# reporte-automatizado-despachos-cemento

Formulario web en Google Apps Script para que el personal contratista registre por turno los despachos de cemento
(granel y bombona), la producción de big bag, su stock en APT, los reprocesos y el personal. Guarda los datos en Google Sheets y
genera un PDF diario en Google Drive.

- `Codigo.gs`, `Logos.gs`, `Pagina.html`: el proyecto de Apps Script.
- `Imagenes.gs`: banners del formulario, generados desde `imagenes/`.
- `INSTALACION.md`: instalación y uso.
- `Instalador_un_solo_archivo.gs`: lo mismo en un solo archivo para pegar. Lo genera `node construir.js`.
- `ejemplos/`: demo que funciona sin Google, vista del formulario y PDF con datos ficticios.
- `pruebas/`: pruebas automáticas fuera de Google (`simulador.js` para la página y `formulario.js` para el formulario).

El PIN de acceso se genera al instalar y vive en la hoja de Google. No lo guardes en este repositorio.
