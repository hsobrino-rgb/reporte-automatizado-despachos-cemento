# Instalación (una sola vez)

1. Con tu cuenta de Pacasmayo abre https://script.google.com y crea un **Nuevo proyecto**. Nómbralo "Reporte de Despachos".
2. En **Configuración del proyecto**, pon la zona horaria en **Lima (GMT-05:00)**.
3. Borra lo que trae `Código.gs`, pega **todo** el contenido de `Instalador_un_solo_archivo.gs` y guarda.
4. Elige la función **configurar** y pulsa **Ejecutar**. Acepta los permisos.
   El registro de ejecución muestra la carpeta de Drive, la hoja de registro y el **PIN**.
5. Abre la hoja, pestaña **Config**. El **Peso bolsón 083 (TM)** viene en 1,55 (punto medio de 1,4 a 1,7);
   cámbialo por el promedio real de balanza cuando lo tengas.
6. **Implementar > Nueva implementación > Aplicación web**
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
7. Envía al personal de Manpower el enlace que termina en `/exec` y, por separado, el PIN.

No hace falta compartirles la hoja ni la carpeta.

## Uso diario
- **Resumen diario**: totales por fecha y saldo de reproceso acumulado.
- **Por turno**: producción, stock y despacho calculado de cada turno, para comparar turnos.
  Despacho = stock al iniciar + producción - reproceso generado - stock que recibe el turno siguiente.
  Queda pendiente hasta que el turno siguiente reporte su conteo. Si sale negativo, revisa los conteos.
- **Registro**: una fila por dato, lista para tablas dinámicas. Filtra Estado = VIGENTE.
  No sumes las filas de Stock: son conteos. Para el stock usa Resumen diario o Por turno.
- **Reportes**: un renglón por envío. Los reemplazados quedan como ANULADO.
- **Fotos**: una fila por foto de orden y limpieza, con su enlace. Los archivos están en la carpeta del mes, en `Fotos`.
- **PDF**: carpeta del mes, un archivo por fecha, se actualiza con cada envío.

## Cambios
- Tipos de cemento, mangas, frentes, causas, ubicaciones o frentes de limpieza: pestaña **Listas**.
- PIN, pesos, saldo inicial y días permitidos: pestaña **Config**.
- Para anular un envío: escribe ANULADO en la columna Estado de **Reportes** y ejecuta `rehacerReportes`.
  Anúlalo también en **Registro** si usas esa pestaña para tablas dinámicas.
- Para editar el código usa `Codigo.gs`, `Logos.gs` y `Pagina.html`, ejecuta `node construir.js` y vuelve a pegar el instalador.
- Después de pegar código nuevo: Implementar > Gestionar implementaciones > Editar > Nueva versión (conserva el enlace).
  Ejecuta también `configurar`: agrega a tu hoja las columnas y pestañas nuevas sin borrar nada.

Si no aparece "Cualquier usuario", el administrador de Google Workspace lo tiene bloqueado: pídele habilitarlo.
