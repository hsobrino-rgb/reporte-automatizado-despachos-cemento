# Instalación (unos pasos, una sola vez)

1. Con tu cuenta de Pacasmayo abre https://script.google.com y crea un **Nuevo proyecto**. Nómbralo "Reporte de Despachos".
2. En **Configuración del proyecto**, pon la zona horaria en **Lima (GMT-05:00)**.
3. En el editor crea estos tres archivos y pega el contenido de cada uno (borra antes lo que traigan):
   - Secuencia de comandos `Codigo` <- Codigo.gs
   - Secuencia de comandos `Logos` <- Logos.gs
   - HTML `Pagina` <- Pagina.html (el nombre debe ser exacto, con P mayúscula)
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
- **Registro**: una fila por dato, lista para tablas dinámicas. Filtra Estado = VIGENTE.
- **Reportes**: un renglón por envío. Los reemplazados quedan como ANULADO.
- **PDF**: carpeta del mes, un archivo por fecha, se actualiza con cada envío.

## Cambios
- Tipos de cemento, mangas, frentes, causas o ubicaciones: pestaña **Listas**.
- PIN, pesos, saldo inicial y días permitidos: pestaña **Config**.
- Para anular un envío: escribe ANULADO en la columna Estado de **Reportes** y ejecuta `rehacerReportes`.
  Anúlalo también en **Registro** si usas esa pestaña para tablas dinámicas.
- Si cambias el código: Implementar > Gestionar implementaciones > Editar > Nueva versión (conserva el enlace).

Si no aparece "Cualquier usuario", el administrador de Google Workspace lo tiene bloqueado: pídele habilitarlo.
