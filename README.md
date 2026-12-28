# Cierre de caja · Los Halcones

Página para controlar y cerrar la caja de cada día. Junta los reportes de ventas de Cuántico con el resumen de MercadoPago y guarda los cierres en un Google Sheet.

- **Página:** `index.html`, `app.js` (cálculos y pantallas), `nube.js` (guardado en línea), `estilos.css`.
- **Sheet:** `apps-script/Code.gs`, que se pega en Extensiones > Apps Script del Sheet.
- **`config.js`:** dirección de la aplicación web de Apps Script.

Este repositorio es público. **No subir nunca** reportes, respaldos, datos de clientes ni la clave de ingreso.

## Conectar el Sheet

1. En el Sheet, abrir **Extensiones > Apps Script**, borrar lo que haya, pegar `apps-script/Code.gs` y guardar.
2. Volver al Sheet y recargarlo. Aparece el menú **Cierre de caja**. Elegir **Definir la clave**, aceptar los permisos y, si no apareció el cuadro, volver a elegirlo.
3. En Apps Script, **Implementar > Nueva implementación > Aplicación web**. Ejecutar como: **Yo**. Quién tiene acceso: **Cualquier persona**.
4. Copiar la URL que termina en `/exec` en `config.js`.

Para actualizar `Code.gs` sin que cambie la URL: **Implementar > Administrar implementaciones > Editar > Versión: Nueva versión**.

## Seguridad

La clave se controla en Google, no en la página: sin ella, el Sheet no entrega datos. Después de 10 claves equivocadas se frenan los ingresos por 15 minutos. Cambiar la clave desde el menú corta todos los ingresos abiertos. Quien puede editar el Sheet ve los datos y puede cambiar la clave.

## Librerías

SheetJS 0.18.5 y pdf.js 3.11.174, las dos con licencia Apache 2.0, en `lib/`.
