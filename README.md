# Dashboard de ventas ASICS Perú

Página: https://melissademarzol.github.io/asics-dashboard/ (pide contraseña).

Los datos (ventas, stock, metas, forecast y compra FW26) van **cifrados** dentro de `index.html`; sin la contraseña no se pueden leer.

## Cómo se actualiza
- **Desde la página:** botón "⟳ Actualizar con Excel" → elegir el Excel de POSCOMM (hoja de ventas + hoja `profundidad`). Se actualiza solo en ese navegador; "Descargar HTML actualizado" genera el archivo nuevo (cifrado con la misma contraseña) para subirlo aquí como `index.html`.
- **Desde la línea de comandos:** `ASICS_PW='...' node herramientas/actualizar.js "REPORTE VENTAS POSCOM.xlsx"` y luego commit de `index.html`.

## Datos que no vienen en el Excel
Metas por tienda, forecast y compra FW26 están dentro de los datos cifrados (`cfg`). Las campañas se configuran en `CAMP_CONFIG` dentro de `index.html`.
