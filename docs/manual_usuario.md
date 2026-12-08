# Manual del usuario final

Para quien elabora los documentos (cotizaciones, cartas, constancias y certificados).

## Antes de empezar
1. Abre el libro desde la carpeta de trabajo.
2. Si Excel muestra *Habilitar contenido*, púlsalo (las macros llenan y ajustan el documento).
3. Captura solo en las celdas del panel de captura; las demás tienen fórmulas.
4. Todo lo que escribas se convierte a mayúsculas.

## Flujo general (todos los documentos)
1. Elige o busca al cliente: escribe el nombre comercial en el buscador o elige de la lista. La razón social, el RFC, la dirección y la sucursal se llenan solos.
2. Captura la fecha, el número de pedido y los datos del servicio (las fechas aceptan formatos cortos como `111226`, que se convierte a `11/12/2026`).
3. Captura los equipos: tipo de agente, capacidad y cantidades. Las capacidades disponibles dependen del agente elegido.
4. Revisa la vista previa. La tabla y los párrafos ajustan su altura solos.
5. Pulsa el botón de **Guardar PDF**. El PDF se guarda con nombre automático en la carpeta configurada.
6. Pulsa **Limpiar** para dejar el formato listo para el siguiente servicio (borra solo las celdas de captura; no toca fórmulas).

## Por documento
- **Carta de servicio de recarga y mantenimiento:** captura recarga o mantenimiento, agente, capacidad, y las cantidades de baja y garantía (se restan del total; si pasan del total, avisa). Admite hasta 20 agentes con 30 capacidades cada uno.
- **Carta de prueba hidrostática:** captura los equipos probados (alta y baja presión). Con 6 equipos o menos, descripción y firma van en la hoja 1 y las fotos en la 2; con más, la descripción, la firma y las fotos pasan juntas a la hoja siguiente. Usa el botón **Insertar foto** para la evidencia fotográfica.
- **Constancia de bajas:** hasta 6 equipos por constancia; el folio sube solo al imprimir. El PDF se nombra con el nombre comercial, la fecha y el número de pedido.
- **Certificado de calidad:** captura el dictamen, la garantía (meses), el número de remisión y los productos.
- **Cotizador:** elige producto y cantidad; el importe se calcula con la lista de precios vigente.

## Elegir la carpeta de los PDF
Pulsa el botón **Cambiar carpeta** del libro y elige la carpeta. Se recuerda para los siguientes PDF.

## Problemas frecuentes
| Problema | Qué hacer |
|---|---|
| Los botones no hacen nada | Habilita el contenido (macros) y guarda el libro como `.xlsm`. |
| El nombre comercial no se llena | Revisa que el cliente exista en la lista; si no, avisa al administrador. |
| Queda una hoja en blanco al imprimir | Usa **Guardar PDF** (no la impresión directa de Excel), porque la macro ajusta las páginas. |
| Excel pide reparar el archivo | Cierra sin guardar y abre la copia de respaldo; avisa al administrador. |
