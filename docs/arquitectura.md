# Arquitectura de la aplicación

![Arquitectura](arquitectura.png)

| Componente | Descripción |
|---|---|
| Libros .xlsm | Cotizador, carta de servicio, constancia de bajas, certificado de calidad y prueba hidrostática. |
| Módulos VBA | Llenado automático, limpieza, folio, ajuste de página y exportación a PDF (`src/vba`). |
| Hoja Listas | Catálogos de clientes, sucursales, agentes y precios. |
| Servidor de aplicación / web | No existen: el producto corre localmente en Excel (sin costo de servidor y con herramientas que la empresa ya usa). |
| Repositorios | GitHub (solo código y datos de ejemplo) y respaldo de los libros en OneDrive o disco externo. |
| Integración continua | GitHub Actions ejecuta `pytest` en cada push y pull request. |
| Gestión de proyecto | Trello (detalle de tareas) y GitHub Issues (etiquetas y milestones Beta y GA). |
