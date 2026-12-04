# En Sistemas LEONSE

Automatizacion de cotizaciones y documentos de servicio (carta de recarga y mantenimiento,
constancia de bajas, certificado de calidad y carta de prueba hidrostatica) con Excel y macros VBA.

Proyecto integrador - Licenciatura en Administracion Computacional, Tecmilenio Nuevo Laredo.

> Este repositorio **no contiene datos reales** de LEONSE (clientes, precios, domicilios, firmas). Solo codigo VBA y datos de ejemplo.

## Estructura
- `src/vba/`: modulos VBA (.bas) que se importan en Excel con Alt+F11.
- `tests/`: pruebas automaticas (convenciones de los modulos y datos de ejemplo).
- `docs/`: arquitectura, flujo de trabajo con git, tareas (issues) y etapas (milestones).
- `.github/workflows/ci.yml`: integracion continua (GitHub Actions).

## Ramas
`develop` (desarrollo, etapa Beta) y `master` (codigo final, etapa GA). Cada tarea usa su propia rama y entra a `develop` con pull request.

## Pruebas
    pip install pytest
    pytest -v

CI con Travis CI.
