# En Sistemas LEONSE

Automatización de cotizaciones y documentos de servicio de **LEONSE Seguridad Industrial** (Nuevo Laredo, Tamaulipas) con Excel y macros VBA: cotizador, carta de servicio de recarga y mantenimiento, constancia de bajas, certificado de calidad y carta de prueba hidrostática.

Proyecto integrador de la Licenciatura en Administración Computacional, Universidad Tecmilenio, Campus Nuevo Laredo.

> Este repositorio **no contiene datos reales** de LEONSE (clientes, precios, domicilios, firmas). Solo código VBA, pruebas, documentación y datos de ejemplo.

## Tabla de contenidos

0. [Video de demostración](#video-de-demostración)
1. [Resumen ejecutivo](#1-resumen-ejecutivo)
2. [Requerimientos](#2-requerimientos)
3. [Instalación](#3-instalación)
4. [Configuración](#4-configuración)
5. [Uso](#5-uso)
6. [Contribución](#6-contribución)
7. [Roadmap](#7-roadmap)
8. [Estructura del repositorio](#8-estructura-del-repositorio)

Documentación complementaria (wiki del repositorio en la carpeta `docs/`):
[Arquitectura](docs/arquitectura.md) · [Manual del usuario final](docs/manual_usuario.md) · [Manual del administrador](docs/manual_administrador.md) · [Guía de contribución](CONTRIBUTING.md) · [Flujo de git](docs/flujo-git.md) · [Roadmap](docs/roadmap.md) · [Tablero en Zube](docs/zube.md) · [Guion del video de demostración](docs/guion_video.md)

## Video de demostración

[Ver el video de demostración en YouTube](https://youtu.be/SEFDLANkVYY)

## 1. Resumen ejecutivo

### Descripción
Conjunto de libros de Excel con macros (`.xlsm`) que concentran los catálogos de LEONSE (clientes, sucursales, nombre comercial, agentes extintores, capacidades y precios), llenan automáticamente los datos repetitivos, acomodan las tablas de equipos, ajustan la página para imprimir y exportan a PDF con firma y eslogan al pie.

### Problema identificado
Las cotizaciones, cartas de servicio, constancias de bajas y certificados se elaboraban a mano. Esto consumía tiempo, producía errores de captura (datos del cliente, sucursal, tipo de agente, equipos) y formatos inconsistentes al imprimir.

### Solución
Un libro por documento, con listas desplegables y buscadores alimentados desde una hoja de catálogos, macros que llenan y limpian el formato, reglas automáticas de paginación (1 o 2 hojas según el número de equipos) y exportación a PDF con nombre automático.

### Arquitectura
No hay servidor: el producto corre localmente en Excel en los equipos de la empresa.

![Arquitectura](docs/arquitectura.png)

Detalle en [docs/arquitectura.md](docs/arquitectura.md).

## 2. Requerimientos

**Servidores de aplicación, web y bases de datos:** ninguno. El producto no usa servidores ni bases de datos externas; los catálogos viven en la hoja `Listas` de cada libro.

**Para usar los documentos (usuarios):**
- Windows 10 u 11.
- Microsoft Excel 2016 o superior (o Microsoft 365) con macros habilitadas.

**Para desarrollo y pruebas:**
- Python 3.10 o superior (el CI usa 3.12).
- Paquete adicional: `pytest` (`pip install pytest`).
- Git y, opcionalmente, GitHub CLI (`gh`).

**Versión de Java:** no aplica; el proyecto no usa Java.

## 3. Instalación

### 3.1 Ambiente de desarrollo
```
git clone https://github.com/3llixtt/Act3T.git
cd Act3T
git checkout develop
pip install pytest
```
Para probar un módulo en Excel: abrir el libro `.xlsm`, pulsar `Alt+F11`, eliminar el módulo anterior (clic derecho > *Quitar*), elegir *Archivo > Importar archivo* y seleccionar el `.bas` de `src/vba/`. Guardar como `.xlsm`.

### 3.2 Ejecutar las pruebas manualmente
```
pytest -v
```
Las pruebas (`tests/`) revisan que cada módulo `.bas` cumpla las convenciones que exige el editor de VBA (`Option Explicit`, líneas menores a 1023 caracteres, `Const` antes de los procedimientos, solo ASCII y versión en la línea 2) y que los datos de ejemplo de los catálogos sean consistentes. Para generar el reporte en formato JUnit: `pytest -v --junitxml=report.xml`.
Las pruebas se ejecutan además en cada *push* y *pull request* con GitHub Actions (`.github/workflows/ci.yml`), Travis CI (`.travis.yml`) o Drone (`.drone.yml`).

### 3.3 Implementación en producción
La "producción" es el equipo de la empresa, no la nube (el producto es de oficina y no tiene componente web, por lo que Heroku u otro servicio en la nube no aplica):
1. Crear una carpeta en el equipo, por ejemplo `C:\LEONSE\Documentos`.
2. Copiar ahí los libros `.xlsm` de producción (no se publican en este repositorio por contener datos reales).
3. Agregar la carpeta a las **ubicaciones de confianza** de Excel (ver [Configuración](#4-configuración)).
4. Abrir cada libro, habilitar el contenido y probar con un documento de ejemplo.
5. Mantener una copia semanal de los libros en OneDrive o un disco externo.

## 4. Configuración

### 4.1 Configuración del producto
- **Catálogos:** hoja `Listas` de cada libro (clientes, sucursales, nombre comercial, agentes y capacidades). Se mantienen según el [manual del administrador](docs/manual_administrador.md).
- **Parámetros en el código** (constantes al inicio de cada módulo en `src/vba/`): por ejemplo `EQ_UMBRAL_HOJA` (equipos a partir de los cuales la prueba hidrostática pasa a 2 hojas), `MAX_EQUIPOS` (constancia de bajas), `FILA_PROD_INI` y `FILA_PROD_FIN` (certificado).
- **Carpeta de PDF:** cada libro tiene una macro para elegir la carpeta donde se guardan los PDF (`CambiarCarpetaCarta`, `CambiarCarpetaConstancias`). Los PDF se nombran automáticamente.

### 4.2 Configuración de los requerimientos
- Excel: *Archivo > Opciones > Centro de confianza > Configuración del Centro de confianza > Ubicaciones de confianza > Agregar nueva ubicación* y elegir la carpeta de trabajo.
- Excel: *Configuración de macros > Habilitar macros* únicamente para libros de ubicaciones de confianza.
- Python (solo desarrollo): `python -m pip install --upgrade pip` y `pip install pytest`.

## 5. Uso

- **Usuario final** (quien elabora los documentos): [docs/manual_usuario.md](docs/manual_usuario.md).
- **Usuario administrador** (quien mantiene catálogos, precios y módulos): [docs/manual_administrador.md](docs/manual_administrador.md).

## 6. Contribución

Resumen (la guía completa está en [CONTRIBUTING.md](CONTRIBUTING.md)):
1. Clonar el repositorio: `git clone https://github.com/3llixtt/Act3T.git`.
2. Crear una rama desde `develop`: `git checkout develop && git checkout -b feature/mi-tarea`.
3. Hacer commits pequeños y enviar la rama: `git push -u origin feature/mi-tarea`.
4. Abrir un *pull request* hacia `develop` (`gh pr create --base develop`), ligado al issue con `Cierra #N`.
5. Esperar a que el CI esté en verde y a la revisión; después se hace el *merge*.

## 7. Roadmap

Requerimientos que se implementarán en un futuro (detalle en [docs/roadmap.md](docs/roadmap.md)):
- Respaldo automático de los libros en la nube.
- Depuración de clientes duplicados en el catálogo.
- Folio automático también para la carta de servicio de recarga y mantenimiento.
- Un solo catálogo compartido entre todos los libros.
- Pruebas automáticas dentro de Excel para las macros de paginación.

## 8. Estructura del repositorio

| Carpeta o archivo | Contenido |
|---|---|
| `src/vba/` | Módulos VBA (`.bas`) de cada documento. |
| `tests/` | Pruebas automáticas y datos de ejemplo. |
| `docs/` | Arquitectura, manuales, roadmap, flujo de git, Zube y tareas (`issues.csv`). |
| `scripts/` | Script para crear los issues en GitHub. |
| `.github/workflows/ci.yml`, `.travis.yml`, `.drone.yml` | Integración continua. |
| `LICENSE` | Licencia. |
