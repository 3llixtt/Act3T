# Manual del administrador

Para quien mantiene los catálogos, los precios y los módulos del producto (la Directora o la persona que ella designe).

## 1. Catálogos (hoja `Listas`)
- **Clientes:** una fila por razón social con nombre comercial, RFC y dirección fiscal. Agregar un cliente nuevo: escribirlo en la primera fila libre de la lista; las listas desplegables lo toman automáticamente (rango hasta la fila 200).
- **Agentes y capacidades:** cada agente tiene su lista de capacidades. Para retirar un agente, quitarlo de la lista y de la hoja de textos de la carta, y probar las listas desplegables.
- **Textos de los documentos:** hoja `TextosCarta` (o `Listas`, según el libro): párrafos de descripción y de cierre. Se pueden editar sin tocar el código; los vacíos se ocultan.
- **Folio:** celdas de folio en `Listas` (constancia de bajas). Para corregir el folio, cambiar el número ahí.

## 2. Lista de precios
Actualizar la hoja de precios (`PRECIOS GS` y `PRECIOS FS`) y, en el cotizador, ejecutar la macro `ActualizarPrecios`. Si se cambia de año, usar `AgregarColumnaAnio`.

## 3. Módulos VBA
1. Los módulos están en `src/vba/` y llevan la versión en la línea 2 (`' VERSION N`).
2. Para actualizar: abrir el libro > `Alt+F11` > clic derecho en el módulo anterior > *Quitar* (sin exportar) > *Archivo > Importar archivo* > elegir el `.bas` nuevo > guardar como `.xlsm`.
3. Probar con un documento de ejemplo antes de usarlo en producción.
4. Parámetros ajustables en las constantes del módulo (por ejemplo `EQ_UMBRAL_HOJA` en la prueba hidrostática).

## 4. Respaldos y versiones
- Copia semanal de todos los libros `.xlsm` en OneDrive o disco externo.
- Antes de importar un módulo nuevo, guardar una copia del libro con la fecha en el nombre.
- Conservar la versión anterior del libro hasta confirmar que el cambio funciona.

## 5. Seguridad y datos
- Los libros con datos reales no se suben a GitHub.
- Habilitar macros solo en la carpeta de trabajo (ubicación de confianza).

## 6. Revisión y aceptación
El administrador (Product Owner) acepta cada incremento probando el documento con datos reales y confirmando los criterios de aceptación del backlog.
