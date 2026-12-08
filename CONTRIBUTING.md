# Guía de contribución

Gracias por colaborar con En Sistemas LEONSE. Esta guía explica cómo proponer cambios.

## Ramas
- `develop`: desarrollo (etapa Beta). Todo cambio entra aquí primero.
- `master`: código final (etapa RC/GA).
- Cada tarea (issue) usa su propia rama: `feature/<tema>` o `fix/<tema>`.

## Paso a paso

1. **Clonar el repositorio**
   ```
   git clone https://github.com/3llixtt/Act3T.git
   cd Act3T
   ```
2. **Crear una nueva rama** desde `develop`
   ```
   git checkout develop
   git pull
   git checkout -b feature/mi-tarea
   ```
3. **Hacer los cambios** y revisar las convenciones de VBA:
   - `Option Explicit` al inicio del módulo.
   - Las constantes (`Const`) a nivel de módulo van antes de cualquier `Sub` o `Function`.
   - Líneas menores a 1023 caracteres.
   - Módulos de documentos: solo ASCII y `' VERSION N` en la línea 2.
   - No subir datos reales (clientes, precios, domicilios, firmas).
4. **Ejecutar las pruebas**
   ```
   pip install pytest
   pytest -v
   ```
5. **Commit y push**
   ```
   git add -A
   git commit -m "modulo: descripcion breve"
   git push -u origin feature/mi-tarea
   ```
6. **Enviar el pull request** hacia `develop`
   ```
   gh pr create --base develop --title "Titulo" --body "Cierra #N"
   ```
   O desde GitHub: *Compare & pull request*.
7. **Esperar la revisión y el CI.** El CI (GitHub Actions, Travis o Drone) debe estar en verde. Si el revisor pide cambios, súbelos a la misma rama.
8. **Hacer el merge.** Cuando el pull request está aprobado y el CI en verde, se fusiona en `develop` (*Merge pull request*) y se borra la rama.

Al cerrar la etapa GA, `develop` se fusiona en `master` con un pull request y se crea la etiqueta `v1.0.0`.

## Reportar un problema
Abre un issue con: documento afectado, pasos para reproducirlo, resultado esperado y resultado obtenido (sin datos reales).
