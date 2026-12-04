# Flujo de trabajo con git

- Ramas principales: `develop` (desarrollo, etapa **Beta**) y `master` (código final, etapa **GA**).
- Cada tarea (issue) usa una rama propia: `feature/<tema>` o `fix/<tema>`.
- Cuando la tarea está lista se abre un **pull request** hacia `develop`; el CI debe estar en verde antes de fusionar.
- Al cerrar la etapa GA se fusiona `develop` en `master` con un pull request y se crea la etiqueta `v1.0.0`.
- Commits pequeños con mensaje claro (`modulo: cambio`).

Comandos básicos:

    git checkout develop && git pull
    git checkout -b feature/mi-tarea
    git add -A && git commit -m "modulo: descripcion"
    git push -u origin feature/mi-tarea
    gh pr create --base develop --title "..." --body "Cierra #N"
