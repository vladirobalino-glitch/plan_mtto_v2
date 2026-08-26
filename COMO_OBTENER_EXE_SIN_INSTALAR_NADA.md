# Como obtener el .exe SIN instalar nada (solo con el navegador)

Esto usa GitHub (gratis) para compilar el programa "en la nube" -- en un
computador de GitHub, no en el tuyo. Tu unica participacion es subir
archivos y despues descargar el resultado, todo desde el navegador de
Internet. No instalas Python, no instalas nada, no necesitas permiso de IT
para esto porque no se instala nada en tu equipo hasta el ultimo paso, que
es simplemente guardar un archivo .exe (igual que descargar cualquier PDF).

## Paso 1 - Crear una cuenta gratuita en GitHub

1. Ve a https://github.com/signup en tu navegador.
2. Crea una cuenta gratis (correo, contraseña, nombre de usuario).

## Paso 2 - Crear un repositorio nuevo

1. Una vez adentro, haz clic en el boton verde **"New"** (o ve a
   https://github.com/new).
2. Ponle un nombre, por ejemplo `dashboard-mantenimiento`.
3. Dejalo en **Private** (privado) si prefieres que nadie mas lo vea.
4. Clic en **"Create repository"**.

## Paso 3 - Subir los archivos (arrastrar y soltar)

1. En la pagina del repositorio recien creado, busca el link que dice
   **"uploading an existing file"** (o el boton "Add file" -> "Upload files").
2. Arrastra TODOS los archivos de esta carpeta (`dashboard_app_portable`)
   -- incluida la carpeta oculta `.github` con el archivo `build.yml` adentro
   -- a la ventana del navegador. (Si tu navegador no deja arrastrar la
   carpeta `.github` completa, puedes subir `app_gui.py`, `core.py`,
   `report.py`, `excel_report.py`, `xlsx_writer.py`, `xlsx_reader.py`,
   `lookups.json` primero, y luego crear el archivo
   `.github/workflows/build.yml` a mano: en GitHub, boton "Add file" ->
   "Create new file", escribe el nombre completo
   `.github/workflows/build.yml`, y pega el contenido que te deje en ese
   archivo).
3. Baja y haz clic en **"Commit changes"** (puedes dejar todo por defecto).

## Paso 4 - Esperar a que compile solo

1. Arriba en el repositorio, haz clic en la pestaña **"Actions"**.
2. Veras un proceso llamado "Compilar Dashboard Mantenimiento (.exe)"
   corriendo (circulo amarillo girando). Esto tarda 2-3 minutos.
3. Cuando el circulo se ponga verde con un check ✓, ya termino.

## Paso 5 - Descargar el .exe

1. Haz clic en el proceso que ya termino (el de la pestaña Actions).
2. Abajo de todo, en la seccion **"Artifacts"**, veras un archivo llamado
   `DashboardMantenimiento`. Haz clic para descargarlo.
3. Se descarga un .zip; ábrelo y adentro esta `DashboardMantenimiento.exe`.

## Paso 6 - Usar el programa

1. Copia `DashboardMantenimiento.exe` a cualquier carpeta de tu computador
   de trabajo (o al de tu compañero) -- por USB, correo, como sea.
2. Doble clic para abrirlo. Ya esta listo, no necesita Python ni nada mas
   instalado -- todo viene incluido dentro del .exe.
3. Usa la ventana igual que antes: elegir archivo(s) IW37N, elegir semana
   y capacidad (opcional), y clic en "GENERAR DASHBOARD".

## Si el antivirus de la empresa bloquea el .exe al abrirlo

Es un falso positivo comun con programas hechos con PyInstaller (el
antivirus corporativo a veces desconfia de .exe "nuevos" que nadie mas ha
usado). Si pasa, pide a IT que lo revise y lo autorice como excepcion --
mostrandoles que el codigo fuente es visible y auditable (todos los `.py` de
esta misma carpeta), o vuelve a la version en carpeta + `Iniciar_Dashboard.bat`
(sin .exe), que no genera esta alerta.

## Si en el futuro cambias algo del programa

Cada vez que subas cambios a los archivos en GitHub (Paso 3), el proceso de
compilacion se vuelve a correr solo, y puedes bajar el .exe actualizado
repitiendo el Paso 5. No hace falta repetir todo desde cero.
