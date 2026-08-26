# Como generar el .exe (opcional)

Esto SOLO hace falta si quieres un unico archivo .exe en vez de la carpeta +
el .bat. Se hace UNA VEZ, en CUALQUIER computador con Windows e internet
(no tiene que ser el computador de tu compañero con las restricciones de IT).

## Pasos

1. En esa PC con internet, instala Python normal (python.org) si no lo tienes.

2. Abre `cmd` en la carpeta `dashboard_app_portable` (esta misma carpeta) y
   corre:

   ```
   pip install pyinstaller
   ```

3. Corre este comando (todo en una linea):

   ```
   pyinstaller --onefile --windowed --name DashboardMantenimiento --add-data "lookups.json;." app_gui.py
   ```

   - `--onefile`: junta todo en un solo .exe.
   - `--windowed`: no abre ventana de consola negra atras, solo la app.
   - `--add-data "lookups.json;."`: incluye el archivo de tablas de
     referencia DENTRO del .exe (imprescindible, si no el programa no sabe
     clasificar Area/Especialidad).

4. El .exe queda en la carpeta `dist\DashboardMantenimiento.exe`. Ese es el
   UNICO archivo que necesitas copiar al computador de tu compañero (junto
   con `capacidad_ejemplo.json` si lo quieres usar, aunque no es obligatorio).

5. En el computador de tu compañero: doble clic en
   `DashboardMantenimiento.exe`. Nada mas que instalar, nada de Python
   necesario en esa PC -- el .exe ya trae todo adentro.

## Nota sobre lookups.json empaquetado

Como el .json queda empaquetado DENTRO del .exe (no al lado), el codigo
necesita saber leerlo desde ahi cuando corre como .exe compilado. Ya deje
listo `core.py` para que funcione en ambos casos (ejecutado como script
.py normal, o empaquetado con PyInstaller) -- no hay que tocar nada mas.

## Si el antivirus de la empresa bloquea el .exe

Es normal: los .exe hechos con PyInstaller a veces los marcan como
sospechosos los antivirus corporativos (falso positivo, muy comun). Si pasa
eso, la carpeta + `Iniciar_Dashboard.bat` (que no genera esta alerta, porque
no es un .exe binario) es la alternativa mas segura y funciona exactamente
igual.
