# Dashboard Mantenimiento — version "sin instalar nada"

Genera automaticamente el dashboard que antes armabas a mano (pegar IW37N →
generar CODE → pegar en WWK01_02 → correr el macro `ActualizarDashboard`).

**Esta version NO usa pandas, ni openpyxl, ni ninguna libreria externa.** Usa
unicamente lo que ya viene incluido en cualquier instalacion normal de
Python (incluyendo `tkinter`, para la ventana). Por eso **no hace falta hacer
`pip install` de nada** — ideal si tu red bloquea instalar paquetes o si
necesitas autorizacion de IT para eso.

Lo unico que tiene que existir en el equipo es Python en si (el interprete).
Si tu compañero ya puede abrir una consola y escribir `python --version` y le
responde con un numero de version, ya tiene todo lo necesario — no hace falta
pedir nada mas a IT.

## Instalacion — copiar la carpeta, nada mas

1. Copia esta carpeta completa (`dashboard_app`) al computador de tu
   compañero, por USB, red compartida, correo, como sea. No hay que
   "instalar" la carpeta, solo tenerla en cualquier lugar (Escritorio,
   Documentos, etc.).
2. Verifica que Python ya este instalado: abre `cmd` y escribe
   `python --version`. Si responde con algo como `Python 3.11.x`, listo.
   - Si no tienes Python y no puedes instalarlo tu mismo, pide a IT
     especificamente que instale **Python (el interprete oficial de
     python.org)** — aclarales que la app NO necesita internet ni permisos
     de administrador especiales para paquetes, solo el interprete.

## Uso diario (para tu compañero)

1. Doble clic en **`Iniciar_Dashboard.bat`**.
2. Se abre una ventana. Clic en **"Elegir..."** y selecciona el/los archivo(s)
   IW37N que bajaste de SAP (uno o varios, para comparar semanas).
3. (Opcional) Escribe el codigo de la semana con la que quieres trabajar
   (ej. `2026WK37`) si el archivo trae varias semanas mezcladas y solo
   quieres una. Si lo dejas vacio, usa todas las que traiga el archivo.
4. (Opcional) Clic en "Elegir..." junto a Capacidad, y selecciona un archivo
   de capacidad (ver mas abajo) si quieres ver la validacion de carga vs
   capacidad disponible.
5. Clic en **"GENERAR DASHBOARD"**. Se generan DOS archivos y se abren solos:
   - `dashboard.html` — el reporte visual para revisar rapido.
   - `reporte_mantenimiento.xlsx` — el Excel con las hojas que usa tu jefe.

Ambos quedan guardados en la misma carpeta donde estaba el archivo IW37N que
cargaste.

## El archivo Excel (`reporte_mantenimiento.xlsx`)

Trae 5 hojas, equivalentes a las del libro "Presentacion final" que usa tu
jefe:

- **KPI** — la hoja de calculo detallada: resumen general, distribucion por
  Plan/Estrategia, OT por criticidad, OT y HH por especialidad, indicador
  **SMRP** (Proactivo vs Reactivo, HH Predictivo/CBM), **relacion Planta x
  Criticidad** (OT Planta 300/Procesos y 600/Pasta, % critica A+B), y la
  seccion de **capacidad disponible** (celdas amarillas, editables a mano).
- **DASHBOARD** — tarjetas resumen ejecutivo (composicion del programa, HH
  por especialidad, % de carga, SMRP, Planta x Criticidad), con el banner
  SI/NO de validacion arriba.
- **VALIDACION** — la tabla de Carga vs Capacidad, la mezcla del programa vs
  meta, y el espacio de firmas para aprobacion.
- **TABLA_AREAS** — Top 12 actividades por HH (excluye Plan 52 Semanas) y la
  linea de tiempo de las 12 OT criticas (A) mas proximas por fecha.
- **GRAFICOS** — comparacion visual HH Planeado vs Disponible, y % de Carga
  vs 100%, dibujada con celdas de color (mismo recurso que ya usaba el macro
  original) en vez de graficos nativos de Excel.
- **LIBRO** — la vista "todo en una hoja" con el mismo tema oscuro del
  dashboard original (macro `modDashboard.bas`): banner, tarjetas KPI por
  semana, HH por Area/Especialidad, comparativo semanal con Delta HH y Δ%,
  matriz Area x Especialidad, distribucion por Criticidad/Estrategia, y el
  Top actividades por HH — todo compilado en una sola hoja, igual que la
  hoja LIBRO del primer libro.

**Las celdas amarillas de capacidad en la hoja KPI son editables**: si tu
jefe abre el Excel y cambia esos numeros a mano, el % de Carga, el estado
(Dentro/Excede capacidad) y el banner SI/NO en DASHBOARD y VALIDACION se
recalculan solos — son formulas reales de Excel, no numeros fijos.

## Capacidad disponible y validacion (opcional, para el HTML y el Excel)

Copia `capacidad_ejemplo.json`, edita las HH REALMENTE DISPONIBLES (dotacion
x horas x dias) por especialidad y semana:

```json
{
  "2026WK37": { "MEC": 1110, "ELE": 660, "CNF": 60, "LIF": 100, "LUB": 60, "EXT": 1200 }
}
```

Al seleccionar ese archivo en el paso 4, el dashboard agrega la seccion
**"Validacion: Carga vs Capacidad disponible"**: compara HH planeado (de las
OT cargadas) vs HH real disponible, calcula `% Carga`, y muestra:
- ✓ **SI** (verde) si ninguna especialidad excede su capacidad.
- ⚠ **NO** (rojo) si alguna especialidad excede su capacidad — indicando cual.

## Que muestra el dashboard

- Tarjetas KPI de HH total por semana.
- HH por Area y por Especialidad (con % y barra).
- Comparativo HH por Area y semana (Delta HH y Δ%, si hay 2+ semanas).
- HH por Especialidad y semana.
- Matriz Area x Especialidad por cada semana.
- Validacion Carga vs Capacidad (si se cargo el archivo de capacidad).
- Distribucion por Criticidad y HH por Tipo de Estrategia.
- Top 10 actividades criticas (Criticidad A, mayor HH) — la tabla que usas
  en tu presentacion.

## Enviar el reporte por correo automaticamente (opcional)

El programa puede enviarte el HTML y el Excel por correo apenas los genera,
usando solo `smtplib`/`email` de Python (sin instalar nada adicional).

1. Copia `config_correo_ejemplo.json`, renombralo a `config_correo.json`, y
   llena tus datos SMTP (host, usuario, contrasena, destinatarios). **No
   compartas ni subas ese archivo a ningun lado** una vez tenga tu
   contrasena real.
2. En la ventana de la app: marca la casilla **"4) Enviar el reporte por
   correo al terminar"** y elige tu `config_correo.json`.
3. O por linea de comandos: `--correo config_correo.json`.

**Notas sobre la contrasena:**
- Gmail exige una "contrasena de aplicacion" (no tu contrasena normal) --
  se genera en la configuracion de seguridad de tu cuenta de Google.
- Con el correo corporativo (Outlook/Office365), pregunta a IT si permiten
  SMTP con usuario/contrasena o si necesitas una contrasena de aplicacion.

## Uso por linea de comandos (alternativa, para pruebas rapidas)

```bash
python generar_dashboard.py IW37N_WK37.xlsx -o dashboard.html
python generar_dashboard.py IW37N_WK36.xlsx IW37N_WK37.xlsx --capacidad capacidad.json -o dashboard.html
```
Esto genera `dashboard.html` y, junto a el, `dashboard.xlsx` (mismo nombre,
extension distinta) con las 5 hojas. Puedes indicar un nombre de Excel
distinto con `--excel archivo.xlsx`.

## Archivos de la carpeta

- `Iniciar_Dashboard.bat` — doble clic para abrir la ventana (Windows).
- `app_gui.py` — la ventana (tkinter, incluido en Python).
- `generar_dashboard.py` — version de linea de comandos (opcional).
- `xlsx_reader.py` — lector de archivos .xlsx hecho solo con libreria
  estandar (reemplaza a openpyxl, para no depender de `pip install`).
- `xlsx_writer.py` — escritor de archivos .xlsx hecho solo con libreria
  estandar (reemplaza a openpyxl para el archivo de salida): estilos,
  colores, celdas combinadas, formulas y formato condicional.
- `core.py` — clasificacion (Area, Especialidad, Tipo de actividad, Plan /
  Estrategia) y agregaciones, extraidas de las formulas del Excel original
  y del macro `modDashboard.bas`.
- `report.py` — arma el dashboard HTML.
- `excel_report.py` — arma el Excel con las hojas KPI, DASHBOARD, VALIDACION,
  TABLA_AREAS, GRAFICOS.
- `lookups.json` — tablas de referencia (WBS→Area/Planta, GR.SAP→
  Especialidad, Code→Tipo de actividad, Order Type→Plan) extraidas del
  archivo .xlsm original. Si agregan una especialidad, zona, o tipo de orden
  nuevo, se edita este archivo — no hay que tocar el codigo.
- `enviar_correo.py` — envia el HTML y el Excel por correo automaticamente
  (solo `smtplib`/`email`, sin instalar nada).
- `config_correo_ejemplo.json` — plantilla para tus datos SMTP.
- `capacidad_ejemplo.json` — plantilla para la capacidad disponible.

## Validado

Se probo contra un export REAL de IW37N (WK36, 446-448 filas de datos), no
solo contra datos de muestra: **447 de 448 filas (99.8%) coinciden
exactamente** con lo que ya calculaba el Excel original con formulas. La
unica diferencia encontrada se debio a que el estatus de esa orden en SAP
habia cambiado entre el momento en que se armo el Excel de referencia y el
momento del nuevo export -- es decir, no es un error del programa, sino un
dato que legitimamente cambio en SAP.

## Si SAP cambia nombres de columna

El programa ya reconoce las abreviaciones estandar que trae el export directo
de IW37N (`Oper.WorkCenter`, `Sort Field`, `Earl.start date`,
`MaintActivType`, `ABC Indic.`, `Planner Group`, etc. -- se probo contra un
export real de SAP). Si aun asi el programa marca error de columna faltante,
agrega el alias correspondiente en el diccionario `COLUMN_ALIASES` de
`core.py` (formato: `"Nombre que trae tu export": "Nombre interno"`).
