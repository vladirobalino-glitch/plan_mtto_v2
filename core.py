# -*- coding: utf-8 -*-
"""
Reconstruye en Python (SOLO libreria estandar, sin pandas/openpyxl) el pipeline
manual del Excel AUR-PRO-MNT-SEGUIMIENTO_DE_ACTIVIDADES:

  1. Hoja 'IW37N A04'  -> columnas calculadas AT:BB (Area, Especialidad, TIPO ACTIVIDAD,
     CODE, PLAN/ESTRATEGIA) via XLOOKUP/IFS contra tablas de referencia.
  2. Hoja 'WWK01_02'   -> reordena/renombra columnas y calcula HH = N.Personas * H.Duracion.
  3. Macro 'modDashboard.bas' -> agrupa HH por semana, area, especialidad, criticidad,
     plan/estrategia, matriz area x especialidad, y arma el Top 10 de OT criticas (A).

Todo el mapeo de columnas y las formulas fueron extraidas directamente del archivo
.xlsm original (formulas de hoja + macro VBA decompilado), no inventadas.
"""
import json
import os
import re
import sys

from xlsx_reader import read_table_as_dicts


def _base_dir():
    """Carpeta base para encontrar lookups.json: funciona igual si el
    programa corre como script .py normal o empaquetado con PyInstaller
    (--onefile), donde los datos van a una carpeta temporal (sys._MEIPASS)."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


HERE = _base_dir()

with open(os.path.join(HERE, "lookups.json"), encoding="utf-8") as f:
    LOOKUPS = json.load(f)

# ---------------------------------------------------------------------------
# Tablas de referencia (Table7 / Table3 / Table2 / mapa de Order Type)
# ---------------------------------------------------------------------------
TABLE7 = {row["wbs"]: row for row in LOOKUPS["table7"]}                    # WBS -> {planta, dim}
TABLE3 = {row["gr_sap"]: row["especialidad"] for row in LOOKUPS["table3"]}  # GR.SAP -> Especialidad
TABLE2 = {row["code"]: row["tipo_actividad"] for row in LOOKUPS["table2"]}  # Code -> Tipo Actividad

ORDER_TYPE_TO_PLAN = {}
for row in LOOKUPS["order_map"]:
    ot = row["order_type"]
    if ot and ot != "PM01":  # PM01 requiere sub-clasificacion (ver plan_estrategia)
        ORDER_TYPE_TO_PLAN[ot] = row["plan_label"]

PLAN_CBM = "Predictivo"
PLAN_BACKLOG = "Backlog"
PLAN_CORRECTIVO = "Correctivo programado"

COLUMN_ALIASES = {
    # Encabezados abreviados que usa SAP en el export directo de IW37N
    # (observados en un export real; distintos a los nombres "largos" que
    # a veces aparecen si alguien ya los renombro en Excel).
    "Bas. start date": "Basic start date",
    "Sched. start": "Scheduled start",
    "Earl.start date": "Earliest start date",
    "Oper.WorkCenter": "Operation WorkCenter",
    "MaintenancePlan": "Maintenance Plan",
    "SystemCondition": "System Condition",
    "Sort Field": "Sort field",
    "Op. Short Text": "Operation short text",
    "Activity": "Operation/Activity",
    "MaintActivType": "MaintActivityType",
    "User status": "User Status",
    "Basic fin. date": "Basic finish date",
    "Sched. finish": "Scheduled finish",
    "Actual release": "Actual release date",
    "ABC Indic.": "ABC indicator",
    "Description2": "Description of functional location",
    "Description3": "Description of technical object",
    "Main WorkCtr": "Main work center",
    "Entered By": "Entered by",
    "Created On": "Created on",
    "Changed By": "Last changed by",
    "Changed On": "Change date for order master",
    "Planner Group": "Planner group",
    "Purchase Req.": "Purchase Requisition",
    "Purchase order": "Purchase Order",
    "Execution End Date": "Actual finish (date)",
    "Total act.costs": "Total actual costs",
    "TotalPlnndCosts": "Total planned costs",
    "TotSum (plan)": "Total sum (plan)",
    "Estimated costs": "Gross Amount",
    # Variantes en espanol vistas en otros exports
    "Notificación": "Notification",
    "Orden": "Order",
    "Revisión": "Revision",
    "Pto.tbjo.operación": "Operation WorkCenter",
    "Puesto trabajo": "Operation WorkCenter",
    "Ubicac.técnica": "Location",
    "Ubicación técnica": "Location",
    "Clave de clasificación": "Sort field",
    "Texto breve": "Description",
    "Texto breve operación": "Operation short text",
    "Núm.": "Number",
    "Duración normal": "Normal duration",
    "Clase de orden": "Order Type",
    "Operación/Actividad": "Operation/Activity",
    "Clase de actividad de mantenim.": "MaintActivityType",
    "Estatus de usuario": "User Status",
    "Indicador ABC": "ABC indicator",
    "Equipo": "Equipment",
    "Grupo planificador": "Planner group",
}


def _norm(s):
    return re.sub(r"\s+", " ", str(s)).strip() if s is not None else ""


def _txt(v):
    if v is None:
        return ""
    s = str(v).strip()
    return "" if s.lower() in ("nan", "false", "none") else s


def _num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return 0.0


def load_iw37n(path):
    """Lee un export de IW37N (.xlsx o .csv) y normaliza encabezados."""
    rows = read_table_as_dicts(path)
    out = []
    for r in rows:
        out.append({COLUMN_ALIASES.get(_norm(k), _norm(k)): v for k, v in r.items()})
    return out


def classify(rows):
    """Reproduce las columnas calculadas AT:BB de 'IW37N A04', fila por fila."""
    out = []
    for r in rows:
        row = dict(r)
        location = _txt(row.get("Location"))
        sort_field = _txt(row.get("Sort field"))
        ubic_key = location if location else sort_field[:4]

        def lookup7(key, field):
            t7 = TABLE7.get(str(key).strip())
            if not t7:
                return ""
            val = t7.get(field)
            return "" if val is None else val

        row["Area"] = lookup7(ubic_key, "dim")
        row["Planta_calc"] = lookup7(ubic_key, "planta")
        row["Grupo_planta"] = lookup7(ubic_key, "grupo")  # 300 (Procesos) / 600 (Pasta)

        wc = _txt(row.get("Operation WorkCenter"))
        row["Especialidad"] = TABLE3.get(wc, "")

        mat = _txt(row.get("MaintActivityType"))
        mat = re.sub(r"\.0$", "", mat)
        row["TIPO_ACTIVIDAD"] = TABLE2.get(mat, "")

        row["CODE"] = f"{_txt(row.get('Order'))} | {_txt(row.get('Operation/Activity'))}"

        ot = _txt(row.get("Order Type"))
        if ot in ORDER_TYPE_TO_PLAN:
            plan = ORDER_TYPE_TO_PLAN[ot]
        elif ot == "PM01":
            desc = _txt(row.get("Description"))
            status = _txt(row.get("User Status"))
            if desc[:3].upper() == "CBM":
                plan = PLAN_CBM
            elif "REP" in status.upper():
                plan = PLAN_BACKLOG
            else:
                plan = PLAN_CORRECTIVO
        else:
            plan = ot
        row["PLAN_ESTRATEGIA"] = plan

        out.append(row)
    return out


def build_wwk01(rows_clasificados):
    """Reproduce la hoja 'WWK01_02': renombra/reordena columnas y calcula HH."""
    out = []
    for r in rows_clasificados:
        n_personas = _num(r.get("Number"))
        h_duracion = _num(r.get("Normal duration"))
        out.append({
            "CODE": r.get("CODE", ""),
            "Planta": r.get("Planner group", ""),
            "Revision": _txt(r.get("Revision")),
            "Plan / Estrategia": r.get("PLAN_ESTRATEGIA", ""),
            "Area": _txt(r.get("Area")),
            "Grupo_planta": r.get("Grupo_planta", ""),
            "Fecha": r.get("Earliest start date", ""),
            "OT": r.get("Order", ""),
            "Criticidad": _txt(r.get("ABC indicator")),
            "Equipo (TAG)": r.get("Sort field", ""),
            "Especialidad": _txt(r.get("Especialidad")),
            "Descripcion Actividad": r.get("Description", ""),
            "Descripcion": r.get("Operation short text", ""),
            "Codigo Actividad": r.get("MaintActivityType", ""),
            "Tipo de actividad": r.get("TIPO_ACTIVIDAD", ""),
            "N. Personas": n_personas,
            "H. Duracion": h_duracion,
            "HH": n_personas * h_duracion,
        })
    return out


# ---------------------------------------------------------------------------
# Agregaciones equivalentes al macro modDashboard.bas
# ---------------------------------------------------------------------------
def aggregate(wwk):
    filas = []
    for r in wwk:
        revision = _txt(r["Revision"])
        area = _txt(r["Area"])
        especialidad = _txt(r["Especialidad"])
        hh = _num(r["HH"])
        if revision and area and especialidad and hh > 0:
            criticidad = _txt(r["Criticidad"]) or "Sin clasificar"
            plan = _txt(r["Plan / Estrategia"]) or "Sin definir"
            filas.append({
                "Revision": revision, "Area": area, "Especialidad": especialidad, "HH": hh,
                "Criticidad": criticidad, "Plan": plan,
                "OT": _txt(r["OT"]), "Tipo": _txt(r["Tipo de actividad"]),
                "Descripcion": _txt(r["Descripcion Actividad"]),
                "Fecha": r.get("Fecha", ""),
                "Grupo_planta": _txt(r.get("Grupo_planta")),
            })

    semanas = sorted({f["Revision"] for f in filas})

    matriz_area, matriz_espec, matriz_ae = {}, {}, {sem: {} for sem in semanas}
    total_area, total_espec, total_semana = {}, {}, {sem: 0.0 for sem in semanas}
    total_crit, total_plan = {}, {}

    for f in filas:
        area, esp, sem, hh = f["Area"], f["Especialidad"], f["Revision"], f["HH"]
        matriz_area.setdefault(area, {}).setdefault(sem, 0.0)
        matriz_area[area][sem] += hh
        matriz_espec.setdefault(esp, {}).setdefault(sem, 0.0)
        matriz_espec[esp][sem] += hh
        matriz_ae[sem].setdefault(area, {}).setdefault(esp, 0.0)
        matriz_ae[sem][area][esp] += hh

        total_area[area] = total_area.get(area, 0.0) + hh
        total_espec[esp] = total_espec.get(esp, 0.0) + hh
        total_semana[sem] = total_semana.get(sem, 0.0) + hh
        total_crit[f["Criticidad"]] = total_crit.get(f["Criticidad"], 0.0) + hh
        total_plan[f["Plan"]] = total_plan.get(f["Plan"], 0.0) + hh

    areas_desc = sorted(total_area, key=lambda a: -total_area[a])
    espec_desc = sorted(total_espec, key=lambda e: -total_espec[e])
    crit_desc = sorted(total_crit, key=lambda c: -total_crit[c])
    plan_desc = sorted(total_plan, key=lambda p: -total_plan[p])

    top_criticas = sorted(
        (f for f in filas if f["Criticidad"] == "A"), key=lambda f: -f["HH"]
    )[:10]

    return {
        "semanas": semanas,
        "areas": areas_desc,
        "especialidades": espec_desc,
        "matriz_area": matriz_area,
        "matriz_espec": matriz_espec,
        "matriz_ae": matriz_ae,
        "total_area": [(a, total_area[a]) for a in areas_desc],
        "total_espec": [(e, total_espec[e]) for e in espec_desc],
        "total_semana": total_semana,
        "total_crit": [(c, total_crit[c]) for c in crit_desc],
        "total_plan": [(p, total_plan[p]) for p in plan_desc],
        "top_criticas": top_criticas,
        "suma_total": sum(total_semana.values()),
        "n_filas": len(filas),
        "_filas": filas,  # uso interno de aggregate_detallado
    }


PLAN_PROACTIVO = {"Plan 52 Semanas", "Predictivo", "Plan Confiabilidad"}
PLAN_REACTIVO = {"Correctivo programado", "Backlog"}
PLAN_ORDEN = [
    "Plan 52 Semanas", "Correctivo programado", "Act varias PM05", "Predictivo",
    "Backlog", "Proyectos", "Plan Confiabilidad",
]
ESPEC_ORDEN = ["MEC", "ELE", "CNF", "LIF", "LUB", "EXT"]
CRIT_ORDEN = ["A", "B", "C"]


def aggregate_detallado(wwk):
    """Agregaciones adicionales (por semana, con conteo de OT) para las hojas
    KPI / DASHBOARD / VALIDACION / TABLA_AREAS / GRAFICOS, equivalentes a las
    formulas COUNTIFS/SUMIFS de la hoja KPI del libro 'Presentacion final'."""
    agg = aggregate(wwk)
    filas = agg["_filas"]
    semanas = agg["semanas"]

    def _pivot(campo, hh=True):
        out = {}
        for f in filas:
            k = f[campo]
            out.setdefault(k, {}).setdefault(f["Revision"], [0.0, 0])
            out[k][f["Revision"]][0] += f["HH"]
            out[k][f["Revision"]][1] += 1
        return out

    plan_piv = _pivot("Plan")
    crit_piv = _pivot("Criticidad")
    esp_piv = _pivot("Especialidad")

    ot_total_semana = {sem: 0 for sem in semanas}
    for f in filas:
        ot_total_semana[f["Revision"]] += 1

    cbm_ot_semana = {sem: 0 for sem in semanas}
    for f in filas:
        if "CBM" in f["Descripcion"].upper() or "CBM" in f["Tipo"].upper():
            cbm_ot_semana[f["Revision"]] += 1

    orden_plan = [p for p in PLAN_ORDEN if p in plan_piv] + sorted(
        p for p in plan_piv if p not in PLAN_ORDEN
    )
    orden_esp = [e for e in ESPEC_ORDEN if e in esp_piv] + sorted(
        e for e in esp_piv if e not in ESPEC_ORDEN
    )
    orden_crit = [c for c in CRIT_ORDEN if c in crit_piv] + sorted(
        c for c in crit_piv if c not in CRIT_ORDEN
    )

    top_actividades = sorted(
        (f for f in filas if f["Plan"] != "Plan 52 Semanas"), key=lambda f: -f["HH"]
    )[:12]

    top_timeline = sorted(
        (f for f in filas if f["Criticidad"] == "A" and f["Plan"] != "Plan 52 Semanas" and f["Fecha"]),
        key=lambda f: str(f["Fecha"]),
    )[:12]

    # --- Indicador SMRP: Proactivo vs Reactivo ---
    hh_total = agg["suma_total"] or 1
    hh_proactivo = sum(f["HH"] for f in filas if f["Plan"] in PLAN_PROACTIVO)
    hh_reactivo = sum(f["HH"] for f in filas if f["Plan"] in PLAN_REACTIVO)
    hh_predictivo = sum(f["HH"] for f in filas if f["Plan"] == "Predictivo")
    ot_predictivo = sum(1 for f in filas if f["Plan"] == "Predictivo")
    smrp = {
        "ot_total": len(filas),
        "hh_proactivo": hh_proactivo, "pct_proactivo": hh_proactivo / hh_total,
        "hh_reactivo": hh_reactivo, "pct_reactivo": hh_reactivo / hh_total,
        "hh_predictivo": hh_predictivo, "ot_predictivo": ot_predictivo,
    }

    # --- Relacion Planta x Criticidad (Planta 300=Procesos / 600=Pasta) ---
    planta_crit = {}
    for f in filas:
        gp = f["Grupo_planta"] or "Sin definir"
        planta_crit.setdefault(gp, {"ot_total": 0, "ot_ab": 0})
        planta_crit[gp]["ot_total"] += 1
        if f["Criticidad"] in ("A", "B"):
            planta_crit[gp]["ot_ab"] += 1
    for gp, d in planta_crit.items():
        d["pct_ab"] = (d["ot_ab"] / d["ot_total"]) if d["ot_total"] else 0.0

    # --- CBM: OT con "CBM" en la descripcion/tipo ---
    cbm_total = sum(cbm_ot_semana.values())

    agg.update({
        "ot_total_semana": ot_total_semana,
        "cbm_ot_semana": cbm_ot_semana,
        "cbm_total": cbm_total,
        "plan_piv": plan_piv, "orden_plan": orden_plan,
        "crit_piv": crit_piv, "orden_crit": orden_crit,
        "esp_piv": esp_piv, "orden_esp": orden_esp,
        "top_actividades": top_actividades,
        "top_timeline": top_timeline,
        "smrp": smrp,
        "planta_crit": planta_crit,
    })
    return agg


def run_pipeline(files, semanas_filtro=None):
    """files: lista de rutas (xlsx/csv) de exports de IW37N, una o varias semanas.

    semanas_filtro: lista opcional de codigos de Revision (ej. ['2026WK36','2026WK37']).
    Si se da, solo se procesan esas semanas aunque el archivo traiga otras mezcladas.
    """
    raw = []
    for f in files:
        raw.extend(load_iw37n(f))

    clasif = classify(raw)
    wwk = build_wwk01(clasif)

    if semanas_filtro:
        semanas_filtro = [s.strip() for s in semanas_filtro]
        disponibles = {_txt(r["Revision"]) for r in wwk}
        faltantes = [s for s in semanas_filtro if s not in disponibles]
        if faltantes:
            raise ValueError(
                f"La(s) semana(s) {faltantes} no se encontraron en los archivos cargados. "
                f"Semanas disponibles: {sorted(disponibles)}"
            )
        wwk = [r for r in wwk if _txt(r["Revision"]) in semanas_filtro]

    agg = aggregate(wwk)
    return wwk, agg


# ---------------------------------------------------------------------------
# Capacidad disponible por especialidad y validacion Carga vs Capacidad
# (equivalente a la seccion "amarilla" de la hoja KPI y a la hoja VALIDACION
# del libro "Presentacion final").
# ---------------------------------------------------------------------------
def load_capacidad(path):
    """Lee un JSON con HH disponibles por especialidad, por semana. Formato:
    {"2026WK36": {"MEC": 555, "ELE": 330, "CNF": 30, "LIF": 50, "LUB": 30, "EXT": 600}, ...}
    """
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def validar_capacidad(agg, capacidad):
    especialidades = agg["especialidades"]
    semanas = agg["semanas"]
    total_espec = dict(agg["total_espec"])

    filas = []
    for esp in especialidades:
        planeado = float(total_espec.get(esp, 0))
        disponible = 0.0
        tiene_dato = False
        if capacidad:
            for sem in semanas:
                v = capacidad.get(sem, {}).get(esp)
                if v is not None:
                    disponible += float(v)
                    tiene_dato = True
        if not tiene_dato:
            estado = "Sin datos"
        elif planeado > disponible:
            estado = "Excede capacidad"
        else:
            estado = "Dentro de capacidad"
        pct = (planeado / disponible) if disponible else 0.0
        filas.append({
            "especialidad": esp, "planeado": planeado, "disponible": disponible,
            "pct": pct, "estado": estado, "tiene_dato": tiene_dato,
        })

    planeado_total = sum(f["planeado"] for f in filas)
    disponible_total = sum(f["disponible"] for f in filas if f["tiene_dato"])
    con_datos = any(f["tiene_dato"] for f in filas)
    if not con_datos:
        estado_global = "Sin datos"
    elif planeado_total > disponible_total:
        estado_global = "Excede capacidad"
    else:
        estado_global = "Dentro de capacidad"

    banner_ok = con_datos and not any(f["estado"] == "Excede capacidad" for f in filas)

    return {
        "filas": filas,
        "global": {
            "planeado": planeado_total, "disponible": disponible_total,
            "pct": (planeado_total / disponible_total) if disponible_total else 0.0,
            "estado": estado_global,
        },
        "banner_ok": banner_ok,
        "tiene_datos": con_datos,
    }
