# -*- coding: utf-8 -*-
"""Genera un .xlsx (con formulas reales donde aplica) con las hojas que usa el
jefe: KPI, DASHBOARD, VALIDACION, TABLA_AREAS y GRAFICOS -- equivalentes a las
del libro 'Presentacion final', pero alimentadas automaticamente desde el
IW37N ya clasificado (no hace falta pegar nada a mano).

Nota sobre GRAFICOS: en vez de graficos nativos de Excel (que requerirían
reconstruir a mano el formato interno de graficos de Office, muy fragil sin
librerias), las barras se dibujan con celdas de color -- el mismo recurso que
ya usaba el macro modDashboard.bas original (bloques de caracteres/celdas
coloreadas). Se ve y funciona igual para fines de revision e impresion/PPT.
"""
import datetime

from xlsx_writer import Workbook, Style

NAVY = "1B3A5C"
TEAL = "0B5C7B"
GOLD = "BB8617"
GRAY_BG = "F2F5F7"
GRAY_TXT = "5A6B78"
ROJO = "E74C3C"
AMBAR = "F39C12"
VERDE = "27AE60"
BLANCO = "FFFFFF"
AMARILLO_INPUT = "FFF6D6"

ESPEC_NOMBRES = {
    "MEC": "Mecanica", "ELE": "Electrica", "CNF": "Confiabilidad",
    "LIF": "Izaje", "LUB": "Lubricacion", "EXT": "Externos",
}

S_TITULO = Style(bold=True, size=14, color=BLANCO, bg=NAVY, align="left")
S_SUBTITULO = Style(size=9, color=GRAY_TXT, align="left")
S_SECCION = Style(bold=True, size=11, color=NAVY, align="left")
S_HEADER = Style(bold=True, size=9, color=BLANCO, bg=NAVY, align="center", border=True)
S_HEADER_L = Style(bold=True, size=9, color=BLANCO, bg=NAVY, align="left", border=True)
S_LABEL = Style(size=9, color="222222", align="left", border=True)
S_NUM = Style(size=9, color="222222", align="center", border=True, num_fmt="#,##0.0")
S_NUM0 = Style(size=9, color="222222", align="center", border=True, num_fmt="#,##0")
S_PCT = Style(size=9, color="222222", align="center", border=True, num_fmt="0.0%")
S_TOTAL_LABEL = Style(bold=True, size=9, color=GOLD, bg=NAVY, align="left", border=True)
S_TOTAL_NUM = Style(bold=True, size=9, color=GOLD, bg=NAVY, align="center", border=True, num_fmt="#,##0.0")
S_INPUT = Style(size=9, color="222222", align="center", border=True, bg=AMARILLO_INPUT, num_fmt="#,##0")
S_CARD_TITLE = Style(bold=True, size=10, color=NAVY, bg=GRAY_BG, align="left")
S_CARD_VALUE = Style(bold=True, size=18, color=GOLD, bg=GRAY_BG, align="left")
S_CARD_SUB = Style(size=8, color=TEAL, bg=GRAY_BG, align="left")


def _excel_date_str(serial):
    try:
        f = float(serial)
        d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(f))
        return d.strftime("%d/%m/%Y")
    except (TypeError, ValueError):
        return str(serial) if serial else ""


def _write_table_header(ws, row, col0, headers, aligns=None):
    for i, h in enumerate(headers):
        style = S_HEADER_L if (aligns and aligns[i] == "left") else S_HEADER
        ws.write(row, col0 + i, h, style=style)
    return row + 1


# ---------------------------------------------------------------------------
# Hoja KPI
# ---------------------------------------------------------------------------
def _sheet_kpi(wb, agg, capacidad):
    ws = wb.add_sheet("KPI")
    for c, w in enumerate([2, 26, 12, 12, 12, 10, 2, 12, 12, 12]):
        ws.set_col_width(c, w)

    semanas = agg["semanas"]
    n_sem = len(semanas)
    col_sem0 = 2  # columna C

    ws.write(1, 1, "KPI - PROGRAMA DE MANTENIMIENTO", style=S_TITULO)
    ws.merge(1, 1, 1, 1 + max(n_sem + 1, 3))
    ws.write(2, 1, "Generado automaticamente desde el IW37N cargado. Semanas: " + " | ".join(semanas), style=S_SUBTITULO)

    row = 5
    ws.write(row, 1, "RESUMEN GENERAL", style=S_SECCION)
    row += 1
    headers = ["Concepto"] + semanas + ["TOTAL"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left"] + ["center"] * (len(headers) - 1))
    fila_ot_total = row
    ws.write(row, 1, "Total OT programadas", style=S_LABEL)
    for i, sem in enumerate(semanas):
        ws.write(row, 2 + i, agg["ot_total_semana"][sem], style=S_NUM0)
    ws.write(row, 2 + n_sem, f"=SUM(C{row+1}:{_colletter(1+n_sem)}{row+1})", style=S_NUM0, formula=True)
    row += 1
    fila_hh_total = row
    ws.write(row, 1, "Total HH programadas", style=S_LABEL)
    for i, sem in enumerate(semanas):
        ws.write(row, 2 + i, agg["total_semana"][sem], style=S_NUM)
    ws.write(row, 2 + n_sem, f"=SUM(C{row+1}:{_colletter(1+n_sem)}{row+1})", style=S_NUM, formula=True)
    row += 2

    # --- Distribucion por Plan / Estrategia ---
    ws.write(row, 1, "DISTRIBUCION POR PLAN / ESTRATEGIA (HH)", style=S_SECCION)
    row += 1
    headers = ["Plan / Estrategia"] + [f"HH {s}" for s in semanas] + ["HH TOTAL", "% TOTAL"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left"] + ["center"] * (len(headers) - 1))
    fila_plan_ini = row
    for plan in agg["orden_plan"]:
        ws.write(row, 1, plan, style=S_LABEL)
        for i, sem in enumerate(semanas):
            v = agg["plan_piv"].get(plan, {}).get(sem, [0, 0])[0]
            ws.write(row, 2 + i, v, style=S_NUM)
        col_total = 2 + n_sem
        rng = f"C{row+1}:{_colletter(1+n_sem)}{row+1}"
        ws.write(row, col_total, f"=SUM({rng})", style=S_NUM, formula=True)
        ws.write(row, col_total + 1, f"=IFERROR({_colletter(col_total)}{row+1}/${_colletter(2+n_sem)}${fila_hh_total+1},0)",
                 style=S_PCT, formula=True)
        row += 1
    fila_plan_fin = row - 1
    row += 1

    # --- OT por Criticidad ---
    ws.write(row, 1, "OT POR CRITICIDAD", style=S_SECCION)
    row += 1
    headers = ["Criticidad"] + [f"OT {s}" for s in semanas] + ["OT TOTAL", f"HH TOTAL"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left"] + ["center"] * (len(headers) - 1))
    for crit in agg["orden_crit"]:
        ws.write(row, 1, crit, style=S_LABEL)
        for i, sem in enumerate(semanas):
            v = agg["crit_piv"].get(crit, {}).get(sem, [0, 0])[1]
            ws.write(row, 2 + i, v, style=S_NUM0)
        col_total = 2 + n_sem
        rng = f"C{row+1}:{_colletter(1+n_sem)}{row+1}"
        ws.write(row, col_total, f"=SUM({rng})", style=S_NUM0, formula=True)
        hh_total_crit = sum(agg["crit_piv"].get(crit, {}).get(s, [0, 0])[0] for s in semanas)
        ws.write(row, col_total + 1, hh_total_crit, style=S_NUM)
        row += 1
    row += 1

    # --- OT y HH por Especialidad ---
    ws.write(row, 1, "OT Y HH POR ESPECIALIDAD", style=S_SECCION)
    row += 1
    headers = ["Especialidad"] + [f"HH {s}" for s in semanas] + ["HH TOTAL"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left"] + ["center"] * (len(headers) - 1))
    fila_esp = {}
    for esp in agg["orden_esp"]:
        fila_esp[esp] = row
        nombre = f"{esp} - {ESPEC_NOMBRES.get(esp, esp)}"
        ws.write(row, 1, nombre, style=S_LABEL)
        for i, sem in enumerate(semanas):
            v = agg["esp_piv"].get(esp, {}).get(sem, [0, 0])[0]
            ws.write(row, 2 + i, v, style=S_NUM)
        col_total = 2 + n_sem
        rng = f"C{row+1}:{_colletter(1+n_sem)}{row+1}"
        ws.write(row, col_total, f"=SUM({rng})", style=S_NUM, formula=True)
        row += 1
    row += 1

    # --- Capacidad disponible (INPUT amarillo) ---
    ws.write(row, 1, "CAPACIDAD DISPONIBLE POR ESPECIALIDAD (ingreso manual - celdas amarillas)", style=S_SECCION)
    row += 1
    ws.write(row, 1, "HH realmente disponibles (dotacion x horas x dias). Editar libremente, el resto se recalcula solo.", style=S_SUBTITULO)
    row += 1
    headers = ["Especialidad"] + [f"Disp. {s}" for s in semanas] + ["TOTAL"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left"] + ["center"] * (len(headers) - 1))
    fila_cap = {}
    for esp in agg["orden_esp"]:
        fila_cap[esp] = row
        ws.write(row, 1, f"{esp} - {ESPEC_NOMBRES.get(esp, esp)}", style=S_LABEL)
        for i, sem in enumerate(semanas):
            v = (capacidad or {}).get(sem, {}).get(esp, 0)
            ws.write(row, 2 + i, v, style=S_INPUT)
        col_total = 2 + n_sem
        rng = f"C{row+1}:{_colletter(1+n_sem)}{row+1}"
        ws.write(row, col_total, f"=SUM({rng})", style=S_NUM, formula=True)
        row += 1
    row += 1

    # --- Carga vs Capacidad ---
    ws.write(row, 1, "CARGA VS CAPACIDAD POR ESPECIALIDAD", style=S_SECCION)
    row += 1
    headers = ["Especialidad", "HH Planeado", "HH Disponible", "% Carga", "Estado"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left", "center", "center", "center", "left"])
    fila_val = {}
    col_total_esp = 2 + n_sem
    col_total_cap = 2 + n_sem
    for esp in agg["orden_esp"]:
        fila_val[esp] = row
        r_esp = fila_esp[esp] + 1
        r_cap = fila_cap[esp] + 1
        ws.write(row, 1, f"{esp} - {ESPEC_NOMBRES.get(esp, esp)}", style=S_LABEL)
        ws.write(row, 2, f"={_colletter(col_total_esp)}{r_esp}", style=S_NUM, formula=True)
        ws.write(row, 3, f"={_colletter(col_total_cap)}{r_cap}", style=S_NUM, formula=True)
        ws.write(row, 4, f"=IFERROR(C{row+1}/D{row+1},0)", style=S_PCT, formula=True)
        ws.write(row, 5, f'=IF(D{row+1}=0,"Sin datos",IF(C{row+1}>D{row+1},"Excede capacidad","Dentro de capacidad"))', style=S_LABEL, formula=True)
        ws.conditional_text(row, 5, row, 5, "Excede", bg=ROJO, color=BLANCO)
        row += 1
    fila_val_ini, fila_val_fin = min(fila_val.values()), max(fila_val.values())
    ws.write(row, 1, "GLOBAL", style=S_TOTAL_LABEL)
    ws.write(row, 2, f"=SUM(C{fila_val_ini+1}:C{fila_val_fin+1})", style=S_TOTAL_NUM, formula=True)
    ws.write(row, 3, f"=SUM(D{fila_val_ini+1}:D{fila_val_fin+1})", style=S_TOTAL_NUM, formula=True)
    ws.write(row, 4, f"=IFERROR(C{row+1}/D{row+1},0)", style=Style(**{**S_TOTAL_NUM.__dict__, "num_fmt": "0.0%"}), formula=True)
    ws.write(row, 5, f'=IF(D{row+1}=0,"Sin datos",IF(C{row+1}>D{row+1},"Excede capacidad","Dentro de capacidad"))',
             style=Style(**{**S_TOTAL_LABEL.__dict__}), formula=True)
    fila_global_validacion = row
    row += 1

    # Conclusion: NO si CUALQUIER especialidad individual excede su capacidad
    # (no solo si el total global la excede -- una especialidad puede estar
    # sobrecargada aunque el total general este holgado).
    fila_conclusion = row
    ws.write(row, 1, "CONCLUSION", style=S_LABEL)
    ws.write(
        row, 2,
        f'=IF(COUNTIF(F{fila_val_ini+1}:F{fila_val_fin+1},"Excede capacidad")>0,"NO","SI")',
        style=S_LABEL, formula=True,
    )
    ws.merge(row, 2, row, 3)
    row += 2

    # --- Meta de mezcla del programa ---
    ws.write(row, 1, "META DE MEZCLA DEL PROGRAMA (editable)", style=S_SECCION)
    row += 1
    headers = ["Categoria", "Meta %", "Real % ", "Diferencia"]
    row = _write_table_header(ws, row, 1, headers, aligns=["left", "center", "center", "center"])
    fila_meta = row
    metas = [("Preventivo (Plan 52 Semanas)", 0.50, "Plan 52 Semanas"),
             ("Backlog", 0.25, "Backlog")]
    filas_plan_por_nombre = {p: fila_plan_ini + i for i, p in enumerate(agg["orden_plan"])}
    for nombre, meta, plan_key in metas:
        ws.write(row, 1, nombre, style=S_LABEL)
        ws.write(row, 2, meta, style=S_INPUT.__class__(**{**S_INPUT.__dict__, "num_fmt": "0%"}))
        if plan_key in filas_plan_por_nombre:
            r_plan = filas_plan_por_nombre[plan_key] + 1
            col_pct = 2 + n_sem + 1
            ws.write(row, 3, f"={_colletter(col_pct)}{r_plan}", style=S_PCT, formula=True)
        else:
            ws.write(row, 3, 0, style=S_PCT)
        ws.write(row, 4, f"=C{row+1}-D{row+1}" if False else f"=D{row+1}-C{row+1}", style=S_PCT, formula=True)
        row += 1
    row += 1

    # --- Indicador SMRP: Proactivo vs Reactivo ---
    ws.write(row, 1, "INDICADOR SMRP - PROACTIVO VS REACTIVO", style=S_SECCION)
    row += 1
    smrp = agg["smrp"]
    row = _write_table_header(ws, row, 1, ["Concepto", "Valor"], aligns=["left", "center"])
    fila_smrp = row
    ws.write(row, 1, "OT totales del programa", style=S_LABEL)
    ws.write(row, 2, smrp["ot_total"], style=S_NUM0)
    row += 1
    ws.write(row, 1, "HH Proactivo (Plan52 + Predictivo + Plan Confiab.)", style=S_LABEL)
    ws.write(row, 2, smrp["pct_proactivo"], style=S_PCT)
    row += 1
    ws.write(row, 1, "HH Reactivo (Correctivo + Backlog)", style=S_LABEL)
    ws.write(row, 2, smrp["pct_reactivo"], style=S_PCT)
    row += 1
    ws.write(row, 1, "HH Predictivo (CBM)", style=S_LABEL)
    ws.write(row, 2, smrp["hh_predictivo"], style=S_NUM)
    row += 1
    ws.write(row, 1, "OT con 'CBM' en descripcion/tipo", style=S_LABEL)
    ws.write(row, 2, agg["cbm_total"], style=S_NUM0)
    fila_cbm = row
    row += 2

    # --- Relacion Planta x Criticidad ---
    ws.write(row, 1, "RELACION PLANTA x CRITICIDAD", style=S_SECCION)
    row += 1
    row = _write_table_header(ws, row, 1, ["Planta", "OT Total", "OT Critica (A+B)", "% Critica"],
                               aligns=["left", "center", "center", "center"])
    fila_planta = {}
    nombres_planta = {"300": "300 (Procesos)", "600": "600 (Pasta)"}
    for gp, d in sorted(agg["planta_crit"].items()):
        fila_planta[gp] = row
        ws.write(row, 1, nombres_planta.get(str(gp), str(gp)), style=S_LABEL)
        ws.write(row, 2, d["ot_total"], style=S_NUM0)
        ws.write(row, 3, d["ot_ab"], style=S_NUM0)
        ws.write(row, 4, d["pct_ab"], style=S_PCT)
        row += 1
    row += 1

    return {
        "fila_hh_total": fila_hh_total, "col_total_sem": 2 + n_sem,
        "fila_ot_total": fila_ot_total,
        "fila_val": fila_val, "fila_global_validacion": fila_global_validacion,
        "fila_conclusion": fila_conclusion,
        "fila_esp": fila_esp, "fila_cap": fila_cap,
        "fila_plan_por_nombre": filas_plan_por_nombre, "fila_meta": fila_meta,
        "col_pct_plan": 2 + n_sem + 1,
        "fila_smrp": fila_smrp, "fila_cbm": fila_cbm, "fila_planta": fila_planta,
    }


def _colletter(idx):
    letters = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


# ---------------------------------------------------------------------------
# Hoja VALIDACION
# ---------------------------------------------------------------------------
def _sheet_validacion(wb, agg, kpi_refs):
    ws = wb.add_sheet("VALIDACION")
    for c, w in enumerate([2, 26, 14, 14, 12, 22]):
        ws.set_col_width(c, w)

    ws.write(1, 1, "VALIDACION DEL PROGRAMA", style=S_TITULO)
    ws.merge(1, 1, 1, 5)
    ws.write(2, 1, "Para revision y aprobacion antes de pasar a ejecucion.", style=S_SUBTITULO)

    row = 4
    r_conc = kpi_refs["fila_conclusion"] + 1
    ws.write(row, 1, f'=IF(KPI!C{r_conc}="NO","NO - hay especialidades que exceden su capacidad disponible","SI - la carga planeada cabe dentro de la capacidad disponible")',
             style=Style(bold=True, size=12, color=BLANCO, bg=VERDE, align="left"), formula=True)
    ws.merge(row, 1, row, 5)
    ws.conditional_text(row, 1, row, 1, "NO -", bg=ROJO)
    row += 2

    ws.write(row, 1, "1. CARGA VS CAPACIDAD POR ESPECIALIDAD", style=S_SECCION)
    row += 1
    row = _write_table_header(ws, row, 1, ["Especialidad", "HH Planeado", "HH Disponible", "% Carga", "Estado"],
                               aligns=["left", "center", "center", "center", "left"])
    for esp, r_kpi in kpi_refs["fila_val"].items():
        r = r_kpi + 1
        ws.write(row, 1, f"{esp} - {ESPEC_NOMBRES.get(esp, esp)}", style=S_LABEL)
        ws.write(row, 2, f"=KPI!C{r}", style=S_NUM, formula=True)
        ws.write(row, 3, f"=KPI!D{r}", style=S_NUM, formula=True)
        ws.write(row, 4, f"=KPI!E{r}", style=S_PCT, formula=True)
        ws.write(row, 5, f"=KPI!F{r}", style=S_LABEL, formula=True)
        ws.conditional_text(row, 5, row, 5, "Excede", bg=ROJO, color=BLANCO)
        row += 1
    row += 1

    ws.write(row, 1, "2. MEZCLA DEL PROGRAMA VS META", style=S_SECCION)
    row += 1
    row = _write_table_header(ws, row, 1, ["Categoria", "Meta %", "Real %", "Diferencia"],
                               aligns=["left", "center", "center", "center"])
    r0 = kpi_refs["fila_meta"] + 1
    for i in range(2):
        r = r0 + i
        ws.write(row, 1, f"=KPI!B{r}", style=S_LABEL, formula=True)
        ws.write(row, 2, f"=KPI!C{r}", style=S_PCT, formula=True)
        ws.write(row, 3, f"=KPI!D{r}", style=S_PCT, formula=True)
        ws.write(row, 4, f"=KPI!E{r}", style=S_PCT, formula=True)
        row += 1
    row += 2

    ws.write(row, 1, "3. APROBACION PARA EJECUCION", style=S_SECCION)
    row += 1
    for cargo in ["Jefe de Ejecucion Mecanica", "Jefe de Ejecucion Electrica", "Superintendente de Mantenimiento"]:
        ws.write(row, 1, cargo, style=S_LABEL)
        ws.write(row, 3, "Nombre / Firma:", style=S_LABEL)
        ws.write(row, 4, "", style=Style(border=True))
        ws.merge(row, 4, row, 5)
        row += 1


# ---------------------------------------------------------------------------
# Hoja DASHBOARD
# ---------------------------------------------------------------------------
def _card(ws, row, col, ancho, titulo, formula_valor, formula_sub, num_fmt="#,##0"):
    ws.write(row, col, titulo, style=S_CARD_TITLE)
    ws.merge(row, col, row, col + ancho - 1)
    ws.write(row + 1, col, formula_valor, style=Style(**{**S_CARD_VALUE.__dict__, "num_fmt": num_fmt}), formula=True)
    ws.merge(row + 1, col, row + 1, col + ancho - 1)
    ws.write(row + 2, col, formula_sub, style=S_CARD_SUB, formula=True)
    ws.merge(row + 2, col, row + 2, col + ancho - 1)


def _sheet_dashboard(wb, agg, kpi_refs):
    ws = wb.add_sheet("DASHBOARD")
    for c in range(1, 9):
        ws.set_col_width(c, 14)

    ws.write(1, 1, "DASHBOARD - RESUMEN EJECUTIVO", style=S_TITULO)
    ws.merge(1, 1, 1, 8)

    r_conc = kpi_refs["fila_conclusion"] + 1
    ws.write(3, 1, f'=IF(KPI!C{r_conc}="NO","NO cabe en la capacidad disponible","SI cabe en la capacidad disponible")',
             style=Style(bold=True, size=11, color=BLANCO, bg=VERDE, align="left"), formula=True)
    ws.merge(3, 1, 3, 8)
    ws.conditional_text(3, 1, 3, 1, "NO cabe", bg=ROJO)
    row = 5

    ws.write(row, 1, "COMPOSICION DEL PROGRAMA", style=S_SECCION)
    row += 1
    col_total_sem = kpi_refs["col_total_sem"]
    col_pct = kpi_refs["col_pct_plan"]
    for i, plan in enumerate(["Plan 52 Semanas", "Correctivo programado", "Backlog"]):
        if plan in kpi_refs["fila_plan_por_nombre"]:
            r = kpi_refs["fila_plan_por_nombre"][plan] + 1
            _card(ws, row, 1 + i * 2, 2, plan, f"=KPI!{_colletter(col_pct)}{r}", f'="HH: "&TEXT(KPI!{_colletter(col_total_sem)}{r},"#,##0")', num_fmt="0.0%")
    r_hh_total = kpi_refs["fila_hh_total"] + 1
    _card(ws, row, 7, 2, "TOTAL HH", f"=KPI!{_colletter(col_total_sem)}{r_hh_total}", '="OT: "&TEXT(KPI!C' + str(kpi_refs['fila_ot_total']+1) + ',"#,##0")')
    row += 4

    ws.write(row, 1, "HH POR ESPECIALIDAD", style=S_SECCION)
    row += 1
    col = 1
    for esp, r_kpi in kpi_refs["fila_esp"].items():
        r = r_kpi + 1
        _card(ws, row, col, 2, f"{esp} - {ESPEC_NOMBRES.get(esp,esp)}", f"=KPI!{_colletter(col_total_sem)}{r}", '="HH totales"')
        col += 2
        if col > 7:
            col = 1
            row += 3
    row += 4

    ws.write(row, 1, "VALIDACION CARGA VS CAPACIDAD", style=S_SECCION)
    row += 1
    col = 1
    for esp, r_kpi in kpi_refs["fila_val"].items():
        r = r_kpi + 1
        _card(ws, row, col, 2, f"% Carga {esp}", f"=KPI!E{r}", f"=KPI!F{r}", num_fmt="0.0%")
        col += 2
        if col > 7:
            col = 1
            row += 3
    row += 4

    ws.write(row, 1, "INDICADOR SMRP - PROACTIVO VS REACTIVO", style=S_SECCION)
    row += 1
    r0 = kpi_refs["fila_smrp"] + 1
    _card(ws, row, 1, 2, "OT totales", f"=KPI!C{r0}", '="del programa"')
    _card(ws, row, 3, 2, "HH Proactivo", f"=KPI!C{r0+1}", '="Plan52+Predictivo+Confiab."', num_fmt="0.0%")
    _card(ws, row, 5, 2, "HH Reactivo", f"=KPI!C{r0+2}", '="Correctivo+Backlog"', num_fmt="0.0%")
    r_cbm = kpi_refs["fila_cbm"] + 1
    _card(ws, row, 7, 2, "OT con CBM", f"=KPI!C{r_cbm}", '="en descripcion/tipo"')
    row += 4

    ws.write(row, 1, "RELACION PLANTA x CRITICIDAD", style=S_SECCION)
    row += 1
    col = 1
    for gp, r_kpi in kpi_refs["fila_planta"].items():
        r = r_kpi + 1
        nombre = {"300": "Planta 300 (Procesos)", "600": "Planta 600 (Pasta)"}.get(str(gp), str(gp))
        _card(ws, row, col, 2, nombre, f"=KPI!C{r}&\" OT\"", f'="% critica A+B: "&TEXT(KPI!E{r},"0.0%")')
        col += 2
        if col > 7:
            col = 1
            row += 3


# ---------------------------------------------------------------------------
# Hoja TABLA_AREAS
# ---------------------------------------------------------------------------
def _sheet_tabla_areas(wb, agg):
    ws = wb.add_sheet("TABLA_AREAS")
    widths = [2, 4, 12, 10, 10, 40, 8]
    for c, w in enumerate(widths):
        ws.set_col_width(c, w)

    ws.write(1, 1, "ACTIVIDADES RELEVANTES (EXCLUYE PLAN 52 SEMANAS)", style=S_TITULO)
    ws.merge(1, 1, 1, 6)
    ws.write(2, 1, "Top 12 por HH, combinando todas las semanas cargadas.", style=S_SUBTITULO)
    row = 4
    row = _write_table_header(ws, row, 1, ["#", "Semana", "Area", "Especialidad", "Descripcion", "HH"],
                               aligns=["center", "center", "left", "center", "left", "center"])
    for i, f in enumerate(agg["top_actividades"], start=1):
        ws.write(row, 1, i, style=S_NUM0)
        ws.write(row, 2, f["Revision"], style=S_LABEL)
        ws.write(row, 3, f["Area"], style=S_LABEL)
        ws.write(row, 4, f["Especialidad"], style=Style(**{**S_LABEL.__dict__, "align": "center"}))
        ws.write(row, 5, f["Descripcion"][:80], style=S_LABEL)
        ws.write(row, 6, f["HH"], style=S_NUM)
        row += 1
    row += 2

    ws.write(row, 1, "LINEA DE TIEMPO - HITOS CRITICOS (Criticidad A)", style=S_TITULO)
    ws.merge(row, 1, row, 6)
    row += 1
    ws.write(row, 1, "Top 12 OT de Criticidad A (excluye Plan 52 Semanas), ordenadas por fecha.", style=S_SUBTITULO)
    row += 2
    row = _write_table_header(ws, row, 1, ["#", "Fecha", "Area", "Especialidad", "Descripcion", "HH"],
                               aligns=["center", "center", "left", "center", "left", "center"])
    for i, f in enumerate(agg["top_timeline"], start=1):
        ws.write(row, 1, i, style=S_NUM0)
        ws.write(row, 2, _excel_date_str(f["Fecha"]), style=Style(**{**S_LABEL.__dict__, "align": "center"}))
        ws.write(row, 3, f["Area"], style=S_LABEL)
        ws.write(row, 4, f["Especialidad"], style=Style(**{**S_LABEL.__dict__, "align": "center"}))
        ws.write(row, 5, f["Descripcion"][:80], style=S_LABEL)
        ws.write(row, 6, f["HH"], style=S_NUM)
        row += 1


# ---------------------------------------------------------------------------
# Hoja GRAFICOS (barras dibujadas con celdas de color, sin objetos de grafico
# nativos de Excel -- mismo recurso que el macro original modDashboard.bas).
# ---------------------------------------------------------------------------
def _barra_celdas(ws, row, col, pct, ancho=20, color=NAVY):
    pct = max(0, min(100, pct))
    llenas = round(ancho * pct / 100)
    for i in range(ancho):
        style = Style(bg=color if i < llenas else "E3E9ED")
        ws.write(row, col + i, "", style=style)


def sheet_graficos_valores(wb, agg, kpi_refs, validacion):
    ws = wb.add_sheet("GRAFICOS")
    ws.set_col_width(1, 24)
    for c in range(2, 24):
        ws.set_col_width(c, 3)

    ws.write(1, 1, "HH PLANEADO vs HH DISPONIBLE (por especialidad)", style=S_TITULO)
    ws.merge(1, 1, 1, 23)
    row = 3
    row = _write_table_header(ws, row, 1, ["Especialidad", "Planeado", "Disponible", "Comparacion visual"],
                               aligns=["left", "center", "center", "left"])
    ws.merge(row - 1, 4, row - 1, 23)

    max_val = max([f["planeado"] for f in validacion["filas"]] + [f["disponible"] for f in validacion["filas"]] + [1])
    for f in validacion["filas"]:
        ws.write(row, 1, f"{f['especialidad']} - {ESPEC_NOMBRES.get(f['especialidad'], f['especialidad'])}", style=S_LABEL)
        ws.write(row, 2, f["planeado"], style=S_NUM)
        ws.write(row, 3, f["disponible"] if f["tiene_dato"] else 0, style=S_NUM)
        pct_plan = f["planeado"] / max_val * 100
        _barra_celdas(ws, row, 4, pct_plan, ancho=20, color=NAVY if f["estado"] != "Excede capacidad" else ROJO)
        row += 1
    row += 2

    ws.write(row, 1, "% CARGA vs 100% DE CAPACIDAD", style=S_TITULO)
    ws.merge(row, 1, row, 23)
    row += 2
    row = _write_table_header(ws, row, 1, ["Especialidad", "% Carga", "Barra (100% = capacidad completa)"],
                               aligns=["left", "center", "left"])
    ws.merge(row - 1, 3, row - 1, 23)
    for f in validacion["filas"]:
        ws.write(row, 1, f"{f['especialidad']} - {ESPEC_NOMBRES.get(f['especialidad'], f['especialidad'])}", style=S_LABEL)
        pct = f["pct"] * 100
        ws.write(row, 2, f["pct"], style=S_PCT)
        color = ROJO if pct > 100 else (AMBAR if pct > 85 else VERDE)
        _barra_celdas(ws, row, 3, min(pct, 100), ancho=20, color=color)
        row += 1

    return ws


# ---------------------------------------------------------------------------
# Hoja LIBRO -- version "todo en una hoja" con tema oscuro, equivalente al
# resultado del macro modDashboard.bas del primer libro (y al dashboard.html):
# banner, tarjetas KPI, HH por area/especialidad, comparativo semanal, matriz
# area x especialidad, criticidad/plan, y Top actividades por HH.
# ---------------------------------------------------------------------------
COL_FONDO = "1C2833"
COL_HEADER = "1A5276"
COL_PANEL = "212F3D"
COL_PANEL2 = "1A252F"
COL_DORADO = "F1C40F"
COL_BLANCO2 = "FFFFFF"
COL_GRIS2 = "AEB6BF"

S_L_TITULO = Style(bold=True, size=16, color=COL_BLANCO2, bg=COL_HEADER, align="left")
S_L_SUB = Style(size=9, color=COL_DORADO, bg=COL_HEADER, align="left")
S_L_SECCION = Style(bold=True, size=11, color=COL_DORADO, bg=COL_FONDO, align="left")
S_L_HEADER = Style(bold=True, size=9, color=COL_BLANCO2, bg=COL_HEADER, align="center")
S_L_HEADER_L = Style(bold=True, size=9, color=COL_BLANCO2, bg=COL_HEADER, align="left")


def _libro_fila(ws, row, colorfila):
    return Style(size=9, color=COL_BLANCO2, bg=colorfila, align="center")


def _sheet_libro(wb, agg):
    ws = wb.add_sheet("LIBRO")
    ws.set_col_width(0, 3)
    ws.set_col_width(1, 20)
    for c in range(2, 12):
        ws.set_col_width(c, 13)

    semanas = agg["semanas"]
    n_areas, n_esp = len(agg["areas"]), len(agg["especialidades"])
    max_area = max((v for _, v in agg["total_area"]), default=1) or 1
    max_esp = max((v for _, v in agg["total_espec"]), default=1) or 1

    ws.write(1, 1, f"DASHBOARD MANTENIMIENTO -- {' | '.join(semanas)}", style=S_L_TITULO)
    ws.merge(1, 1, 1, 10)
    ws.set_row_height(1, 26)
    ws.write(2, 1, f"Total HH: {agg['suma_total']:,.0f}   |   Semanas: {len(semanas)}   |   Areas: {n_areas}", style=S_L_SUB)
    ws.merge(2, 1, 2, 10)
    ws.set_row_height(2, 18)
    row = 4

    # --- Tarjetas KPI por semana ---
    col = 1
    for sem in semanas:
        ws.write(row, col, sem, style=Style(bold=True, size=9, color=COL_BLANCO2, bg=COL_HEADER, align="left"))
        ws.write(row + 1, col, f"{agg['total_semana'][sem]:,.0f} HH", style=Style(bold=True, size=14, color=COL_DORADO, bg=COL_PANEL, align="left"))
        col += 1
    ws.write(row, col, "TOTAL", style=Style(bold=True, size=9, color=COL_BLANCO2, bg=COL_HEADER, align="left"))
    ws.write(row + 1, col, f"{agg['suma_total']:,.0f} HH", style=Style(bold=True, size=14, color=COL_DORADO, bg=COL_PANEL, align="left"))
    row += 4

    # --- HH por area / especialidad ---
    ws.write(row, 1, ">> HH POR AREA", style=S_L_SECCION)
    ws.write(row, 7, ">> HH POR ESPECIALIDAD", style=S_L_SECCION)
    row += 1
    ws.write(row, 1, "AREA", style=S_L_HEADER_L)
    ws.write(row, 2, "HH", style=S_L_HEADER)
    ws.write(row, 3, "%", style=S_L_HEADER)
    ws.write(row, 7, "ESPEC.", style=S_L_HEADER_L)
    ws.write(row, 8, "HH", style=S_L_HEADER)
    ws.write(row, 9, "%", style=S_L_HEADER)
    row += 1
    n_filas = max(n_areas, n_esp)
    for i in range(n_filas):
        colorfila = COL_PANEL if i % 2 == 0 else COL_PANEL2
        for c in range(1, 12):
            ws.write(row, c, "", style=Style(bg=colorfila))
        if i < n_areas:
            area, val = agg["total_area"][i]
            pct = val / agg["suma_total"] * 100 if agg["suma_total"] else 0
            color = ROJO if val > 200 else (AMBAR if val > 100 else COL_BLANCO2)
            ws.write(row, 1, area, style=Style(size=9, color=COL_BLANCO2, bg=colorfila, align="left"))
            ws.write(row, 2, f"{val:,.1f}", style=Style(size=9, color=color, bg=colorfila, align="center", bold=True))
            ws.write(row, 3, f"{pct:.1f}%", style=Style(size=8, color=COL_GRIS2, bg=colorfila, align="center"))
        if i < n_esp:
            esp, val = agg["total_espec"][i]
            pct = val / agg["suma_total"] * 100 if agg["suma_total"] else 0
            color = ESPEC_COLOR = {"MEC": ROJO, "ELE": "2E86C1", "CNF": "8E44AD", "LIF": "16A085", "LUB": AMBAR, "EXT": COL_GRIS2}.get(esp, COL_DORADO)
            ws.write(row, 7, ESPEC_NOMBRES.get(esp, esp), style=Style(size=9, color=COL_BLANCO2, bg=colorfila, align="left"))
            ws.write(row, 8, f"{val:,.1f}", style=Style(size=9, color=color, bg=colorfila, align="center", bold=True))
            ws.write(row, 9, f"{pct:.1f}%", style=Style(size=8, color=COL_GRIS2, bg=colorfila, align="center"))
        row += 1
    row += 1

    # --- Comparativo HH por area y semana ---
    ws.write(row, 1, ">> COMPARATIVO HH POR AREA Y SEMANA", style=S_L_SECCION)
    ws.merge(row, 1, row, 10)
    row += 1
    ws.write(row, 1, "AREA", style=S_L_HEADER_L)
    for i, sem in enumerate(semanas):
        ws.write(row, 2 + i, sem, style=S_L_HEADER)
    if len(semanas) >= 2:
        ws.write(row, 2 + len(semanas), "DELTA HH", style=S_L_HEADER)
        ws.write(row, 3 + len(semanas), "D%", style=S_L_HEADER)
    row += 1
    for i, area in enumerate(agg["areas"]):
        colorfila = COL_PANEL if i % 2 == 0 else COL_PANEL2
        for c in range(1, 12):
            ws.write(row, c, "", style=Style(bg=colorfila))
        ws.write(row, 1, area, style=Style(size=9, color=COL_BLANCO2, bg=colorfila, align="left"))
        vals = agg["matriz_area"].get(area, {})
        for j, sem in enumerate(semanas):
            v = vals.get(sem, 0)
            color = ROJO if v > 150 else (AMBAR if v > 80 else (COL_BLANCO2 if v > 0 else COL_GRIS2))
            txt = f"{v:,.1f}" if v > 0 else "-"
            ws.write(row, 2 + j, txt, style=Style(size=9, color=color, bg=colorfila, align="center"))
        if len(semanas) >= 2:
            v1, v2 = vals.get(semanas[0], 0), vals.get(semanas[1], 0)
            delta = v2 - v1
            dcolor = ROJO if delta > 0 else (VERDE if delta < 0 else COL_GRIS2)
            dpct = f"{(delta/v1*100):+.0f}%" if v1 else ("+100%" if v2 else "-")
            ws.write(row, 2 + len(semanas), f"{delta:+,.1f}", style=Style(size=9, color=dcolor, bg=colorfila, align="center", bold=True))
            ws.write(row, 3 + len(semanas), dpct, style=Style(size=9, color=dcolor, bg=colorfila, align="center"))
        row += 1
    row += 2

    # --- Matriz Area x Especialidad, primera semana (o unica) ---
    for sem in semanas:
        m = agg["matriz_ae"].get(sem, {})
        cols = [c for c in agg["especialidades"] if any(c in m.get(a, {}) for a in m)]
        ws.write(row, 1, f">> MATRIZ AREA x ESPECIALIDAD (HH) -- {sem}", style=S_L_SECCION)
        ws.merge(row, 1, row, 10)
        row += 1
        ws.write(row, 1, "AREA \\ ESP.", style=S_L_HEADER_L)
        for i, c in enumerate(cols[:8]):
            ws.write(row, 2 + i, c, style=S_L_HEADER)
        ws.write(row, 10, "TOTAL", style=S_L_HEADER)
        row += 1
        area_tot = sorted(m.keys(), key=lambda a: -sum(m[a].values()))[:10]
        for i, area in enumerate(area_tot):
            colorfila = COL_PANEL if i % 2 == 0 else COL_PANEL2
            for c in range(1, 12):
                ws.write(row, c, "", style=Style(bg=colorfila))
            ws.write(row, 1, area, style=Style(size=8, color=COL_BLANCO2, bg=colorfila, align="left"))
            fila = m[area]
            for j, c in enumerate(cols[:8]):
                v = fila.get(c, 0)
                color = ROJO if v > 80 else (AMBAR if v > 30 else (COL_BLANCO2 if v > 0 else COL_GRIS2))
                txt = f"{v:,.0f}" if v > 0 else "-"
                ws.write(row, 2 + j, txt, style=Style(size=9, color=color, bg=colorfila, align="center"))
            ws.write(row, 10, f"{sum(fila.values()):,.0f}", style=Style(size=9, color=COL_DORADO, bg=colorfila, align="center", bold=True))
            row += 1
        row += 1

    # --- Distribucion Criticidad / Plan ---
    ws.write(row, 1, ">> DISTRIBUCION POR CRITICIDAD", style=S_L_SECCION)
    ws.write(row, 7, ">> HH POR TIPO DE ESTRATEGIA", style=S_L_SECCION)
    row += 1
    ws.write(row, 1, "CRIT.", style=S_L_HEADER_L)
    ws.write(row, 2, "HH", style=S_L_HEADER)
    ws.write(row, 3, "%", style=S_L_HEADER)
    ws.write(row, 7, "ESTRATEGIA", style=S_L_HEADER_L)
    ws.write(row, 8, "HH", style=S_L_HEADER)
    ws.write(row, 9, "%", style=S_L_HEADER)
    row += 1
    suma_crit = sum(v for _, v in agg["total_crit"]) or 1
    suma_plan = sum(v for _, v in agg["total_plan"]) or 1
    crit_colors = {"A": ROJO, "B": AMBAR, "C": VERDE}
    n_filas2 = max(len(agg["total_crit"]), len(agg["total_plan"]))
    for i in range(n_filas2):
        colorfila = COL_PANEL if i % 2 == 0 else COL_PANEL2
        for c in range(1, 12):
            ws.write(row, c, "", style=Style(bg=colorfila))
        if i < len(agg["total_crit"]):
            crit, val = agg["total_crit"][i]
            pct = val / suma_crit * 100
            color = crit_colors.get(crit, COL_GRIS2)
            ws.write(row, 1, crit, style=Style(size=9, color=color, bg=colorfila, align="left", bold=True))
            ws.write(row, 2, f"{val:,.1f}", style=Style(size=9, color=color, bg=colorfila, align="center", bold=True))
            ws.write(row, 3, f"{pct:.1f}%", style=Style(size=8, color=COL_GRIS2, bg=colorfila, align="center"))
        if i < len(agg["total_plan"]):
            plan, val = agg["total_plan"][i]
            pct = val / suma_plan * 100
            ws.write(row, 7, plan, style=Style(size=9, color=COL_BLANCO2, bg=colorfila, align="left"))
            ws.write(row, 8, f"{val:,.1f}", style=Style(size=9, color=COL_BLANCO2, bg=colorfila, align="center"))
            ws.write(row, 9, f"{pct:.1f}%", style=Style(size=8, color=COL_GRIS2, bg=colorfila, align="center"))
        row += 1
    row += 1

    # --- Top actividades por HH (excluye Plan 52 Semanas) ---
    ws.write(row, 1, ">> TOP ACTIVIDADES POR HH (excluye Plan 52 Semanas)", style=S_L_SECCION)
    ws.merge(row, 1, row, 10)
    row += 1
    ws.write(row, 1, "#", style=S_L_HEADER)
    ws.write(row, 2, "OT", style=S_L_HEADER)
    ws.write(row, 3, "AREA", style=S_L_HEADER_L)
    ws.write(row, 4, "ESPEC.", style=S_L_HEADER)
    ws.write(row, 5, "HH", style=S_L_HEADER)
    ws.write(row, 6, "DESCRIPCION", style=S_L_HEADER_L)
    ws.merge(row, 6, row, 10)
    row += 1
    for i, f in enumerate(agg["top_actividades"], start=1):
        colorfila = COL_PANEL if i % 2 == 0 else COL_PANEL2
        for c in range(1, 12):
            ws.write(row, c, "", style=Style(bg=colorfila))
        color = ROJO if f["HH"] >= 20 else (AMBAR if f["HH"] >= 10 else COL_BLANCO2)
        ws.write(row, 1, i, style=Style(size=9, color=COL_GRIS2, bg=colorfila, align="center"))
        ws.write(row, 2, f["OT"], style=Style(size=8, color=COL_BLANCO2, bg=colorfila, align="center"))
        ws.write(row, 3, f["Area"], style=Style(size=8, color=COL_BLANCO2, bg=colorfila, align="left"))
        ws.write(row, 4, f["Especialidad"], style=Style(size=9, color=COL_BLANCO2, bg=colorfila, align="center"))
        ws.write(row, 5, f"{f['HH']:,.0f}", style=Style(size=9, color=color, bg=colorfila, align="center", bold=True))
        desc = f["Descripcion"][:55] + "..." if len(f["Descripcion"]) > 55 else f["Descripcion"]
        ws.write(row, 6, desc, style=Style(size=8, color=COL_BLANCO2, bg=colorfila, align="left"))
        ws.merge(row, 6, row, 10)
        row += 1

    # --- Fondo oscuro solo hasta donde realmente hay contenido (no toda la
    # hoja) -- rellena los huecos (filas separadoras) sin dejar un bloque
    # gigante de color vacio despues de la ultima tabla.
    fila_final = ws.max_row()
    for r in range(0, fila_final + 2):
        for c in range(0, 12):
            if (r, c) not in ws.cells:
                ws.write(r, c, "", style=Style(bg=COL_FONDO))


# ---------------------------------------------------------------------------
# API principal
# ---------------------------------------------------------------------------
def build_workbook(agg, validacion, capacidad, path):
    wb = Workbook()
    kpi_refs = _sheet_kpi(wb, agg, capacidad)
    _sheet_dashboard(wb, agg, kpi_refs)
    _sheet_validacion(wb, agg, kpi_refs)
    _sheet_tabla_areas(wb, agg)
    sheet_graficos_valores(wb, agg, kpi_refs, validacion)
    _sheet_libro(wb, agg)
    wb.save(path)
