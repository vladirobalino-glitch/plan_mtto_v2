# -*- coding: utf-8 -*-
"""Genera el dashboard HTML a partir del resultado de core.aggregate(). Sin
dependencias externas (solo libreria estandar)."""
import datetime
import html

NAVY = "#1B3A5C"
TEAL = "#0B5C7B"
GOLD = "#BB8617"
GRAY_BG = "#F2F5F7"
GRAY_TXT = "#5A6B78"
ROJO = "#E74C3C"
AMBAR = "#F39C12"
VERDE = "#27AE60"
BLANCO = "#FFFFFF"

ESPEC_NOMBRES = {
    "CNF": "CNF - Confiabilidad", "ELE": "ELE - Electrica", "EXT": "EXT - Externos",
    "LIF": "LIF - Izaje", "LUB": "LUB - Lubricacion", "MEC": "MEC - Mecanica",
}
ESPEC_COLOR = {
    "CNF": "#8E44AD", "ELE": "#2E86C1", "EXT": "#AEB6BF",
    "LIF": "#16A085", "LUB": AMBAR, "MEC": ROJO,
}


def _e(x):
    return html.escape(str(x))


def _bar(pct, color=NAVY, bg="#E3E9ED"):
    pct = max(0, min(100, pct))
    return (
        f'<div style="background:{bg};border-radius:4px;height:10px;width:100%;overflow:hidden;">'
        f'<div style="background:{color};height:10px;width:{pct:.1f}%;"></div></div>'
    )


def _card(title, value, sub, accent=GOLD):
    return f"""
    <div class="kpi-card">
      <div class="kpi-title">{_e(title)}</div>
      <div class="kpi-value" style="color:{accent}">{_e(value)}</div>
      <div class="kpi-sub">{_e(sub)}</div>
    </div>"""


def _validacion_html(val):
    if val is None:
        return ""
    estado_color = {"Excede capacidad": ROJO, "Dentro de capacidad": VERDE, "Sin datos": GRAY_TXT}
    estado_icono = {"Excede capacidad": "\u26a0", "Dentro de capacidad": "\u2713", "Sin datos": "\u2013"}

    filas = ""
    for f in val["filas"]:
        color = estado_color[f["estado"]]
        icono = estado_icono[f["estado"]]
        nombre = ESPEC_NOMBRES.get(f["especialidad"], f["especialidad"])
        disp_txt = f"{f['disponible']:,.0f}" if f["tiene_dato"] else "-"
        pct_txt = f"{f['pct']*100:,.0f}%" if f["tiene_dato"] else "-"
        filas += (
            f"<tr><td>{_e(nombre)}</td><td class='num'>{f['planeado']:,.0f}</td>"
            f"<td class='num'>{disp_txt}</td><td class='num' style='color:{color};font-weight:bold'>{pct_txt}</td>"
            f"<td><span class='pill' style='background:{color}'>{icono} {_e(f['estado'])}</span></td></tr>"
        )
    g = val["global"]
    gcolor = estado_color[g["estado"]]
    gdisp = f"{g['disponible']:,.0f}" if val["tiene_datos"] else "-"
    gpct = f"{g['pct']*100:,.0f}%" if val["tiene_datos"] else "-"
    filas += (
        f"<tr style='font-weight:bold'><td>GLOBAL</td><td class='num'>{g['planeado']:,.0f}</td>"
        f"<td class='num'>{gdisp}</td><td class='num' style='color:{gcolor}'>{gpct}</td>"
        f"<td><span class='pill' style='background:{gcolor}'>{_e(g['estado'])}</span></td></tr>"
    )

    if not val["tiene_datos"]:
        banner = f"<div class='banner' style='background:{GRAY_BG};color:{NAVY};border-left:6px solid {GRAY_TXT}'>Sin datos de capacidad cargados. Agrega el archivo de capacidad para ver si el programa cabe en las HH disponibles.</div>"
    elif val["banner_ok"]:
        banner = f"<div class='banner' style='background:#EAFBF1;color:{VERDE};border-left:6px solid {VERDE}'>&#10003; SI - la carga planeada cabe dentro de la capacidad disponible.</div>"
    else:
        banner = f"<div class='banner' style='background:#FDEDEC;color:{ROJO};border-left:6px solid {ROJO}'>&#9888; NO - hay especialidades que exceden su capacidad disponible.</div>"

    return f"""
    <div class="section-title">Validacion: Carga vs Capacidad disponible</div>
    {banner}
    <table><thead><tr><th>ESPECIALIDAD</th><th class='num'>HH PLANEADO</th><th class='num'>HH DISPONIBLE</th>
    <th class='num'>% CARGA</th><th>ESTADO</th></tr></thead><tbody>{filas}</tbody></table>"""


def build_html(agg, wwk=None, titulo="Dashboard Mantenimiento", validacion=None):
    semanas = agg["semanas"]
    suma_total = agg["suma_total"]
    n_areas = len(agg["areas"])
    n_espec = len(agg["especialidades"])
    max_area = max((v for _, v in agg["total_area"]), default=1) or 1
    max_espec = max((v for _, v in agg["total_espec"]), default=1) or 1
    max_plan = max((v for _, v in agg["total_plan"]), default=1) or 1

    css = f"""
    body {{ font-family: 'Calibri','Segoe UI',Arial,sans-serif; background:{BLANCO}; color:{NAVY}; margin:0; padding:24px; }}
    h1 {{ margin:0; font-size:22px; color:{NAVY}; }}
    .subtitle {{ color:{GRAY_TXT}; font-size:13px; margin-top:4px; }}
    .section-title {{ color:{NAVY}; font-size:15px; font-weight:bold; margin:28px 0 10px 0;
                       border-left:5px solid {GOLD}; padding-left:8px; }}
    .kpi-row {{ display:flex; gap:14px; flex-wrap:wrap; }}
    .kpi-card {{ background:{GRAY_BG}; border-radius:8px; padding:14px 18px; min-width:150px; flex:1; }}
    .kpi-title {{ font-size:12px; font-weight:bold; color:{NAVY}; }}
    .kpi-value {{ font-size:24px; font-weight:bold; margin:4px 0; }}
    .kpi-sub {{ font-size:11px; color:{TEAL}; }}
    table {{ border-collapse:collapse; width:100%; font-size:13px; }}
    th {{ background:{NAVY}; color:{BLANCO}; text-align:left; padding:6px 8px; font-size:12px; }}
    td {{ padding:5px 8px; border-bottom:1px solid #E3E9ED; }}
    tr:nth-child(even) td {{ background:{GRAY_BG}; }}
    .num {{ text-align:center; }}
    .grid2 {{ display:grid; grid-template-columns:1fr 1fr; gap:24px; }}
    .footer {{ margin-top:30px; font-size:11px; color:{GRAY_TXT}; border-top:1px solid #E3E9ED; padding-top:8px; }}
    .pill {{ display:inline-block; padding:1px 8px; border-radius:10px; font-size:11px; color:#fff; }}
    .banner {{ padding:10px 14px; border-radius:6px; font-weight:bold; font-size:13px; margin-bottom:10px; }}
    """

    # --- KPI cards por semana ---
    kpis = ""
    for sem in semanas:
        kpis += _card(sem, f"{agg['total_semana'][sem]:,.0f} HH", "Total de la semana")
    kpis += _card("TOTAL", f"{suma_total:,.0f} HH", f"{n_areas} areas - {n_espec} especialidades", accent=NAVY)

    # --- Tabla HH por Area / Especialidad ---
    filas_area = ""
    for area, val in agg["total_area"]:
        pct = val / suma_total * 100 if suma_total else 0
        color = ROJO if val > 200 else (AMBAR if val > 100 else NAVY)
        filas_area += (
            f"<tr><td>{_e(area)}</td><td class='num' style='color:{color};font-weight:bold'>{val:,.1f}</td>"
            f"<td class='num'>{pct:.1f}%</td><td>{_bar(val/max_area*100)}</td></tr>"
        )

    filas_espec = ""
    for esp, val in agg["total_espec"]:
        pct = val / suma_total * 100 if suma_total else 0
        color = ESPEC_COLOR.get(esp, NAVY)
        nombre = ESPEC_NOMBRES.get(esp, esp)
        filas_espec += (
            f"<tr><td>{_e(nombre)}</td><td class='num' style='color:{color};font-weight:bold'>{val:,.1f}</td>"
            f"<td class='num'>{pct:.1f}%</td><td>{_bar(val/max_espec*100, color=color)}</td></tr>"
        )

    # --- Comparativo HH por Area y semana ---
    comp_header = "<th>AREA</th>" + "".join(f"<th class='num'>{_e(s)}</th>" for s in semanas)
    if len(semanas) >= 2:
        comp_header += "<th class='num'>DELTA HH</th><th class='num'>D%</th>"
    comp_rows = ""
    for area in agg["areas"]:
        row = agg["matriz_area"].get(area, {})
        cells = ""
        for s in semanas:
            v = row.get(s, 0)
            color = ROJO if v > 150 else (AMBAR if v > 80 else (NAVY if v > 0 else "#AEB6BF"))
            cells += f"<td class='num' style='color:{color}'>{v:,.1f}</td>" if v > 0 else "<td class='num' style='color:#AEB6BF'>-</td>"
        delta_html = ""
        if len(semanas) >= 2:
            v1, v2 = row.get(semanas[0], 0), row.get(semanas[1], 0)
            delta = v2 - v1
            dcolor = ROJO if delta > 0 else (VERDE if delta < 0 else GRAY_TXT)
            dpct = f"{(delta/v1*100):+.1f}%" if v1 else ("+100%" if v2 else "-")
            delta_html = f"<td class='num' style='color:{dcolor};font-weight:bold'>{delta:+,.1f}</td><td class='num' style='color:{dcolor}'>{dpct}</td>"
        comp_rows += f"<tr><td>{_e(area)}</td>{cells}{delta_html}</tr>"

    # --- HH por especialidad y semana ---
    espec_header = "<th>ESPECIALIDAD</th>" + "".join(f"<th class='num'>{_e(s)}</th>" for s in semanas)
    if len(semanas) >= 2:
        espec_header += "<th class='num'>DELTA HH</th><th class='num'>D%</th>"
    espec_rows = ""
    for esp in agg["especialidades"]:
        row = agg["matriz_espec"].get(esp, {})
        nombre = ESPEC_NOMBRES.get(esp, esp)
        cells = ""
        for s in semanas:
            v = row.get(s, 0)
            color = ESPEC_COLOR.get(esp, NAVY)
            cells += f"<td class='num' style='color:{color}'>{v:,.1f}</td>" if v > 0 else "<td class='num' style='color:#AEB6BF'>-</td>"
        delta_html = ""
        if len(semanas) >= 2:
            v1, v2 = row.get(semanas[0], 0), row.get(semanas[1], 0)
            delta = v2 - v1
            dcolor = ROJO if delta > 0 else (VERDE if delta < 0 else GRAY_TXT)
            dpct = f"{(delta/v1*100):+.1f}%" if v1 else ("+100%" if v2 else "-")
            delta_html = f"<td class='num' style='color:{dcolor};font-weight:bold'>{delta:+,.1f}</td><td class='num' style='color:{dcolor}'>{dpct}</td>"
        espec_rows += f"<tr><td>{_e(nombre)}</td>{cells}{delta_html}</tr>"

    # --- Matriz Area x Especialidad por semana ---
    matrices_html = ""
    for sem in semanas:
        m = agg["matriz_ae"].get(sem, {})
        cols = [c for c in agg["especialidades"] if any(c in m.get(a, {}) for a in m)]
        header = "<th>AREA \\ ESP.</th>" + "".join(f"<th class='num'>{_e(c)}</th>" for c in cols) + "<th class='num'>TOTAL</th>"
        area_tot = sorted(m.keys(), key=lambda a: -sum(m[a].values()))[:10]
        rows = ""
        tot_col = {c: 0.0 for c in cols}
        tot_general = 0.0
        for area in area_tot:
            fila = m[area]
            cells = ""
            for c in cols:
                v = fila.get(c, 0)
                color = ROJO if v > 80 else (AMBAR if v > 30 else (NAVY if v > 0 else "#AEB6BF"))
                cells += f"<td class='num' style='color:{color}'>{v:,.0f}</td>" if v > 0 else "<td class='num' style='color:#AEB6BF'>-</td>"
            total_fila = sum(fila.values())
            rows += f"<tr><td>{_e(area)}</td>{cells}<td class='num' style='font-weight:bold'>{total_fila:,.0f}</td></tr>"
        for area, fila in m.items():
            for c in cols:
                tot_col[c] = tot_col.get(c, 0) + fila.get(c, 0)
            tot_general += sum(fila.values())
        tot_cols_html = "".join(f"<td class='num' style='font-weight:bold'>{tot_col[c]:,.0f}</td>" for c in cols)
        rows += f"<tr><td style='font-weight:bold'>TOTAL</td>{tot_cols_html}<td class='num' style='font-weight:bold'>{tot_general:,.0f}</td></tr>"
        matrices_html += f"""
        <div class="section-title">&gt;&gt; Matriz Area x Especialidad (HH) -- {_e(sem)}</div>
        <table><thead><tr>{header}</tr></thead><tbody>{rows}</tbody></table>"""

    # --- Criticidad / Plan-Estrategia ---
    crit_colors = {"A": ROJO, "B": AMBAR, "C": VERDE}
    suma_crit = sum(v for _, v in agg["total_crit"]) or 1
    filas_crit = ""
    for crit, val in agg["total_crit"]:
        pct = val / suma_crit * 100
        color = crit_colors.get(crit, GRAY_TXT)
        filas_crit += f"<tr><td><span class='pill' style='background:{color}'>{_e(crit)}</span></td><td class='num' style='color:{color};font-weight:bold'>{val:,.1f}</td><td class='num'>{pct:.1f}%</td></tr>"

    suma_plan = sum(v for _, v in agg["total_plan"]) or 1
    filas_plan = ""
    for plan, val in agg["total_plan"]:
        pct = val / suma_plan * 100
        filas_plan += f"<tr><td>{_e(plan)}</td><td class='num'>{val:,.1f}</td><td class='num'>{pct:.1f}%</td><td>{_bar(val/max_plan*100)}</td></tr>"

    # --- Top 10 criticas ---
    top_rows = ""
    for i, r in enumerate(agg["top_criticas"], start=1):
        color = ROJO if r["HH"] >= 20 else (AMBAR if r["HH"] >= 10 else NAVY)
        desc = r["Descripcion"] if len(r["Descripcion"]) <= 60 else r["Descripcion"][:60] + "..."
        top_rows += (
            f"<tr><td class='num'>{i}</td><td class='num'>{_e(r['OT'])}</td><td>{_e(r['Area'])}</td>"
            f"<td class='num'>{_e(r['Especialidad'])}</td><td class='num' style='color:{color};font-weight:bold'>{r['HH']:,.0f}</td>"
            f"<td>{_e(r['Tipo'])}</td><td>{_e(desc)}</td></tr>"
        )

    ahora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")

    return f"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><title>{_e(titulo)}</title>
<style>{css}</style></head><body>
<h1>{_e(titulo)} -- {_e(' | '.join(semanas))}</h1>
<div class="subtitle">Total HH: {suma_total:,.0f} - Semanas: {len(semanas)} - Areas: {n_areas} - Actualizado: {ahora}</div>

<div class="section-title">Resumen por semana</div>
<div class="kpi-row">{kpis}</div>

<div class="section-title">HH por Area / HH por Especialidad</div>
<div class="grid2">
  <table><thead><tr><th>AREA</th><th class='num'>HH TOTAL</th><th class='num'>%</th><th>BARRA</th></tr></thead>
  <tbody>{filas_area}</tbody></table>
  <table><thead><tr><th>ESPECIALIDAD</th><th class='num'>HH TOTAL</th><th class='num'>%</th><th>BARRA</th></tr></thead>
  <tbody>{filas_espec}</tbody></table>
</div>

<div class="section-title">Comparativo HH por Area y semana</div>
<table><thead><tr>{comp_header}</tr></thead><tbody>{comp_rows}</tbody></table>

<div class="section-title">HH por Especialidad y semana</div>
<table><thead><tr>{espec_header}</tr></thead><tbody>{espec_rows}</tbody></table>

{matrices_html}

{_validacion_html(validacion)}

<div class="section-title">Distribucion por Criticidad / HH por Tipo de Estrategia</div>
<div class="grid2">
  <table><thead><tr><th>CRITICIDAD</th><th class='num'>HH</th><th class='num'>%</th></tr></thead>
  <tbody>{filas_crit}</tbody></table>
  <table><thead><tr><th>ESTRATEGIA</th><th class='num'>HH</th><th class='num'>%</th><th>BARRA</th></tr></thead>
  <tbody>{filas_plan}</tbody></table>
</div>

<div class="section-title">Top 10 actividades criticas (Criticidad A, mayor HH)</div>
<table><thead><tr><th>#</th><th>OT</th><th>AREA</th><th>ESPEC.</th><th class='num'>HH</th><th>TIPO ACTIVIDAD</th><th>DESCRIPCION</th></tr></thead>
<tbody>{top_rows}</tbody></table>

<div class="footer">Generado automaticamente desde export(es) IW37N -- {agg['n_filas']} filas validas -- {ahora}</div>
</body></html>"""
