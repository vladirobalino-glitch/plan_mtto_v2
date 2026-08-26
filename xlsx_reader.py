# -*- coding: utf-8 -*-
"""Lector de archivos .xlsx usando UNICAMENTE la libreria estandar de Python
(zipfile + xml.etree.ElementTree). No requiere instalar pandas ni openpyxl,
para poder correr en equipos donde no se puede hacer 'pip install'.
"""
import csv
import re
import zipfile
from xml.etree import ElementTree as ET

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _col_letters_to_index(ref: str) -> int:
    """'AT23' -> indice de columna 0-based (A=0, B=1, ..., AA=26, ...)."""
    letters = re.match(r"[A-Z]+", ref).group(0)
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall("m:si", NS):
        text = "".join(t.text or "" for t in si.findall(".//m:t", NS))
        out.append(text)
    return out


def _first_sheet_path(z):
    """Resuelve la ruta interna del PRIMER sheet del workbook (en el orden en
    que aparece en xl/workbook.xml), usando xl/_rels/workbook.xml.rels."""
    wb_root = ET.fromstring(z.read("xl/workbook.xml"))
    sheets = wb_root.findall("m:sheets/m:sheet", NS)
    if not sheets:
        raise ValueError("El archivo xlsx no tiene hojas.")
    rid = sheets[0].get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")

    rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    for rel in rels_root:
        if rel.get("Id") == rid:
            target = rel.get("Target")
            if target.startswith("/"):
                return target.lstrip("/")
            return "xl/" + target
    raise ValueError("No se pudo resolver la hoja dentro del archivo xlsx.")


def _cell_value(c, shared):
    v_el = c.find("m:v", NS)
    t = c.get("t")
    if t == "s":
        if v_el is None:
            return ""
        return shared[int(v_el.text)]
    if t == "inlineStr":
        is_el = c.find("m:is", NS)
        if is_el is None:
            return ""
        return "".join(t_.text or "" for t_ in is_el.findall(".//m:t", NS))
    if t == "str":
        return v_el.text if v_el is not None else ""
    if t == "b":
        return v_el.text == "1" if v_el is not None else ""
    # numerico (o fecha almacenada como numero de serie)
    if v_el is None:
        return ""
    text = v_el.text
    try:
        f = float(text)
        return int(f) if f.is_integer() else f
    except (TypeError, ValueError):
        return text


def read_xlsx_rows(path, header_row=1):
    """Devuelve (headers, filas) leyendo la PRIMERA hoja del xlsx.
    'filas' es una lista de listas alineadas con 'headers' (mismo largo).
    header_row: numero de fila (1-based) que contiene los encabezados.
    """
    with zipfile.ZipFile(path) as z:
        shared = _shared_strings(z)
        sheet_path = _first_sheet_path(z)
        root = ET.fromstring(z.read(sheet_path))

        matrix = []
        max_col = 0
        for row_el in root.findall("m:sheetData/m:row", NS):
            row_vals = {}
            for c in row_el.findall("m:c", NS):
                ref = c.get("r")
                col_idx = _col_letters_to_index(ref)
                row_vals[col_idx] = _cell_value(c, shared)
                max_col = max(max_col, col_idx)
            matrix.append(row_vals)

    width = max_col + 1
    grid = [[row.get(i, "") for i in range(width)] for row in matrix]

    if not grid or header_row > len(grid):
        return [], []
    headers = [str(h).strip() if h != "" else f"Columna{i+1}" for i, h in enumerate(grid[header_row - 1])]
    data_rows = grid[header_row:]
    return headers, data_rows


def read_table_as_dicts(path):
    """Lee un .xlsx (primera hoja) o .csv y devuelve una lista de dicts
    {encabezado: valor}, usando la primera fila no vacia como encabezado."""
    if str(path).lower().endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            except csv.Error:
                dialect = csv.excel
            reader = csv.DictReader(f, dialect=dialect)
            return [dict(r) for r in reader]

    headers, rows = read_xlsx_rows(path)
    # saltar filas de encabezado en blanco al inicio (por si la hoja trae titulos arriba)
    if headers and all(h.startswith("Columna") for h in headers):
        for hr in range(1, min(6, len(rows) + 1)):
            h2, r2 = read_xlsx_rows(path, header_row=hr)
            if h2 and not all(h.startswith("Columna") for h in h2):
                headers, rows = h2, r2
                break
    out = []
    for r in rows:
        if all(v == "" or v is None for v in r):
            continue
        out.append({headers[i]: r[i] if i < len(r) else "" for i in range(len(headers))})
    return out
