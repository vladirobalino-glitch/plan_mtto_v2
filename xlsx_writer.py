# -*- coding: utf-8 -*-
"""
Escritor de archivos .xlsx usando UNICAMENTE la libreria estandar de Python
(zipfile). No requiere openpyxl. Soporta lo suficiente para armar un reporte
de negocio: celdas con texto/numero/formula, colores de fuente y relleno,
negrita, tamano, alineacion, formato numerico, celdas combinadas, ancho de
columnas y alto de filas.

Uso basico:
    wb = Workbook()
    ws = wb.add_sheet("DASHBOARD")
    ws.write(0, 0, "Hola", style=Style(bold=True, bg="1B3A5C", color="FFFFFF"))
    ws.merge(0, 0, 0, 3)
    ws.set_col_width(0, 20)
    wb.save("salida.xlsx")
"""
import zipfile
from dataclasses import dataclass, field
from xml.sax.saxutils import escape


def _col_letter(idx: int) -> str:
    """0 -> 'A', 25 -> 'Z', 26 -> 'AA' ..."""
    letters = ""
    idx += 1
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def _ref(row: int, col: int) -> str:
    return f"{_col_letter(col)}{row + 1}"


@dataclass(frozen=True)
class Style:
    bold: bool = False
    italic: bool = False
    size: int = 10
    color: str = "000000"       # color de fuente, hex sin '#'
    bg: str = None               # color de relleno, hex sin '#' (None = sin relleno)
    align: str = "left"          # left | center | right
    valign: str = "center"
    num_fmt: str = None          # ej. '#,##0', '0.0%', '#,##0.0'
    border: bool = False
    font_name: str = "Calibri"


class _Sheet:
    def __init__(self, name):
        self.name = name
        self.cells = {}       # (row, col) -> (value, style, is_formula)
        self.merges = []      # (r1, c1, r2, c2)
        self.col_widths = {}  # col -> width
        self.row_heights = {} # row -> height
        self.freeze = None    # (row, col) filas/columnas congeladas desde ahi
        self.cond_formats = []  # (range_ref, text_contiene, dxf_id)

    def write(self, row, col, value, style=None, formula=False):
        self.cells[(row, col)] = (value, style, formula)

    def merge(self, r1, c1, r2, c2):
        self.merges.append((r1, c1, r2, c2))

    def set_col_width(self, col, width):
        self.col_widths[col] = width

    def set_row_height(self, row, height):
        self.row_heights[row] = height

    def freeze_panes(self, row, col):
        self.freeze = (row, col)

    def conditional_text(self, r1, c1, r2, c2, contiene, bg, color=None):
        """Aplica un color de fondo/letra a un rango SI el texto de la celda
        (o la celda ancla) contiene 'contiene'. bg/color en hex sin '#'."""
        ref = f"{_ref(r1,c1)}:{_ref(r2,c2)}"
        self.cond_formats.append((ref, contiene, bg, color))

    def max_row(self):
        return max((r for r, c in self.cells), default=-1)

    def max_col(self):
        return max((c for r, c in self.cells), default=-1)


class Workbook:
    def __init__(self):
        self.sheets = []
        self._styles = {}       # Style -> xf index
        self._fonts = []        # list of (bold, italic, size, color, name), dedup
        self._fills = []        # list of bg color, dedup (index 0,1 reservados por Excel)
        self._num_fmts = {}     # code -> id (empezando en 164)
        self._next_num_fmt_id = 164
        self._dxfs = []         # list of (bg, color) para formato condicional
        self._register_style(Style())  # estilo 0 por defecto

    def add_sheet(self, name):
        s = _Sheet(name[:31])
        self.sheets.append(s)
        return s

    # ---------------- estilos ----------------
    def _font_id(self, style: Style):
        key = (style.bold, style.italic, style.size, style.color, style.font_name)
        if key not in self._fonts:
            self._fonts.append(key)
        return self._fonts.index(key)

    def _fill_id(self, style: Style):
        if style.bg is None:
            return 0
        if style.bg not in self._fills:
            self._fills.append(style.bg)
        return self._fills.index(style.bg) + 2  # 0=none, 1=gray125 (reservados)

    def _num_fmt_id(self, style: Style):
        if style.num_fmt is None:
            return 0
        if style.num_fmt not in self._num_fmts:
            self._num_fmts[style.num_fmt] = self._next_num_fmt_id
            self._next_num_fmt_id += 1
        return self._num_fmts[style.num_fmt]

    def _register_style(self, style: Style) -> int:
        if style is None:
            style = Style()
        if style in self._styles:
            return self._styles[style]
        idx = len(self._styles)
        self._styles[style] = idx
        # fuerza registro de font/fill/numfmt
        self._font_id(style)
        self._fill_id(style)
        self._num_fmt_id(style)
        return idx

    def _dxf_id(self, bg, color):
        key = (bg, color)
        if key not in self._dxfs:
            self._dxfs.append(key)
        return self._dxfs.index(key)

    # ---------------- construccion del paquete XLSX ----------------
    def save(self, path):
        # Asegura que todo estilo usado este registrado (incluye default de cada celda)
        for sh in self.sheets:
            for (v, style, f) in sh.cells.values():
                self._register_style(style)
            for (ref, contiene, bg, color) in sh.cond_formats:
                self._dxf_id(bg, color)

        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", self._content_types())
            z.writestr("_rels/.rels", self._root_rels())
            z.writestr("xl/workbook.xml", self._workbook_xml())
            z.writestr("xl/_rels/workbook.xml.rels", self._workbook_rels())
            z.writestr("xl/styles.xml", self._styles_xml())
            for i, sh in enumerate(self.sheets, start=1):
                z.writestr(f"xl/worksheets/sheet{i}.xml", self._sheet_xml(sh))

    def _content_types(self):
        overrides = "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(self.sheets) + 1)
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            f"{overrides}</Types>"
        )

    def _root_rels(self):
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>'
        )

    def _workbook_xml(self):
        sheets_xml = "".join(
            f'<sheet name="{escape(sh.name)}" sheetId="{i}" r:id="rId{i}"/>'
            for i, sh in enumerate(self.sheets, start=1)
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{sheets_xml}</sheets></workbook>"
        )

    def _workbook_rels(self):
        rels = "".join(
            f'<Relationship Id="rId{i}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(self.sheets) + 1)
        )
        rels += (
            f'<Relationship Id="rId{len(self.sheets)+1}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f"{rels}</Relationships>"
        )

    def _styles_xml(self):
        num_fmts_xml = "".join(
            f'<numFmt numFmtId="{fid}" formatCode="{escape(code)}"/>'
            for code, fid in self._num_fmts.items()
        )
        fonts_xml = "<font><sz val=\"10\"/><name val=\"Calibri\"/></font>"  # id 0 default
        for (bold, italic, size, color, name) in self._fonts:
            fonts_xml += (
                "<font>"
                + ("<b/>" if bold else "")
                + ("<i/>" if italic else "")
                + f'<sz val="{size}"/><color rgb="FF{color}"/><name val="{escape(name)}"/>'
                "</font>"
            )
        fills_xml = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        for bg in self._fills:
            fills_xml += f'<fill><patternFill patternType="solid"><fgColor rgb="FF{bg}"/><bgColor rgb="FF{bg}"/></patternFill></fill>'
        borders_xml = "<border><left/><right/><top/><bottom/><diagonal/></border>"
        thin = '<left style="thin"><color rgb="FFD9D9D9"/></left><right style="thin"><color rgb="FFD9D9D9"/></right><top style="thin"><color rgb="FFD9D9D9"/></top><bottom style="thin"><color rgb="FFD9D9D9"/></bottom><diagonal/>'
        borders_xml += f"<border>{thin}</border>"

        xfs_xml = ""
        align_map = {"left": "left", "center": "center", "right": "right"}
        for style, idx in sorted(self._styles.items(), key=lambda kv: kv[1]):
            font_id = self._fonts.index((style.bold, style.italic, style.size, style.color, style.font_name)) + 1
            fill_id = self._fill_id(style)
            border_id = 1 if style.border else 0
            num_fmt_id = self._num_fmt_id(style)
            align = align_map.get(style.align, "left")
            xfs_xml += (
                f'<xf numFmtId="{num_fmt_id}" fontId="{font_id}" fillId="{fill_id}" borderId="{border_id}" '
                f'xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1">'
                f'<alignment horizontal="{align}" vertical="{style.valign}" wrapText="1"/></xf>'
            )

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<numFmts count="{len(self._num_fmts)}">{num_fmts_xml}</numFmts>'
            f'<fonts count="{len(self._fonts)+1}">{fonts_xml}</fonts>'
            f'<fills count="{len(self._fills)+2}">{fills_xml}</fills>'
            f'<borders count="2">{borders_xml}</borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{len(self._styles)}">{xfs_xml}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            f"{self._dxfs_xml()}"
            "</styleSheet>"
        )

    def _dxfs_xml(self):
        if not self._dxfs:
            return '<dxfs count="0"/>'
        items = ""
        for bg, color in self._dxfs:
            font_part = f'<font><color rgb="FF{color}"/></font>' if color else ""
            fill_part = f'<fill><patternFill patternType="solid"><bgColor rgb="FF{bg}"/></patternFill></fill>' if bg else ""
            items += f"<dxf>{font_part}{fill_part}</dxf>"
        return f'<dxfs count="{len(self._dxfs)}">{items}</dxfs>'

    def _sheet_xml(self, sh: _Sheet):
        max_r, max_c = sh.max_row(), sh.max_col()
        cols_xml = ""
        if sh.col_widths:
            cols_xml = "<cols>" + "".join(
                f'<col min="{c+1}" max="{c+1}" width="{w}" customWidth="1"/>'
                for c, w in sorted(sh.col_widths.items())
            ) + "</cols>"

        rows_by_idx = {}
        for (r, c), (v, style, is_formula) in sh.cells.items():
            rows_by_idx.setdefault(r, []).append((c, v, style, is_formula))

        rows_xml = ""
        for r in range(max_r + 1):
            row_attrs = f' ht="{sh.row_heights[r]}" customHeight="1"' if r in sh.row_heights else ""
            cells_xml = ""
            for c, v, style, is_formula in sorted(rows_by_idx.get(r, []), key=lambda t: t[0]):
                s_idx = self._register_style(style)
                ref = _ref(r, c)
                if is_formula:
                    formula = str(v).lstrip("=")
                    cells_xml += f'<c r="{ref}" s="{s_idx}"><f>{escape(formula)}</f></c>'
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    cells_xml += f'<c r="{ref}" s="{s_idx}"><v>{v}</v></c>'
                elif v is None or v == "":
                    cells_xml += f'<c r="{ref}" s="{s_idx}"/>'
                else:
                    cells_xml += f'<c r="{ref}" t="inlineStr" s="{s_idx}"><is><t xml:space="preserve">{escape(str(v))}</t></is></c>'
            rows_xml += f'<row r="{r+1}"{row_attrs}>{cells_xml}</row>'

        merges_xml = ""
        if sh.merges:
            merges_xml = f'<mergeCells count="{len(sh.merges)}">' + "".join(
                f'<mergeCell ref="{_ref(r1,c1)}:{_ref(r2,c2)}"/>' for r1, c1, r2, c2 in sh.merges
            ) + "</mergeCells>"

        freeze_xml = ""
        if sh.freeze:
            fr, fc = sh.freeze
            freeze_xml = (
                '<sheetViews><sheetView workbookViewId="0">'
                f'<pane xSplit="{fc}" ySplit="{fr}" topLeftCell="{_ref(fr, fc)}" activePane="bottomRight" state="frozen"/>'
                "</sheetView></sheetViews>"
            )

        dim = f"A1:{_ref(max(max_r,0), max(max_c,0))}"
        cf_xml = ""
        for ref, contiene, bg, color in sh.cond_formats:
            dxf_id = self._dxf_id(bg, color)
            anchor = ref.split(":")[0]
            formula = f'NOT(ISERROR(SEARCH("{contiene}",{anchor})))'
            cf_xml += (
                f'<conditionalFormatting sqref="{ref}">'
                f'<cfRule type="containsText" dxfId="{dxf_id}" priority="1" operator="containsText" text="{escape(contiene)}">'
                f"<formula>{escape(formula)}</formula></cfRule></conditionalFormatting>"
            )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<dimension ref="{dim}"/>'
            f"{freeze_xml}"
            f"{cols_xml}"
            f"<sheetData>{rows_xml}</sheetData>"
            f"{merges_xml}"
            f"{cf_xml}"
            "</worksheet>"
        )
