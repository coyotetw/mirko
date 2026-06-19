"""Genera un reporte Excel a partir de los resultados del cruce."""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from motor import ResultadoCruce

COLORES = {
    "OK": "C6EFCE",
    "DISCREPANCIA": "FFEB9C",
    "ACTA_SIN_CERTIFICADO": "FFC7CE",
    "CERTIFICADO_SIN_ACTA": "F4CCCC",
}
ETIQUETAS = {
    "OK": "OK - Coincide",
    "DISCREPANCIA": "DISCREPANCIA",
    "ACTA_SIN_CERTIFICADO": "Acta sin certificado",
    "CERTIFICADO_SIN_ACTA": "Certificado sin acta",
}

_HEADER_FILL = PatternFill("solid", fgColor="404040")
_HEADER_FONT = Font(bold=True, color="FFFFFF")
_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def exportar_excel(resultados: list[ResultadoCruce], destino: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Cruce"

    cols = [
        "Estado", "Clave (RENSPA/CUIT)", "Diferencias",
        "Productor (acta)", "Productor (cert.)",
        "Establecimiento (acta)", "Establecimiento (cert.)",
        "RENSPA (acta)", "RENSPA (cert.)",
        "CUIT (acta)", "CUIT (cert.)",
        "Fecha entrega", "Archivo acta", "Archivo certificado",
    ]
    ws.append(cols)
    for c in range(1, len(cols) + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER

    for r in resultados:
        a = r.acta
        c = r.certificado
        difs = "; ".join(f"{campo}: '{va}' ≠ '{vc}'" for campo, va, vc in r.diferencias)
        fila = [
            ETIQUETAS.get(r.estado, r.estado),
            r.clave,
            difs,
            a.productor if a else "",
            c.productor if c else "",
            a.establecimiento if a else "",
            c.establecimiento if c else "",
            a.renspa if a else "",
            c.renspa if c else "",
            a.cuit if a else "",
            c.cuit if c else "",
            a.fecha_entrega if a else "",
            a.archivo if a else "",
            c.archivo if c else "",
        ]
        ws.append(fila)
        fill = PatternFill("solid", fgColor=COLORES.get(r.estado, "FFFFFF"))
        rownum = ws.max_row
        for col in range(1, len(cols) + 1):
            cell = ws.cell(row=rownum, column=col)
            cell.fill = fill
            cell.border = _BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    anchos = [22, 20, 40, 22, 22, 22, 22, 16, 16, 14, 14, 13, 24, 24]
    for i, w in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(cols))}{ws.max_row}"

    # Hoja resumen
    rs = wb.create_sheet("Resumen")
    conteo = {}
    for r in resultados:
        conteo[r.estado] = conteo.get(r.estado, 0) + 1
    rs.append(["Estado", "Cantidad"])
    rs.cell(1, 1).font = _HEADER_FONT
    rs.cell(1, 2).font = _HEADER_FONT
    rs.cell(1, 1).fill = _HEADER_FILL
    rs.cell(1, 2).fill = _HEADER_FILL
    for estado in ["OK", "DISCREPANCIA", "ACTA_SIN_CERTIFICADO", "CERTIFICADO_SIN_ACTA"]:
        rs.append([ETIQUETAS[estado], conteo.get(estado, 0)])
        rs.cell(rs.max_row, 1).fill = PatternFill("solid", fgColor=COLORES[estado])
    rs.append(["TOTAL", len(resultados)])
    rs.cell(rs.max_row, 1).font = Font(bold=True)
    rs.column_dimensions["A"].width = 24
    rs.column_dimensions["B"].width = 12

    wb.save(destino)
    return destino
