from __future__ import annotations

import argparse
import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

try:
    import win32com.client as win32
except ImportError:
    win32 = None
from openpyxl import Workbook
from openpyxl.styles import Alignment


QR_LINE_RE = re.compile(
    r"^QR\s+"
    r"(?P<fecha>\d{2}\.\d{2}\.\d{4})\s+"
    r"(?P<terminal>\d+)\s+"
    r"(?P<lote>\d+)\s+"
    r"(?P<cupon>\d+)\s+"
    r"(?P<ventas>\d+(?:\.\d+)?)\s+"
    r"(?P<arancel>\d+(?:\.\d+)?)\s+"
    r"(?P<id>\d+)"
    r"(?:\s+(?P<billetera>.*))?$"
)

LIQ_RE = re.compile(r"N.\s+de Liq.:\s*(\d+)")
LABEL_VALUE_RE = re.compile(r"^(.*?):\s*(.*)$")
DOMICILIO_RE = re.compile(r"^(Domicilio en:.*?)(?:\s{2,}N.\s+de Liq\.:.*)?$")

TEXT_FORMAT = "@"
CURRENCY_FORMAT = "#,##0.00"
PERCENT_FORMAT = "0.00%"


@dataclass
class QrRow:
    fecha: str
    terminal: str
    lote: str
    cupon: str
    ventas: float
    arancel: float
    ident: str
    billetera: str
    source_index: int
    row_index: int


@dataclass
class AuxiliaryRow:
    transac: str
    fecha: str
    periodo: str
    tipo_mov: str
    ref: str
    doc: str
    alicuota: str
    base: float | None
    importe: float
    row_index: int


@dataclass
class HeaderData:
    fiserv_name: str
    fiserv_address: str
    fiserv_cuit: str
    comercio: str
    domicilio: str
    cuit: str
    liq_number: str
    monto_presentado: float
    monto_transferido: float
    monto_a_cobrar: float
    monto_cobrado: float


def write_text(cell, value: str) -> None:
    cell.value = value
    cell.number_format = TEXT_FORMAT


def parse_header(lines: list[str]) -> HeaderData:
    domicilio_line = lines[6]
    liq_match = LIQ_RE.search(domicilio_line)
    liq_number = liq_match.group(1) if liq_match else ""

    domicilio_match = DOMICILIO_RE.match(domicilio_line)
    domicilio = (domicilio_match.group(1) if domicilio_match else domicilio_line).rstrip()
    comercio = LABEL_VALUE_RE.match(lines[5]).group(2).strip()
    cuit = LABEL_VALUE_RE.match(lines[7]).group(2).strip()

    return HeaderData(
        fiserv_name=lines[0].strip(),
        fiserv_address=lines[1].strip(),
        fiserv_cuit=lines[2].strip(),
        comercio=comercio,
        domicilio=domicilio,
        cuit=cuit,
        liq_number=liq_number,
        monto_presentado=float(lines[11].split(":")[1].strip()),
        monto_transferido=float(lines[12].split(":")[1].strip()),
        monto_a_cobrar=float(lines[14].split(":")[1].strip()),
        monto_cobrado=float(lines[15].split(":")[1].strip()),
    )


def parse_qr_rows(path: Path, source_index: int) -> tuple[HeaderData, list[QrRow]]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    header = parse_header(lines)
    rows: list[QrRow] = []

    for row_index, line in enumerate(lines, start=1):
        match = QR_LINE_RE.match(line.rstrip())
        if not match:
            continue
        billetera = (match.group("billetera") or "").strip()
        rows.append(
            QrRow(
                fecha=match.group("fecha"),
                terminal=match.group("terminal"),
                lote=match.group("lote"),
                cupon=match.group("cupon"),
                ventas=float(match.group("ventas")),
                arancel=float(match.group("arancel")),
                ident=match.group("id"),
                billetera=billetera,
                source_index=source_index,
                row_index=row_index,
            )
        )

    return header, rows


def parse_aux_line(line: str, row_index: int) -> AuxiliaryRow:
    transac = line[0:18].strip()
    if transac.startswith("Retenci"):
        transac = "Retenci" + chr(243) + "n"
        
    fecha = line[18:30].strip()
    periodo = line[30:38].strip()
    tipo_mov = line[38:89].strip()
    if "PERCEPCI" in tipo_mov:
        tipo_mov = tipo_mov.replace("PERCEPCI" + chr(65533) + "N", "PERCEPCI" + chr(211) + "N")
    ref = line[89:106].strip()
    doc = line[106:122].strip()
    alicuota = line[122:130].strip()
    base_str = line[130:148].strip()
    importe_str = line[148:].strip()

    base = None
    if base_str:
        try:
            base = float(base_str)
        except ValueError:
            pass

    importe = 0.0
    if importe_str:
        is_negative = False
        if importe_str.endswith('-'):
            is_negative = True
            importe_str = importe_str[:-1]
        try:
            importe = float(importe_str)
            if is_negative:
                importe = -importe
        except ValueError:
            pass

    return AuxiliaryRow(
        transac=transac,
        fecha=fecha,
        periodo=periodo,
        tipo_mov=tipo_mov,
        ref=ref,
        doc=doc,
        alicuota=alicuota,
        base=base,
        importe=importe,
        row_index=row_index,
    )


def parse_auxiliary_rows(path: Path) -> tuple[list[AuxiliaryRow], list[AuxiliaryRow], list[AuxiliaryRow]]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    clearing_rows: list[AuxiliaryRow] = []
    factura_rows: list[AuxiliaryRow] = []
    retencion_rows: list[AuxiliaryRow] = []

    for row_index, line in enumerate(lines, start=1):
        if not line.strip():
            continue
        if line.startswith("Cobranza Clearing"):
            clearing_rows.append(parse_aux_line(line, row_index))
        elif line.startswith("Factura"):
            factura_rows.append(parse_aux_line(line, row_index))
        elif line.startswith("Retenci"):
            retencion_rows.append(parse_aux_line(line, row_index))

    return clearing_rows, factura_rows, retencion_rows


def write_headers(ws, headers: list[HeaderData]) -> None:
    first = headers[0]

    write_text(ws["A1"], first.fiserv_name)
    write_text(ws["A2"], first.fiserv_address)
    write_text(ws["A3"], first.fiserv_cuit)

    write_text(ws["A6"], f"Apellido y Nombre o Razón Social: {first.comercio}")
    write_text(ws["A7"], first.domicilio)
    write_text(ws["G7"], "N° de Liq.: " + " / ".join(h.liq_number for h in headers if h.liq_number))
    write_text(ws["A8"], f"C.U.I.T.: {first.cuit}")

    write_text(ws["A11"], "- Transacciones inmediatas")
    ws["A12"] = f"Monto presentado: {sum(h.monto_presentado for h in headers):.2f}"
    ws["A13"] = f"Monto transferido: {sum(h.monto_transferido for h in headers):.2f}"
    write_text(ws["A14"], "- Movimientos diferidos")
    ws["A15"] = f"Monto a cobrar: {sum(h.monto_a_cobrar for h in headers):.2f}"
    ws["A16"] = f"Monto cobrado: {sum(h.monto_cobrado for h in headers):.2f}"


def set_layout(ws) -> None:
    widths = {
        "A": 10.00,
        "B": 13.86,
        "C": 15.00,
        "D": 13.86,
        "E": 15.57,
        "F": 15.86,
        "G": 14.57,
        "H": 23.00,
        "I": 36.71,
        "J": 15.57,
        "K": 38.57,
        "L": 15.57,
        "M": 13.00,
        "N": 13.00,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for col in ("F", "G", "J", "L", "M"):
        for cell in ws[col]:
            cell.alignment = Alignment(horizontal="right")


def add_daily_blocks(ws, grouped_rows: dict[str, list[QrRow]]) -> tuple[list[int], list[int], int]:
    current_row = 18
    ventas_rows: list[int] = []
    arancel_rows: list[int] = []
    previous_running_total_cell = None

    for fecha in sorted(grouped_rows.keys(), key=lambda s: datetime.strptime(s, "%d.%m.%Y")):
        rows = sorted(
            grouped_rows[fecha],
            key=lambda r: (r.source_index, r.terminal, int(r.lote), int(r.cupon), r.row_index),
        )

        header_row = current_row + 1
        dash_row = current_row + 2
        data_start = current_row + 3

        write_text(ws[f"A{header_row}"], "Transac")
        write_text(ws[f"B{header_row}"], "Fecha Oper.")
        write_text(ws[f"C{header_row}"], "Terminal")
        write_text(ws[f"D{header_row}"], "Lote")
        write_text(ws[f"E{header_row}"], "Cupon")
        write_text(ws[f"F{header_row}"], "Ventas c/desc")
        write_text(ws[f"G{header_row}"], "Dto.Arancel")
        write_text(ws[f"H{header_row}"], "ID")
        write_text(ws[f"I{header_row}"], "Billetera")

        write_text(ws[f"A{dash_row}"], "--------")
        write_text(ws[f"B{dash_row}"], "-------------")
        write_text(ws[f"C{dash_row}"], "-----------")
        write_text(ws[f"D{dash_row}"], "-----------")
        write_text(ws[f"E{dash_row}"], "-----------")
        write_text(ws[f"F{dash_row}"], "------------------")
        write_text(ws[f"G{dash_row}"], "-------------------")
        write_text(ws[f"H{dash_row}"], "-------------------------")
        write_text(ws[f"I{dash_row}"], "-------------------------------")

        for offset, qr in enumerate(rows):
            row = data_start + offset
            write_text(ws[f"A{row}"], "QR")
            write_text(ws[f"B{row}"], qr.fecha)
            write_text(ws[f"C{row}"], qr.terminal)
            write_text(ws[f"D{row}"], qr.lote)
            write_text(ws[f"E{row}"], qr.cupon)
            ws[f"F{row}"] = qr.ventas
            ws[f"G{row}"] = qr.arancel
            write_text(ws[f"H{row}"], qr.ident)
            write_text(ws[f"I{row}"], qr.billetera)

        data_end = data_start + len(rows) - 1
        subtotal_row = data_end + 2

        write_text(ws[f"G{subtotal_row}"], "Ventas Qr:")
        ws[f"H{subtotal_row}"] = f"=SUM(F{data_start}:F{data_end})"
        ventas_rows.append(subtotal_row)

        if previous_running_total_cell is None:
            ws[f"J{subtotal_row}"] = f"=H{subtotal_row}"
        else:
            ws[f"J{subtotal_row}"] = f"={previous_running_total_cell}+H{subtotal_row}"
        previous_running_total_cell = f"J{subtotal_row}"

        write_text(ws[f"G{subtotal_row+1}"], "Arancel:")
        ws[f"H{subtotal_row+1}"] = f"=SUM(G{data_start}:G{data_end})"
        arancel_rows.append(subtotal_row + 1)

        write_text(ws[f"G{subtotal_row+2}"], "Iva:")
        ws[f"H{subtotal_row+2}"] = f"=H{subtotal_row+1}*0.21"

        write_text(ws[f"G{subtotal_row+3}"], "Neto:")
        ws[f"H{subtotal_row+3}"] = f"=H{subtotal_row}-H{subtotal_row+1}-H{subtotal_row+2}"

        current_row = subtotal_row + 5

    return ventas_rows, arancel_rows, current_row


def add_final_summary(ws, ventas_rows: list[int], arancel_rows: list[int], start_row: int) -> None:
    total_ventas_formula = "=" + "+".join(f"H{row}" for row in ventas_rows)
    total_arancel_formula = "=" + "+".join(f"H{row}" for row in arancel_rows)

    write_text(ws[f"K{start_row}"], "Ventas Totales:")
    ws[f"L{start_row}"] = total_ventas_formula

    write_text(ws[f"K{start_row+1}"], "Arancel Total:")
    ws[f"L{start_row+1}"] = total_arancel_formula
    ws[f"M{start_row+1}"] = f"=L{start_row+1}/L{start_row}"

    write_text(ws[f"K{start_row+2}"], "IVA Total:")
    ws[f"L{start_row+2}"] = f"=L{start_row+1}*0.21"

    write_text(ws[f"K{start_row+3}"], "Neto:")
    ws[f"L{start_row+3}"] = f"=L{start_row}-L{start_row+1}-L{start_row+2}"


def add_auxiliary_section(ws, title: str, headers: list[str], rows: list[AuxiliaryRow], start_row: int) -> int:
    if not rows:
        return start_row

    current_row = start_row + 2

    # Write Title
    write_text(ws[f"A{current_row}"], title)

    header_row = current_row + 1
    dash_row = current_row + 2
    data_start = current_row + 3

    # Write Headers
    for col_idx, header_text in enumerate(headers, start=1):
        col_letter = chr(64 + col_idx)
        write_text(ws[f"{col_letter}{header_row}"], header_text)

    # Write Dashes
    dashes = ["--------", "-------------", "-----------", "-------------------------------", "-------------------", "-------------------", "-------------------", "-------------------"]
    for col_idx, dash_text in enumerate(dashes[:len(headers)], start=1):
        col_letter = chr(64 + col_idx)
        write_text(ws[f"{col_letter}{dash_row}"], dash_text)

    # Write Data
    for offset, r in enumerate(rows):
        row = data_start + offset
        write_text(ws[f"A{row}"], r.transac)
        write_text(ws[f"B{row}"], r.fecha)
        write_text(ws[f"C{row}"], r.periodo)
        write_text(ws[f"D{row}"], r.tipo_mov)
        write_text(ws[f"E{row}"], r.ref)
        write_text(ws[f"F{row}"], r.doc)
        if r.base is not None:
            ws[f"G{row}"] = r.base
            ws[f"H{row}"] = r.importe
        else:
            ws[f"G{row}"] = ""
            ws[f"H{row}"] = r.importe

    data_end = data_start + len(rows) - 1
    total_row = data_end + 2

    write_text(ws[f"G{total_row}"], "Total:")
    ws[f"H{total_row}"] = f"=SUM(H{data_start}:H{data_end})"

    return total_row


def add_pivot_data_sheet(wb: Workbook, grouped_rows: dict[str, list[QrRow]]) -> None:
    ws = wb.create_sheet("Datos QR")
    headers = ("Fecha", "Terminal", "Billetera", "Ventas", "Arancel", "IVA")
    for col_idx, title in enumerate(headers, start=1):
        write_text(ws.cell(row=1, column=col_idx), title)

    row_num = 2
    for fecha in sorted(grouped_rows.keys(), key=lambda s: datetime.strptime(s, "%d.%m.%Y")):
        rows = sorted(
            grouped_rows[fecha],
            key=lambda r: (r.source_index, r.terminal, int(r.lote), int(r.cupon), r.row_index),
        )
        for qr in rows:
            write_text(ws.cell(row=row_num, column=1), qr.fecha)
            write_text(ws.cell(row=row_num, column=2), qr.terminal)
            write_text(ws.cell(row=row_num, column=3), qr.billetera)
            ws.cell(row=row_num, column=4, value=qr.ventas)
            ws.cell(row=row_num, column=5, value=qr.arancel)
            ws.cell(row=row_num, column=6, value=f"=E{row_num}*0.21")
            row_num += 1

    for col in ("D", "E", "F"):
        for cell in ws[col]:
            if cell.row > 1:
                cell.number_format = CURRENCY_FORMAT

    ws.column_dimensions["A"].width = 13
    ws.column_dimensions["B"].width = 15
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 15
    ws.column_dimensions["F"].width = 15


def apply_number_formats(ws) -> None:
    for row in ws.iter_rows():
        for cell in row:
            if cell.column in (6, 7, 8, 10, 12) and isinstance(cell.value, (int, float)):
                cell.number_format = CURRENCY_FORMAT

    for cell in ws["L"]:
        if isinstance(cell.value, (int, float)):
            cell.number_format = CURRENCY_FORMAT

    for cell in ws["M"]:
        if isinstance(cell.value, (int, float)):
            cell.number_format = PERCENT_FORMAT

    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                if cell.column in (8, 10, 12):
                    cell.number_format = CURRENCY_FORMAT
                elif cell.coordinate.startswith("M"):
                    cell.number_format = PERCENT_FORMAT


def build_workbook(
    headers: list[HeaderData],
    grouped_rows: dict[str, list[QrRow]],
    clearing_rows: list[AuxiliaryRow],
    factura_rows: list[AuxiliaryRow],
    retencion_rows: list[AuxiliaryRow],
) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Hoja1"

    write_headers(ws, headers)
    ventas_rows, arancel_rows, next_row = add_daily_blocks(ws, grouped_rows)
    add_final_summary(ws, ventas_rows, arancel_rows, next_row + 1)

    current_row = next_row + 5
    aux_headers = ["Transac", "Fecha Oper.", "Periodo", "Tipo Mov", "Referencia", "Documento", "Base", "Importe"]
    current_row = add_auxiliary_section(ws, "Cobranza Clearing", aux_headers, clearing_rows, current_row)
    current_row = add_auxiliary_section(ws, "Facturas / Percepciones", aux_headers, factura_rows, current_row)
    current_row = add_auxiliary_section(ws, "Retenciones IIBB", aux_headers, retencion_rows, current_row)

    add_pivot_data_sheet(wb, grouped_rows)
    set_layout(ws)
    apply_number_formats(ws)

    return wb


def create_daily_pivot_table(workbook_path: Path, excluded_terminals: set[str]) -> None:
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    workbook = None

    try:
        workbook = excel.Workbooks.Open(str(workbook_path.resolve()))
        source_sheet = workbook.Worksheets("Datos QR")

        try:
            workbook.Worksheets("Pivot Diaria").Delete()
        except Exception:
            pass

        pivot_sheet = workbook.Worksheets.Add()
        pivot_sheet.Name = "Pivot Diaria"

        last_row = source_sheet.Cells(source_sheet.Rows.Count, 1).End(-4162).Row
        last_col = source_sheet.Cells(1, source_sheet.Columns.Count).End(-4159).Column
        source_range = source_sheet.Range(source_sheet.Cells(1, 1), source_sheet.Cells(last_row, last_col))

        pivot_cache = workbook.PivotCaches().Create(SourceType=1, SourceData=source_range)
        pivot_table = pivot_cache.CreatePivotTable(TableDestination=pivot_sheet.Cells(3, 1), TableName="PivotDiariaQR")

        fecha_field = pivot_table.PivotFields("Fecha")
        fecha_field.Orientation = 1
        fecha_field.Position = 1

        pivot_table.AddDataField(pivot_table.PivotFields("Ventas"), "Suma de Ventas", -4157)
        pivot_table.AddDataField(pivot_table.PivotFields("Arancel"), "Suma de Arancel", -4157)
        pivot_table.AddDataField(pivot_table.PivotFields("IVA"), "Suma de IVA", -4157)

        pivot_sheet.Cells(1, 1).Value = "Tabla dinámica diaria QR"
        if excluded_terminals:
            pivot_sheet.Cells(2, 1).Value = "Terminales excluidas: " + ", ".join(sorted(excluded_terminals))
        pivot_sheet.Columns("A:D").AutoFit()
        workbook.Save()
    finally:
        if workbook is not None:
            workbook.Close(SaveChanges=True)
        excel.Quit()


def main() -> None:
    parser = argparse.ArgumentParser(description="Genera una liquidación QR Fiserv consolidada por día.")
    parser.add_argument("txt_files", nargs="+", help="Archivos TXT de Fiserv a consolidar.")
    parser.add_argument("-o", "--output", required=True, help="Ruta del archivo XLSX de salida.")
    parser.add_argument(
        "--exclude-terminal",
        action="append",
        default=[],
        help="Terminal a excluir del detalle y de la tabla dinámica. Puede repetirse.",
    )
    args = parser.parse_args()

    headers: list[HeaderData] = []
    grouped_rows: dict[str, list[QrRow]] = defaultdict(list)
    excluded_terminals = set(args.exclude_terminal)

    all_clearing: list[AuxiliaryRow] = []
    all_facturas: list[AuxiliaryRow] = []
    all_retenciones: list[AuxiliaryRow] = []

    for source_index, txt_path_str in enumerate(args.txt_files):
        txt_path = Path(txt_path_str)
        header, rows = parse_qr_rows(txt_path, source_index)
        headers.append(header)
        for row in rows:
            if row.terminal in excluded_terminals:
                continue
            grouped_rows[row.fecha].append(row)

        c_rows, f_rows, r_rows = parse_auxiliary_rows(txt_path)
        all_clearing.extend(c_rows)
        all_facturas.extend(f_rows)
        all_retenciones.extend(r_rows)

    wb = build_workbook(headers, grouped_rows, all_clearing, all_facturas, all_retenciones)
    wb.save(args.output)
    if win32 is not None:
        create_daily_pivot_table(Path(args.output), excluded_terminals)
    else:
        print('Note: pywin32 not available; skipped native Excel PivotTable step.')


if __name__ == "__main__":
    main()
