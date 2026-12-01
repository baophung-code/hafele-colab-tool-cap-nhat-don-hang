"""Ghi file output: sheet upload đã điền 4 cột + sheet Log lỗi."""
import openpyxl

from readers import FIELD_COLUMNS, norm_key

LOG_SHEET = 'Log lỗi'
LOG_HEADER = ['Dòng', 'Mã ODO', 'Loại', 'Cột liên quan', 'Lý do']


def write_output(upload_path, out_path, results, drop_rows, logs):
    """results: {dòng gốc: {gross, net, rep, channel}}; drop_rows: dòng gốc cần xóa;
    logs: [{row (dòng trong file output), odo, level, cols, reason}]."""
    wb = openpyxl.load_workbook(upload_path)
    ws = wb.worksheets[0]
    header = [norm_key(c.value) for c in ws[1]]
    col_of = {field: header.index(name) + 1 for field, name in FIELD_COLUMNS}

    for row, values in results.items():
        for field, col in col_of.items():
            ws.cell(row, col).value = values[field]
    for row in sorted(drop_rows, reverse=True):
        ws.delete_rows(row)

    if LOG_SHEET in wb.sheetnames:
        del wb[LOG_SHEET]
    log_ws = wb.create_sheet(LOG_SHEET)
    log_ws.append(LOG_HEADER)
    for entry in logs:
        log_ws.append([entry['row'], entry['odo'], entry.get('level', 'Lỗi'), entry['cols'], entry['reason']])
    for letter, width in zip('ABCDE', (8, 14, 10, 45, 90)):
        log_ws.column_dimensions[letter].width = width

    wb.save(out_path)
