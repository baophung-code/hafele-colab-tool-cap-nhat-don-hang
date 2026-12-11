"""Ghi file output: sheet upload đã điền 4 cột + sheet Log lỗi."""
import os
import re
import zipfile

import openpyxl
from openpyxl.styles import PatternFill

from readers import FIELD_COLUMNS, norm_key

VANG = PatternFill(fill_type='solid', fgColor='FFFF00')
# Khi 1 dòng thiếu NVKD: luôn tô ô 'rep'; 'channel'/'net' chỉ tô nếu cũng trống.
HIGHLIGHT_FIELDS = ('rep', 'channel', 'net')

LOG_SHEET = 'Log lỗi'
LOG_HEADER = ['Dòng', 'Mã ODO', 'Loại', 'Cột liên quan', 'Lý do']


def write_output(upload_path, out_path, results, drop_rows, logs, highlight_rep_rows=()):
    """results: {dòng gốc: {gross, net, rep, channel}}; drop_rows: dòng gốc cần xóa;
    logs: [{row (dòng trong file output), odo, level, cols, reason}];
    highlight_rep_rows: dòng gốc thiếu NVKD -> tô vàng."""
    wb = openpyxl.load_workbook(upload_path)
    ws = wb.worksheets[0]
    header = [norm_key(c.value) for c in ws[1]]
    col_of = {field: header.index(name) + 1 for field, name in FIELD_COLUMNS}

    hl = set(highlight_rep_rows or ())
    for row, values in results.items():
        for field, col in col_of.items():
            ws.cell(row, col).value = values[field]
        if row in hl:
            for field in HIGHLIGHT_FIELDS:
                cell = ws.cell(row, col_of[field])
                if field == 'rep' or norm_key(cell.value) == '':
                    cell.fill = VANG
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
    _to_shared_strings(out_path)


_INLINE = re.compile(r'<c ([^>]*?)t="inlineStr"([^>]*)><is>(.*?)</is></c>', re.S)
_EMPTY_NUM = re.compile(r'<c ([^>]*?) t="n"(?:></c>|/>)')
_SS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'
_SS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings'


def _to_shared_strings(path):
    """openpyxl ghi chữ dạng inlineStr, không có sharedStrings.xml -> hệ thống TMS không đọc được
    (user phải mở Excel Save lại). Chuyển sang sharedStrings + bỏ ô rỗng t="n", giống file Excel lưu."""
    with zipfile.ZipFile(path) as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    strings, index = [], {}

    def to_shared(m):
        inner = m.group(3)
        if inner not in index:
            index[inner] = len(strings)
            strings.append(inner)
        return f'<c {m.group(1)}t="s"{m.group(2)}><v>{index[inner]}</v></c>'

    for name in parts:
        if name.startswith('xl/worksheets/') and name.endswith('.xml'):
            xml = parts[name].decode('utf-8')
            xml = _EMPTY_NUM.sub(r'<c \1/>', _INLINE.sub(to_shared, xml))
            parts[name] = xml.encode('utf-8')
    parts['xl/sharedStrings.xml'] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(strings)}" uniqueCount="{len(strings)}">'
        + ''.join(f'<si>{x}</si>' for x in strings) + '</sst>').encode('utf-8')
    ct = parts['[Content_Types].xml'].decode('utf-8')
    if 'sharedStrings' not in ct:
        ct = ct.replace('</Types>', f'<Override PartName="/xl/sharedStrings.xml" ContentType="{_SS_TYPE}"/></Types>')
    rels = parts['xl/_rels/workbook.xml.rels'].decode('utf-8')
    if 'sharedStrings' not in rels:
        rels = rels.replace('</Relationships>',
                            f'<Relationship Id="rIdSharedStrings" Type="{_SS_REL}" Target="sharedStrings.xml"/>'
                            '</Relationships>')
    parts['[Content_Types].xml'], parts['xl/_rels/workbook.xml.rels'] = ct.encode('utf-8'), rels.encode('utf-8')

    tmp = path + '.tmp'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    os.replace(tmp, path)
