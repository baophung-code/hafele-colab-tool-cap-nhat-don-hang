"""Đọc các file Excel nguồn -> dict/list thuần Python. Chỉ module này biết cấu trúc Excel."""
import os
import re

import openpyxl

ROLES = ('upload', 'gross', 'sale_name', 'sale_region', 'netsale')
ROLE_LABELS = {
    'upload': 'File upload TMS',
    'gross': 'Gross Sale',
    'sale_name': 'Sale name',
    'sale_region': 'Sale region',
    'netsale': 'Netsale',
}
# Thiếu file nguồn nào thì những cột nào không điền được (trừ ô đã có sẵn giá trị)
AFFECTED_COLUMNS = {'gross': 'Gross sale, Net sale',
                    'sale_name': 'Nhân viên kinh doanh, Mã kênh bán hàng, Net sale',
                    'sale_region': 'Mã kênh bán hàng, Net sale', 'netsale': 'Net sale'}
# Từ khóa trong tên file (đã lower + bỏ khoảng trắng/_/-) -> vai trò
NAME_KEYWORDS = (('upload', 'upload'), ('gross', 'gross'), ('netsale', 'netsale'),
                 ('salename', 'sale_name'), ('region', 'sale_region'))

UPLOAD_COLS = ('Mã đơn hàng', 'Mã ODO', 'Gross sale', 'Net sale', 'Nhân viên kinh doanh',
               'Mã kênh bán hàng', 'Ngày billing')
# 4 cột tool điền: (khóa nội bộ, tên cột trong file upload)
FIELD_COLUMNS = (('gross', 'Gross sale'), ('net', 'Net sale'), ('rep', 'Nhân viên kinh doanh'),
                 ('channel', 'Mã kênh bán hàng'))
GROSS_KEY, GROSS_VALUE, GROSS_FIRST_ROW = 3, 6, 4
GROSS_MULTIPLIER = 100  # Net Value trong file Gross Sale bị thu nhỏ 100 lần -> nhân lại cho ra số tiền đúng
SALE_NAME_KEY, SALE_NAME_VALUE = 1, 12
DD_YEAR, DD_MONTH, DD_CHANNEL, DD_GROSS, DD_NET = 0, 1, 3, 12, 13


class SourceError(Exception):
    """Lỗi file nguồn khiến tool phải dừng; message hiển thị thẳng cho user."""


def norm_key(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r'\s+', ' ', str(v)).strip()


def _open(path, read_only=True):
    try:
        return openpyxl.load_workbook(path, read_only=read_only, data_only=True)
    except Exception as e:
        raise SourceError(f'Không mở được file "{os.path.basename(path)}": {e}') from e


def _header(ws):
    ws.reset_dimensions()  # file xuất từ hệ thống hay khai báo dimension sai (VD 'A1') -> đọc thiếu cột
    for row in ws.iter_rows(min_row=1, max_row=1, values_only=True):
        return [norm_key(v) for v in row]
    return []


def _cell(row, idx):
    return row[idx] if idx < len(row) else None


def _require(header, idx, name, path):
    if _cell(header, idx) != name:
        raise SourceError(f'File "{os.path.basename(path)}" thiếu cột "{name}" (cột thứ {idx + 1}).')


def _first_sheet(path):
    wb = _open(path)
    ws = wb.worksheets[0]
    ws.reset_dimensions()
    return wb, ws


def read_upload(path):
    wb, ws = _first_sheet(path)
    try:
        header = _header(ws)
        for name in UPLOAD_COLS:
            if name not in header:
                raise SourceError(f'File "{os.path.basename(path)}" thiếu cột "{name}".')
        i_don, i_odo, i_bill = (header.index(n) for n in ('Mã đơn hàng', 'Mã ODO', 'Ngày billing'))
        i_fields = {field: header.index(name) for field, name in FIELD_COLUMNS}
        rows = []
        for r, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if all(norm_key(v) == '' for v in row):
                continue
            rows.append({'row': r, 'odo': norm_key(_cell(row, i_odo)), 'ma_don': norm_key(_cell(row, i_don)),
                         'billing': _cell(row, i_bill),
                         'existing': {f: _cell(row, i) for f, i in i_fields.items()}})
        return rows
    finally:
        wb.close()


def _iter_key_value(path, key_idx, value_idx, first_row, key_name, value_name):
    """Duyệt các cặp (khóa đã chuẩn hóa, giá trị) theo thứ tự dòng, bỏ dòng không có khóa."""
    wb, ws = _first_sheet(path)
    try:
        header = _header(ws)
        _require(header, key_idx, key_name, path)
        _require(header, value_idx, value_name, path)
        pairs = []
        for row in ws.iter_rows(min_row=first_row, values_only=True):
            key = norm_key(_cell(row, key_idx))
            if key:
                pairs.append((key, _cell(row, value_idx)))
        return pairs
    finally:
        wb.close()


def _read_key_value(path, key_idx, value_idx, first_row, key_name, value_name):
    result = {}
    for key, value in _iter_key_value(path, key_idx, value_idx, first_row, key_name, value_name):
        result.setdefault(key, value)
    return result


def read_gross(path):
    """1 ODO có thể nhiều dòng (số tiền khác nhau) -> cộng dồn rồi nhân GROSS_MULTIPLIER. Bỏ ô trống;
    ô không phải số thì giữ nguyên giá trị đó (không nhân) để matcher log lỗi."""
    sums, bad = {}, {}
    for key, value in _iter_key_value(path, GROSS_KEY, GROSS_VALUE, GROSS_FIRST_ROW,
                                      'Reference Document', 'Net Value'):
        sums.setdefault(key, None)
        if norm_key(value) == '':
            continue
        try:
            sums[key] = (sums[key] or 0) + float(value)
        except (TypeError, ValueError):
            bad.setdefault(key, value)
    result = {k: (v if v is None else v * GROSS_MULTIPLIER) for k, v in sums.items()}
    result.update(bad)
    return result


def read_sale_name(path):
    raw = _read_key_value(path, SALE_NAME_KEY, SALE_NAME_VALUE, 2, 'Delivery', 'Name')
    return {k: norm_key(v) for k, v in raw.items() if norm_key(v)}


def _region_sheet(wb):
    for ws in wb.worksheets:
        if _header(ws)[:2] == ['Sale name', 'Channel']:
            return ws
    return None


def read_sale_region(path):
    wb = _open(path)
    try:
        ws = _region_sheet(wb)
        if ws is None:
            raise SourceError(f'File "{os.path.basename(path)}" không có sheet nào với cột "Sale name", "Channel".')
        result = {}
        for row in ws.iter_rows(min_row=2, values_only=True):
            name, channel = norm_key(_cell(row, 0)), norm_key(_cell(row, 1))
            if name and channel:
                result[name] = channel
        return result
    finally:
        wb.close()


def read_datadump(path):
    wb = _open(path)
    try:
        if 'Datadump' not in wb.sheetnames:
            raise SourceError(f'File "{os.path.basename(path)}" không có sheet "Datadump".')
        ws = wb['Datadump']
        ws.reset_dimensions()
        header = _header(ws)
        for idx, name in ((DD_YEAR, 'Year'), (DD_MONTH, 'Month'), (DD_CHANNEL, 'Channel'),
                          (DD_GROSS, 'Gross Sales'), (DD_NET, 'Net Sale')):
            _require(header, idx, name, path)
        return [tuple(_cell(row, i) for i in (DD_YEAR, DD_MONTH, DD_CHANNEL, DD_GROSS, DD_NET))
                for row in ws.iter_rows(min_row=2, values_only=True)]
    finally:
        wb.close()


# ---- nhận diện vai trò file ----

def _header_role(path):
    """Vai trò suy ra từ header, None nếu không khớp chữ ký nào."""
    wb = _open(path)
    try:
        if 'Datadump' in wb.sheetnames:
            return 'netsale'
        if _region_sheet(wb) is not None:
            return 'sale_region'
        header = _header(wb.worksheets[0])
        if 'Mã ODO' in header and 'Gross sale' in header:
            return 'upload'
        if _cell(header, GROSS_KEY) == 'Reference Document' and _cell(header, GROSS_VALUE) == 'Net Value':
            return 'gross'
        if _cell(header, SALE_NAME_KEY) == 'Delivery' and _cell(header, SALE_NAME_VALUE) == 'Name':
            return 'sale_name'
        return None
    finally:
        wb.close()


def _name_role(path):
    name = re.sub(r'[\s_\-]+', '', os.path.basename(path).lower())
    for kw, role in NAME_KEYWORDS:
        if kw in name:
            return role
    return None


def detect_roles(paths):
    """Trả {vai trò: path} cho các file nhận diện được (chỉ file upload là bắt buộc);
    raise SourceError nếu thiếu file upload / trùng vai trò / không nhận diện được."""
    found = {}
    for path in paths:
        fname = os.path.basename(path)
        by_name, by_header = _name_role(path), _header_role(path)
        if by_header is None:
            raise SourceError(f'Không nhận diện được file "{fname}" (header không khớp nguồn nào).')
        if by_name is not None and by_name != by_header:
            raise SourceError(f'File "{fname}": tên giống "{ROLE_LABELS[by_name]}" nhưng nội dung là '
                              f'"{ROLE_LABELS[by_header]}". Kiểm tra lại file.')
        if by_header in found:
            raise SourceError(f'Có 2 file cùng là "{ROLE_LABELS[by_header]}": '
                              f'"{os.path.basename(found[by_header])}" và "{fname}".')
        found[by_header] = path
    if 'upload' not in found:
        raise SourceError(f'Thiếu file bắt buộc: {ROLE_LABELS["upload"]}.')
    return {r: found[r] for r in ROLES if r in found}
