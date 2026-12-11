"""Điều phối 1 lần chạy: đọc 5 nguồn -> điền -> ghi file. Không phụ thuộc GUI."""
import os
import re
import sys
from bisect import bisect_left
from datetime import datetime

import matcher
import readers
import writer

_DOC_TU_MAPPING = object()  # sale_region mặc định: đọc từ file trong mapping (chỉ còn dùng cho test)


def default_out_dir():
    """Folder 'output' cạnh file .exe; khi chạy từ source thì ở thư mục gốc project."""
    if getattr(sys, 'frozen', False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
    return os.path.join(base, 'output')


def run_job(mapping, now=None, out_dir=None, progress=lambda msg: None, sale_region=_DOC_TU_MAPPING):
    """mapping: {vai trò: path} từ readers.detect_roles. `sale_region`: dict {tên: kênh} dựng sẵn
    (từ master); mặc định đọc từ file Sale region trong mapping. Trả (đường dẫn output, summary)."""
    upload_path = mapping['upload']
    progress('Đọc file upload...')
    rows = readers.read_upload(upload_path)

    def load(role, message, read):  # file không được chọn -> None
        if role not in mapping:
            return None
        progress(message)
        return read(mapping[role])

    gross = load('gross', 'Đọc Gross Sale...', readers.read_gross)
    sale_name = load('sale_name', 'Đọc Sale name...', readers.read_sale_name)
    if sale_region is _DOC_TU_MAPPING:
        sale_region = load('sale_region', 'Đọc Sale region...', readers.read_sale_region)
    ratios = load('netsale', 'Đọc Netsale / Datadump (file lớn, có thể mất vài giây)...',
                  lambda p: matcher.build_ratio_table(readers.read_datadump(p)))

    progress('Điền dữ liệu...')
    kept, dropped = matcher.split_test_rows(rows)
    results, logs = matcher.fill_rows(kept, gross, sale_name, sale_region, ratios)
    highlight_rows = {r['row'] for r in kept if results[r['row']]['rep'] is None}
    missing_rep = sorted({r['odo'] for r in kept
                          if results[r['row']]['rep'] is None and r['odo']})
    dropped.sort()
    for entry in logs:  # đổi sang số dòng trong file output (sau khi xóa dòng test)
        entry['row'] -= bisect_left(dropped, entry['row'])

    stem = os.path.splitext(os.path.basename(upload_path))[0]
    stem = re.sub(r'_filled_\d{8}_\d{4}(_\d+)?$', '', stem)  # chạy lại trên file kết quả: không nối đuôi 2 lần
    stamp = (now or datetime.now()).strftime('%Y%m%d_%H%M')
    out_dir = out_dir or default_out_dir()
    os.makedirs(out_dir, exist_ok=True)
    out_path = os.path.join(out_dir, f'{stem}_filled_{stamp}.xlsx')
    n = 1
    while os.path.exists(out_path):  # chạy nhiều lần trong cùng 1 phút: không ghi đè file cũ
        n += 1
        out_path = os.path.join(out_dir, f'{stem}_filled_{stamp}_{n}.xlsx')
    progress('Ghi file output...')
    writer.write_output(upload_path, out_path, results, dropped, logs,
                        highlight_rep_rows=highlight_rows)

    had = {r['row']: {f: v for f, v in r['existing'].items() if readers.norm_key(v)} for r in kept}
    filled = {name: sum(1 for row, r in results.items() if r[field] is not None and field not in had[row])
              for field, name in readers.FIELD_COLUMNS}
    updated = {name: sum(1 for row, r in results.items() if field in had[row] and r[field] is not had[row][field])
               for field, name in readers.FIELD_COLUMNS}
    kept_cells = {name: sum(1 for row, r in results.items() if field in had[row] and r[field] is had[row][field])
                  for field, name in readers.FIELD_COLUMNS}
    warns = sum(1 for e in logs if e['level'] == matcher.LEVEL_WARN)
    problem_rows = len({e['row'] for e in logs})
    reps_missing_region = sorted({
        e['reason'][len(matcher.REGION_MISS_PREFIX):-len(matcher.REGION_MISS_SUFFIX)]
        for e in logs
        if e['reason'].startswith(matcher.REGION_MISS_PREFIX)
        and e['reason'].endswith(matcher.REGION_MISS_SUFFIX)})
    summary = {'rows': len(kept), 'dropped': len(dropped), 'error_count': len(logs) - warns,
               'warn_count': warns, 'filled': filled, 'updated': updated, 'kept': kept_cells,
               'problem_rows': problem_rows, 'reps_missing_region': reps_missing_region,
               'missing_rep': missing_rep, 'missing_rep_rows': len(highlight_rows)}
    return out_path, summary
