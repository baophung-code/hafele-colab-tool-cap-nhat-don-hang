"""Điểm vào cho notebook Google Colab: không GUI, không hộp thoại. Chỉ gọi readers + pipeline."""
import glob
import os
from datetime import datetime, timedelta, timezone

import readers
from pipeline import run_job


def gio_vn():
    """Colab chạy giờ UTC -> ép về giờ VN (UTC+7) để tên file output không lệch giờ."""
    return datetime.now(timezone(timedelta(hours=7))).replace(tzinfo=None)


def _excel_files(input_dir):
    paths = glob.glob(os.path.join(str(input_dir), '*.*'))
    return sorted(p for p in paths
                  if os.path.splitext(p)[1].lower() in ('.xlsx', '.xlsm')
                  and not os.path.basename(p).startswith('~$'))


def chay_colab(input_dir, out_dir, progress=print, now=None):
    """Nhận diện các file Excel trong input_dir rồi chạy. Trả (đường dẫn output, summary).
    Raise readers.SourceError nếu thiếu/trùng/không nhận diện được file."""
    mapping = readers.detect_roles(_excel_files(input_dir))
    for role in readers.ROLES:
        if role not in mapping:
            progress(f'Lưu ý: chưa chọn {readers.ROLE_LABELS[role]} '
                     f'-> không điền: {readers.AFFECTED_COLUMNS[role]} (ô đã có sẵn giá trị của các cột này vẫn giữ nguyên).')
    return run_job(mapping, now=now or gio_vn(), out_dir=str(out_dir), progress=progress)


def tom_tat(summary, out_path):
    s = summary
    lines = [f'XONG. {s["rows"]} dòng (đã loại {s["dropped"]} dòng test).']
    for col, n in s['filled'].items():
        up, kept = s['updated'][col], s['kept'][col]
        lines.append(f'  - {col}: điền mới {n}, cập nhật {up}, giữ nguyên {kept}, còn trống {s["rows"] - n - up - kept}')
    lines += [f'  - Sheet "Log lỗi": {s["error_count"]} lỗi, {s["warn_count"]} cảnh báo',
              f'File kết quả: {os.path.basename(out_path)}']
    return '\n'.join(lines)
