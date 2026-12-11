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
    """Tóm tắt NGẮN, thân thiện với user: chỉ nêu số đơn, số đơn còn vấn đề và cảnh báo chính."""
    s = summary
    bo = f', đã bỏ {s["dropped"]} dòng test' if s['dropped'] else ''
    lines = [f'XONG. Đã xử lý {s["rows"]} đơn{bo}.']
    if not s.get('problem_rows'):
        lines.append('Tất cả điền đủ, không có cảnh báo.')
    else:
        lines.append(f'{s["problem_rows"]} đơn chưa điền đủ '
                     f'({s["error_count"]} lỗi, {s["warn_count"]} cảnh báo) — chi tiết ở sheet "Log lỗi".')
        reps = s.get('reps_missing_region') or []
        if reps:
            lines.append(f'Lưu ý: {len(reps)} nhân viên kinh doanh không có trong file Sale region nên '
                         'đơn của họ chưa điền được "Mã kênh bán hàng" (cần bổ sung tên vào Sale region):')
            lines += [f'   - {ten}' for ten in reps]
    lines.append(f'File kết quả: {os.path.basename(out_path)}')
    return '\n'.join(lines)
