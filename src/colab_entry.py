"""Điểm vào cho notebook Google Colab: không GUI, không hộp thoại. Chỉ gọi readers + pipeline."""
import glob
import os
from datetime import datetime, timedelta, timezone

import readers
import sale_region_store
from pipeline import run_job


def gio_vn():
    """Colab chạy giờ UTC -> ép về giờ VN (UTC+7) để tên file output không lệch giờ."""
    return datetime.now(timezone(timedelta(hours=7))).replace(tzinfo=None)


def _excel_files(input_dir):
    paths = glob.glob(os.path.join(str(input_dir), '*.*'))
    return sorted(p for p in paths
                  if os.path.splitext(p)[1].lower() in ('.xlsx', '.xlsm')
                  and not os.path.basename(p).startswith('~$'))


def chay_colab(input_dir, out_dir, progress=print, now=None,
               master_url=None, master_secret=None, seed=None):
    """Nhận diện file trong input_dir, dựng Sale region từ master (tải Drive, gộp file nếu có, ghi lại),
    rồi chạy. Trả (đường dẫn output, summary)."""
    mapping = readers.detect_roles(_excel_files(input_dir))
    for role in readers.ROLES:
        if role == 'sale_region':     # Sale region lấy từ master, không nhắc chọn
            continue
        if role not in mapping:
            progress(f'Lưu ý: chưa chọn {readers.ROLE_LABELS[role]} '
                     f'-> không điền: {readers.AFFECTED_COLUMNS[role]} (ô đã có sẵn giá trị của các cột này vẫn giữ nguyên).')

    master = sale_region_store.tai_master(master_url, master_secret) if master_url else None
    if master is None:
        master = dict(seed or {})
    file_path = mapping.get('sale_region')
    if file_path:
        master = sale_region_store.gop_master(master, readers.read_sale_region(file_path))
        if master_url:
            ok = sale_region_store.luu_master(master_url, master_secret, master)
            progress('Đã cập nhật danh sách Kênh bán hàng (Sale region) lên máy chủ.' if ok
                     else 'Lưu ý: chưa cập nhật được danh sách Kênh bán hàng lên máy chủ (vẫn dùng cho lần chạy này).')
    sale_region = master if master else None

    return run_job(mapping, now=now or gio_vn(), out_dir=str(out_dir), progress=progress,
                   sale_region=sale_region)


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
            lines.append(f'Lưu ý: {len(reps)} nhân viên kinh doanh không có trong danh sách Kênh bán hàng '
                         '(Sale region) nên đơn của họ chưa điền được "Mã kênh bán hàng":')
            lines += [f'   - {ten}' for ten in reps]
    mr = s.get('missing_rep') or []
    if s.get('missing_rep_rows'):
        lines.append(f'⚠️ {s["missing_rep_rows"]} đơn CHƯA CÓ "Nhân viên kinh doanh" — đã TÔ VÀNG trong file '
                     '(cột Nhân viên kinh doanh + ô phụ thuộc). Cần bổ sung file Sale name cho các ODO:')
        lines += [f'   - {odo}' for odo in mr[:30]]
        if len(mr) > 30:
            lines.append(f'   ... và {len(mr) - 30} ODO khác (xem sheet "Log lỗi").')
    lines.append(f'File kết quả: {os.path.basename(out_path)}')
    return '\n'.join(lines)
