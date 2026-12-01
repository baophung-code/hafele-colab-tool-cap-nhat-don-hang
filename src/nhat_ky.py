"""Nhật ký MỖI lần chạy Colab để DEV kéo về check bug khi khách báo lỗi.

Mỗi lần chạy -> 1 zip riêng `CAPNHAT_<yyyymmdd>_<hhmmss>_<OK|LOI>.zip` (giờ VN) gồm:
manifest.json (trạng thái, traceback, commit tool, hash input, tóm tắt), run.log (console + tiến trình),
input/ output/ của ĐÚNG lần chạy đó. Gửi lên Apps Script (chỉ ghi) -> folder Drive `log`.
FAIL-SOFT: mọi lỗi log đều bị nuốt; log chưa gửi được thì lưu tạm, gửi bù lần sau.
Chỉ dùng thư viện chuẩn (+ openpyxl nếu có) — không thêm dependency."""
import base64
import datetime
import hashlib
import io
import json
import platform
import subprocess
import sys
import time
import traceback
import urllib.request
import zipfile
from pathlib import Path

PREFIX = 'CAPNHAT'
_GIO_VN = datetime.timezone(datetime.timedelta(hours=7))


def _sha256(p):
    h = hashlib.sha256()
    with open(p, 'rb') as f:
        for khuc in iter(lambda: f.read(1 << 20), b''):
            h.update(khuc)
    return h.hexdigest()


def _commit_tool(thu_muc_bundle):
    if not thu_muc_bundle:
        return None
    try:
        r = subprocess.run(['git', '-C', str(thu_muc_bundle), 'rev-parse', 'HEAD'],
                           capture_output=True, text=True, timeout=10)
        return r.stdout.strip() or None
    except Exception:
        return None


class _Tee:
    """Ghi song song ra console thật + buffer, KHÔNG nuốt output."""

    def __init__(self, that, buf):
        self._that, self._buf = that, buf

    def write(self, s):
        self._buf.write(s)
        return self._that.write(s)

    def flush(self):
        self._that.flush()

    def __getattr__(self, ten):
        return getattr(self._that, ten)


class NhatKyChay:
    """Dùng:  nk = NhatKyChay(INPUT_DIR, BUNDLE_DIR)
              try:
                  with nk: ...; nk.dat_output(file_ra); nk.dat_tom_tat(summary)
              finally: gui_log(nk, URL, SECRET)
    Bắt MỌI exception để ghi traceback rồi raise lại nguyên vẹn (không đổi hành vi)."""

    def __init__(self, thu_muc_vao, thu_muc_bundle=None):
        self._file_vao = sorted(p for p in Path(thu_muc_vao).iterdir() if p.is_file())
        self.thu_muc_bundle = thu_muc_bundle
        self._output = None
        self._tom_tat = None
        self.trang_thai = None
        self.traceback = ''
        self.run_id = None
        self.ten_file = None
        self.zip_bytes = None
        self._buf = io.StringIO()

    def ghi(self, msg):
        """Ghi 1 dòng chỉ vào run.log (không in ra màn hình khách)."""
        self._buf.write(str(msg) + '\n')

    def dat_output(self, duong_dan):
        self._output = Path(duong_dan)

    def dat_tom_tat(self, tom_tat):
        self._tom_tat = tom_tat

    def __enter__(self):
        self._bat_dau = datetime.datetime.now(_GIO_VN)
        self._stdout_cu = sys.stdout
        sys.stdout = _Tee(self._stdout_cu, self._buf)
        return self

    def __exit__(self, exc_type, exc, tb):
        sys.stdout = self._stdout_cu
        if exc_type is None:
            self.trang_thai = 'ok'
        else:
            self.trang_thai = ('loi_nguoi_dung' if exc_type.__name__ == 'SourceError'
                               else 'loi_khong_mong_doi')
            self.traceback = ''.join(traceback.format_exception(exc_type, exc, tb))
            self._buf.write('\n' + self.traceback)
        try:
            self._dong_goi()
        except Exception as e:                        # tuyệt đối không phá luồng chính
            print(f'  [!] Không đóng gói được nhật ký (bỏ qua): {e}')
        return False                                  # không nuốt exception

    def _dong_goi(self):
        self.run_id = self._bat_dau.strftime('%Y%m%d_%H%M%S')
        hau = 'OK' if self.trang_thai == 'ok' else 'LOI'
        self.ten_file = f'{PREFIX}_{self.run_id}_{hau}.zip'
        ket_thuc = datetime.datetime.now(_GIO_VN)
        manifest = {
            'run_id': self.run_id, 'trang_thai': self.trang_thai,
            'bat_dau': self._bat_dau.isoformat(timespec='seconds'),
            'ket_thuc': ket_thuc.isoformat(timespec='seconds'),
            'thoi_gian_chay_s': round((ket_thuc - self._bat_dau).total_seconds(), 1),
            'traceback': self.traceback, 'commit_tool': _commit_tool(self.thu_muc_bundle),
            'python': platform.python_version(), 'tom_tat': self._tom_tat,
            'input': [{'ten': f.name, 'kich_thuoc': f.stat().st_size, 'sha256': _sha256(f)}
                      for f in self._file_vao],
            'output': ({'ten': self._output.name} if self._output and self._output.exists() else None),
        }
        try:
            import openpyxl
            manifest['openpyxl'] = openpyxl.__version__
        except Exception:
            pass
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr('manifest.json', json.dumps(manifest, ensure_ascii=False, indent=2))
            z.writestr('run.log', self._buf.getvalue())
            for f in self._file_vao:
                z.write(f, f'input/{f.name}')
            if manifest['output']:
                z.write(self._output, f'output/{self._output.name}')
        self.zip_bytes = buf.getvalue()


def _post(url, secret, ten, zip_bytes):
    body = json.dumps({'secret': secret, 'ten': ten,
                       'zip_b64': base64.b64encode(zip_bytes).decode('ascii')}).encode('utf-8')
    req = urllib.request.Request(url, data=body, method='POST',
                                 headers={'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=30) as r:
        kq = json.loads(r.read().decode('utf-8'))
    if not kq.get('ok'):
        raise RuntimeError(kq.get('loi', 'server từ chối'))


def _post_co_retry(url, secret, ten, zip_bytes, so_lan=3):
    loi = None
    for i in range(so_lan):
        try:
            _post(url, secret, ten, zip_bytes)
            return None
        except Exception as e:
            loi = e
            if i < so_lan - 1:
                time.sleep(2 * (i + 1))
    return loi


def gui_log(nk, url, secret, thu_muc_cho_gui='/content/work/log_cho_gui'):
    """Gửi log lần này (+ gửi bù log tồn). IM LẶNG, không bao giờ ném exception. True nếu gửi xong lần này."""
    try:
        if not url or nk.zip_bytes is None:
            return False
        cho = Path(thu_muc_cho_gui)
        ton = sorted(cho.glob('*.zip')) if cho.is_dir() else []
        if _post_co_retry(url, secret, nk.ten_file, nk.zip_bytes) is not None:
            cho.mkdir(parents=True, exist_ok=True)
            (cho / nk.ten_file).write_bytes(nk.zip_bytes)
            return False
        for p in ton:                                  # mạng đã thông -> gửi bù
            if _post_co_retry(url, secret, p.name, p.read_bytes(), so_lan=1) is None:
                p.unlink()
        return True
    except Exception:
        return False


def giai_nen_an_toan(duong_dan_zip, thu_muc_dich):
    """Phía DEV: giải nén zip log (dữ liệu KHÔNG tin cậy), chặn zip-slip. -> manifest (dict)."""
    dich = Path(thu_muc_dich).resolve()
    dich.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(duong_dan_zip) as z:
        for ten in z.namelist():
            goc = (dich / ten).resolve()
            if goc.parent != dich and dich not in goc.parents:
                raise ValueError(f'Tên file nguy hiểm trong zip: {ten}')
        z.extractall(dich)
    return json.loads((dich / 'manifest.json').read_text(encoding='utf-8'))
