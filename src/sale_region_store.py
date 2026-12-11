"""Master 'tên NVKD -> Kênh bán hàng' (Sale region) lưu bền vững trên Drive admin qua Apps Script.
Mọi thao tác mạng FAIL-SOFT: hỏng thì trả None/False, không ném exception, không chặn luồng chính.
Chỉ dùng thư viện chuẩn."""
import json
import urllib.request


def gop_master(master, them):
    """Trả master MỚI = master + them; trùng tên thì `them` (file user chọn) ghi đè. Không sửa tham số."""
    ra = dict(master or {})
    for ten, kenh in (them or {}).items():
        ra[ten] = kenh
    return ra


def _post(url, payload, timeout=30):
    body = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(url, data=body, method='POST',
                                 headers={'Content-Type': 'application/json'})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode('utf-8'))


def tai_master(url, secret):
    """Tải master từ Drive. Trả dict {tên: kênh} (chuỗi) hoặc None nếu lỗi / chưa có / server từ chối."""
    try:
        kq = _post(url, {'secret': secret, 'action': 'get_master'})
        if kq.get('ok') and isinstance(kq.get('master'), dict):
            return {str(k): str(v) for k, v in kq['master'].items()}
    except Exception:
        pass
    return None


def luu_master(url, secret, master):
    """Ghi đè master lên Drive. Trả True nếu server báo ok, False nếu lỗi. IM LẶNG."""
    try:
        return bool(_post(url, {'secret': secret, 'action': 'save_master', 'master': master}).get('ok'))
    except Exception:
        return False
