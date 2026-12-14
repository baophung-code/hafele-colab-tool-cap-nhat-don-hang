"""Logic điền 4 cột. Hàm thuần: nhận dict/list, trả giá trị + log. Không đụng file."""
import difflib
import re
from collections import defaultdict
from datetime import datetime

from readers import norm_key

COL_GROSS, COL_NET, COL_REP, COL_CHANNEL = 'Gross sale', 'Net sale', 'Nhân viên kinh doanh', 'Mã kênh bán hàng'
FIELD_COL = {'gross': COL_GROSS, 'net': COL_NET, 'rep': COL_REP, 'channel': COL_CHANNEL}
LEVEL_ERROR, LEVEL_WARN = 'Lỗi', 'Cảnh báo'
NOT_CHOSEN = 'Chưa chọn file {}'
# Lý do khi tên rep (sau khi fuzzy vẫn không khớp) không có trong Sale region -> không điền được Mã kênh.
REGION_MISS_PREFIX, REGION_MISS_SUFFIX = 'Nhân viên "', '" không có trong file Sale region'
# Khớp tên rep gần đúng với khóa trong Sale region (lệch dấu/khoảng trắng/1-2 ký tự) để bớt ô kênh bỏ trống.
CHANNEL_FUZZY_CUTOFF = 0.90


def _build_tone_canon():
    """Bảng quy đổi kiểu bỏ dấu CŨ -> MỚI ở cụm oa/oe/uy (o/u là âm đệm): 'Hòang' -> 'Hoàng',
    'Thúy' -> 'Thuý', 'Hoè' giữ nguyên. Hai cách viết này là CÙNG một tên trong tiếng Việt."""
    toned = {'o': 'òóỏõọ', 'u': 'ùúủũụ', 'a': 'àáảãạ', 'e': 'èéẻẽẹ', 'y': 'ỳýỷỹỵ'}
    table = {}
    for glide, main in (('o', 'a'), ('o', 'e'), ('u', 'y')):
        for t in range(5):
            old = toned[glide][t] + main    # dấu trên âm đệm (kiểu cũ)
            new = glide + toned[main][t]     # dấu trên nguyên âm chính (kiểu mới)
            table[old] = new
            table[old.capitalize()] = new.capitalize()   # đầu từ viết hoa: 'Òa' -> 'Oà'
    return table


_TONE_CANON = _build_tone_canon()


def canon_vn(s):
    """Quy tên về MỘT dạng bỏ dấu để so khớp không lệ thuộc kiểu gõ cũ/mới. Không đổi nghĩa."""
    for old, new in _TONE_CANON.items():
        if old in s:
            s = s.replace(old, new)
    return s
MONTH_ABBR = ('Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec')
TEST_ORDER = 'Vinhtest41'
_DATE_RE = re.compile(r'^(\d{1,2})/(\d{1,2})/(\d{4})')


def parse_billing(v):
    """Trả (năm, tháng) từ ô Ngày billing (datetime hoặc text dd/mm/yyyy [HH:MM]); None nếu không đọc được."""
    if isinstance(v, datetime):
        return v.year, v.month
    m = _DATE_RE.match(norm_key(v))
    if not m:
        return None
    day, month, year = (int(x) for x in m.groups())
    if not (1 <= month <= 12 and 1 <= day <= 31):
        return None
    return year, month


def _to_year(v):
    try:
        return int(float(norm_key(v)))
    except ValueError:
        return None


def build_ratio_table(rows):
    """rows: (year, month, channel, gross, net) -> {(year, 'Jan', channel): Σnet / Σgross}."""
    sums = defaultdict(lambda: [0.0, 0.0])
    for year, month, channel, gross, net in rows:
        year, month, channel = _to_year(year), norm_key(month), norm_key(channel)
        if year is None or not month or not channel:
            continue
        s = sums[(year, month, channel)]
        s[0] += float(gross or 0)
        s[1] += float(net or 0)
    return {k: n / g for k, (g, n) in sums.items() if g != 0}


def split_test_rows(rows):
    kept = [r for r in rows if r['ma_don'] != TEST_ORDER]
    dropped = [r['row'] for r in rows if r['ma_don'] == TEST_ORDER]
    return kept, dropped


def _to_money(v):
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return None


def _present(v):
    return norm_key(v) != ''


def lookup_channel(rep, sale_region):
    """Tra kênh theo tên rep: khớp chính xác trước; rồi khớp sau khi quy chuẩn kiểu bỏ dấu
    (Hòang == Hoàng); cuối cùng mới khớp gần đúng (>= ngưỡng)."""
    key = norm_key(rep)
    channel = sale_region.get(key)
    if channel is not None:
        return channel
    ck = canon_vn(key)
    for rk, ch in sale_region.items():     # khớp chính xác sau khi quy chuẩn dấu
        if canon_vn(rk) == ck:
            return ch
    near = difflib.get_close_matches(key, list(sale_region), n=1, cutoff=CHANNEL_FUZZY_CUTOFF)
    return sale_region[near[0]] if near else None


def _same(field, a, b):
    if field in ('gross', 'net'):
        x, y = _to_money(a), _to_money(b)
        return x is not None and y is not None and abs(x - y) < 0.01
    return norm_key(a) == norm_key(b)


def _fill_one(r, gross, sale_name, sale_region, ratios):
    """Trả (giá trị 4 cột, cảnh báo [(cột, lý do)], lỗi {lý do: [cột]}).
    Nguồn tra được -> điền giá trị nguồn (ghi đè ô đã có nếu khác). Nguồn không tra được -> giữ ô đã có."""
    odo, ex = r['odo'], r.get('existing') or {}
    res = {f: (ex.get(f) if _present(ex.get(f)) else None) for f in FIELD_COL}
    warns, errors = [], {}

    def resolve(field, src, reason):
        """Điền ô `field` từ giá trị nguồn `src`; trả lý do nếu ô vẫn trống."""
        if src is not None:
            if res[field] is None or not _same(field, res[field], src):
                res[field] = src
            return None
        if res[field] is not None:
            return None
        errors.setdefault(reason, []).append(FIELD_COL[field])
        return reason

    if not odo:
        empty = [FIELD_COL[f] for f in FIELD_COL if res[f] is None]
        if empty:
            errors['Dòng không có Mã ODO'] = empty
        return res, warns, errors

    src_gross, why = None, f'ODO {odo} không có trong file Gross Sale'
    if gross is None:
        why = NOT_CHOSEN.format('Gross Sale')
    elif odo in gross:
        src_gross = _to_money(gross[odo])
        why = f'Net Value của ODO {odo} trong Gross Sale không phải số: {gross[odo]!r}'
    why_gross = resolve('gross', src_gross, why)

    if sale_name is None:
        why_rep = resolve('rep', None, NOT_CHOSEN.format('Sale name'))
    else:
        why_rep = resolve('rep', sale_name.get(odo), f'ODO {odo} không có trong file Sale name')

    src_channel = None
    if res['rep'] is None:
        why = why_rep
    elif sale_region is None:
        why = NOT_CHOSEN.format('Sale region')
    else:
        src_channel = lookup_channel(res['rep'], sale_region)
        why = f'{REGION_MISS_PREFIX}{res["rep"]}{REGION_MISS_SUFFIX}'
    why_channel = resolve('channel', src_channel, why)

    src_net, why = None, None
    if res['gross'] is None:
        why = why_gross
    elif res['channel'] is None:
        why = why_channel
    elif _to_money(res['gross']) is None:
        why = f'{COL_GROSS} đang có không phải số: "{res["gross"]}"'
    elif ratios is None:
        why = NOT_CHOSEN.format('Netsale')
    else:
        period = parse_billing(r['billing'])
        raw = norm_key(r['billing'])
        if period is None:
            why = f'Ngày billing sai định dạng (cần dd/mm/yyyy): "{raw}"' if raw else 'Ngày billing trống'
        else:
            year, month = period
            ratio = ratios.get((year, MONTH_ABBR[month - 1], norm_key(res['channel'])))
            if ratio is None:
                why = (f'Không có tỉ lệ Net/Gross cho kỳ {month:02d}/{year}, kênh {res["channel"]} '
                       f'trong sheet Datadump')
            else:
                src_net = round(_to_money(res['gross']) * ratio, 2)
    resolve('net', src_net, why)
    return res, warns, errors


def fill_rows(rows, gross, sale_name, sale_region, ratios):
    """Nguồn nào = None nghĩa là user không chọn file đó. Trả (results {row: {gross, net, rep, channel}}, logs [{row, odo, level, cols, reason}])."""
    results, logs = {}, []
    for r in rows:
        res, warns, errors = _fill_one(r, gross, sale_name, sale_region, ratios)
        results[r['row']] = res
        base = {'row': r['row'], 'odo': r['odo']}
        logs += [{**base, 'level': LEVEL_WARN, 'cols': col, 'reason': why} for col, why in warns]
        logs += [{**base, 'level': LEVEL_ERROR, 'cols': ', '.join(cols), 'reason': why}
                 for why, cols in errors.items()]
    return results, logs
