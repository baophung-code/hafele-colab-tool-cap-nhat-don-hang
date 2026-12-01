"""Logic điền 4 cột. Hàm thuần: nhận dict/list, trả giá trị + log. Không đụng file."""
import re
from collections import defaultdict
from datetime import datetime

from readers import norm_key

COL_GROSS, COL_NET, COL_REP, COL_CHANNEL = 'Gross sale', 'Net sale', 'Nhân viên kinh doanh', 'Mã kênh bán hàng'
FIELD_COL = {'gross': COL_GROSS, 'net': COL_NET, 'rep': COL_REP, 'channel': COL_CHANNEL}
LEVEL_ERROR, LEVEL_WARN = 'Lỗi', 'Cảnh báo'
NOT_CHOSEN = 'Chưa chọn file {}'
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


def _same(field, a, b):
    if field in ('gross', 'net'):
        x, y = _to_money(a), _to_money(b)
        return x is not None and y is not None and abs(x - y) < 0.01
    return norm_key(a) == norm_key(b)


def _fill_one(r, gross, sale_name, sale_region, ratios):
    """Trả (giá trị 4 cột, cảnh báo [(cột, lý do)], lỗi {lý do: [cột]}).
    Ô đã có giá trị thì giữ nguyên; lệch với file nguồn -> cảnh báo và không điền các ô phụ thuộc
    (NVKD -> Mã kênh -> Net sale, Gross sale -> Net sale)."""
    odo, ex = r['odo'], r.get('existing') or {}
    res = {f: (ex.get(f) if _present(ex.get(f)) else None) for f in FIELD_COL}
    warns, errors, conflict = [], {}, set()

    def resolve(field, src, reason):
        """Điền ô `field` từ giá trị nguồn `src`; trả lý do nếu ô vẫn trống."""
        col = FIELD_COL[field]
        if res[field] is not None:
            if src is not None and not _same(field, res[field], src):
                warns.append((col, f'{col} đang là "{res[field]}", file nguồn là "{src}" -> giữ giá trị đang có'))
                conflict.add(field)
            return None
        if src is not None:
            res[field] = src
            return None
        errors.setdefault(reason, []).append(col)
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
    if 'rep' in conflict:
        why = f'Không điền vì {COL_REP} đang có khác file nguồn'
    elif res['rep'] is None:
        why = why_rep
    elif sale_region is None:
        why = NOT_CHOSEN.format('Sale region')
    else:
        src_channel = sale_region.get(norm_key(res['rep']))
        why = f'Nhân viên "{res["rep"]}" không có trong file Sale region'
    why_channel = resolve('channel', src_channel, why)

    src_net, why = None, None
    blocked = [FIELD_COL[f] for f in ('gross', 'channel') if f in conflict]
    if blocked:
        why = f'Không tính Net sale vì {" và ".join(blocked)} đang có khác file nguồn'
    elif res['gross'] is None:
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
