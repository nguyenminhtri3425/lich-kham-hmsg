"""Parse weekly doctor schedule workbook -> schedule.json"""
import json, re, sys, datetime as dt
import openpyxl

SRC = sys.argv[1]
OUT = sys.argv[2]

wb = openpyxl.load_workbook(SRC)

LOC = {
    'PK 245': 'Phòng khám Gold',
    'L12': 'Lầu 12 (Khu khám dịch vụ)',
    'TT TẦNG M': 'Tầng M',
    'PHÒNG KHÁM': 'Khu vực khám',
}
# Địa chỉ của từng khu khám (hiện trên trang)
ADDR = {
    'Phòng khám Gold': '245 Phan Xích Long',
    'Lầu 12 (Khu khám dịch vụ)': '295 Phan Xích Long',
    'Tầng M': '295 Phan Xích Long',
    'Khu vực khám': '295 Phan Xích Long',
    'Tầng 6 (Khu Nội soi)': '295 Phan Xích Long',
}
OFF_WORDS = ['OFF', 'RT', 'ĐI HỌC', 'PHÉP', 'NGHỈ']

# canonical specialty by keyword (checked in order, on upper-cased label)
SPEC = [
    ('GÂY MÊ', 'Gây mê – Hồi sức'),
    ('CAN THIỆP MẠCH NÃO', 'Can thiệp mạch não'),
    ('LỒNG NGỰC', 'Ngoại tim mạch – Lồng ngực'),
    ('NGOẠI TIM', 'Ngoại tim mạch – Lồng ngực'),
    ('TIM', 'Nội tim mạch'),
    ('NGOẠI TK', 'Ngoại thần kinh – Cột sống'),
    ('NGOẠI THẦN KINH', 'Ngoại thần kinh – Cột sống'),
    ('TÂM LÝ', 'Tâm lý – Tâm thần kinh'),
    ('THẦN KINH', 'Nội thần kinh'),
    ('UNG BƯỚU', 'Ung bướu'),
    ('NHŨ', 'Ung bướu'),
    ('NGOẠI TH', 'Ngoại tiêu hóa – Gan mật tụy'),
    ('NGOẠI TIÊU HÓA', 'Ngoại tiêu hóa – Gan mật tụy'),
    ('NGOẠI TỔNG QUÁT', 'Ngoại tổng quát'),
    ('TIÊU HÓA', 'Nội tiêu hóa – Viêm gan'),
    ('VIÊM GAN', 'Nội tiêu hóa – Viêm gan'),
    ('NHI', 'Nhi'),
    ('DA LIỄU', 'Da liễu'),
    ('SẢN', 'Sản phụ khoa'),
    ('TAI MŨI HỌNG', 'Tai mũi họng'),
    ('TIẾT NIỆU', 'Thận – Tiết niệu'),
    ('NỘI THẬN', 'Nội thận'),
    ('CXK', 'Cơ xương khớp'),
    ('CƠ XƯƠNG KHỚP', 'Cơ xương khớp'),
    ('CTCH', 'Cơ xương khớp'),
    ('PHỤC HỒI', 'Phục hồi chức năng'),
    ('NỘI TIẾT', 'Nội tiết'),
    ('HÔ HẤP', 'Hô hấp'),
    ('RĂNG', 'Răng hàm mặt'),
    ('MẮT', 'Mắt'),
    ('DINH DƯỠNG', 'Dinh dưỡng'),
    ('NỘI TỔNG QUÁT', 'Nội tổng quát'),
]


def canon(label):
    u = re.sub(r'\s+', ' ', label.upper())
    for k, v in SPEC:
        if k in u:
            return v
    return 'Chưa xếp được'


def clean(s):
    return re.sub(r'[ \t]+', ' ', str(s)).strip()


def nice_name(s):
    """'BS NGUYEN VAN A' / 'Bs. nguyen van a' -> 'BS Nguyen Van A'"""
    s = clean(s)
    s = re.sub(r'^(BS|Bs|bs)\.?\s*', '', s)
    m = re.match(r'^(PGS|TS|ThS)\.?\s*', s)
    pre = 'BS'
    if m:
        pre = m.group(1)
        s = s[m.end():]
    s = ' '.join(w if '.' in w and len(w) <= 3 else w.capitalize() for w in s.split())
    s = re.sub(r'\b([A-ZĐ][a-zđ]?)\.([a-zà-ỹđ])', lambda m: m.group(1).capitalize() + '.' + m.group(2).upper(), s)
    return f'{pre} {s}'.strip()


def is_off(text):
    u = text.upper().strip()
    return any(u == w or u.startswith(w) for w in OFF_WORDS)


def off_label(text):
    u = text.upper()
    if 'PHÉP' in u: return 'Nghỉ phép'
    if 'ĐI HỌC' in u: return 'Đi học'
    if u.startswith('RT'): return 'Không khám (RT)'
    return 'Nghỉ'


def parse_people(text):
    """Return list of {name, note, off}. Splits on newline and '/'."""
    out = []
    text = clean(text).replace('\n ', '\n')
    lines = [l.strip() for l in re.split(r'\n', str(text)) if l.strip()]
    merged = []
    for l in lines:
        if l.startswith('(') and merged:
            merged[-1] += ' ' + l
        else:
            merged.append(l)
    for l in merged:
        for part in [p.strip() for p in re.split(r'/', l) if p.strip()]:
            note = ''
            m = re.search(r'\(([^)]*)\)\s*$', part)
            if m:
                note = m.group(1).strip()
                part = part[:m.start()].strip()
            out.append({'raw': part, 'note': note})
    return out


def merged_lookup(ws):
    tl = {}
    for rng in ws.merged_cells.ranges:
        v = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                tl[(r, c)] = (v, rng)
    def get(r, c):
        if (r, c) in tl:
            return tl[(r, c)]
        return ws.cell(r, c).value, None
    return get


def day_columns(ws):
    for r in range(1, 8):
        cols = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip().startswith(('Thứ', 'Chủ')):
                cols[c] = v.strip()
        if len(cols) == 7:
            datecell = None
            for c in sorted(cols):
                v = ws.cell(r - 1, c).value
                if isinstance(v, str) and 'DATE(' in v:
                    y, mo, d = map(int, re.findall(r'\d+', v)[:3])
                    datecell = dt.date(y, mo, d)
                    break
            start = datecell
            dates = {c: (start + dt.timedelta(i)).isoformat() for i, c in enumerate(sorted(cols))}
            return dates, r
    raise ValueError(ws.title)


def shift_from_label(lbl):
    u = (lbl or '').upper()
    times = re.search(r'\(([^)]*)\)', lbl or '')
    t = times.group(1).strip() if times else ''
    t = t.replace('H', 'h').replace(' ', '')
    if 'SÁNG' in u: return 'S', t
    if 'CHIỀU' in u: return 'C', t
    if 'TỐI' in u: return 'T', t
    return None, t


entries = []


def nice_room(r):
    r = clean(r)
    r = re.sub(r'(?i)^(phòng\.?\s*khám|phòng\.?|pk)\s*', 'Phòng ', r).strip()
    r = re.sub(r'Phòng M\.?\s*(\d+)', r'Phòng M\1', r)
    if r == 'Phòng': r = 'Phòng khám sớm'
    return r


def add(loc, spec_label, room, date, shift, time, cell_text, sheet):
    for p in parse_people(cell_text):
        raw, note = p['raw'], p['note']
        sh = shift
        nl = note.upper()
        if nl in ('S', 'C'):
            sh = nl
            note = ''
        off = False
        status = ''
        if is_off(raw):
            off, status = True, off_label(raw)
            name = ''
        else:
            name = nice_name(raw)
            if 'PHÉP' in nl:
                off, status, note = True, 'Nghỉ phép', ''
        tm = time
        if note and re.search(r'\d+\s*g|\d+h', note.lower()):
            tm, note = note.replace('g', 'h'), ''
        if note:
            note = nice_name(note) if re.match(r'(?i)bs', note) else note
        entries.append(dict(loc=loc, spec=canon(spec_label), specLabel=clean(spec_label).replace('\n', ' '),
                            room=nice_room(room) if room else '', date=date, shift=sh, time=tm, name=name, off=off,
                            status=status, note=note))


DEFAULT_TIME = {'S': '7h00–11h30', 'C': '12h30–16h00'}

for ws in wb:
    if ws.title not in LOC:
        continue
    loc = LOC[ws.title]
    get = merged_lookup(ws)
    dates, hdr = day_columns(ws)
    daycols = sorted(dates)
    first = daycols[0]
    is_shift_sheet = any(shift_from_label(ws.cell(r, 2).value)[0] for r in range(hdr + 1, ws.max_row + 1))
    section = None
    seen_merges = set()
    for r in range(hdr + 1, ws.max_row + 1):
        a, arng = get(r, 1)
        a = clean(a) if a else ''
        if a.startswith('Người lập'):
            break
        if a.startswith('**'):
            continue
        if is_shift_sheet:
            # full-width header row = section
            if arng is not None and arng.max_col >= daycols[-1] and arng.min_row == arng.max_row:
                section = a
                continue
            blab = ws.cell(r, 2).value
            sh, tm = shift_from_label(blab)
            if not a and not sh:
                continue
            room_lines = [l.strip() for l in a.split('\n') if l.strip()]
            room = room_lines[0] if room_lines else ''
            extra = ' '.join(room_lines[1:])
            spec_label = section or extra or room
            if ws.title == 'TT TẦNG M':
                spec_label = extra or room
            if extra and section:
                room = f'{room} ({extra.strip("()")})'
            if not sh:
                # e.g. "Phòng Khám 06:30" – early session, no shift column
                m = re.search(r'(\d{1,2}:\d{2})', room)
                tm = f'từ {m.group(1).replace(":", "h")}' if m else ''
                sh = 'S'
                spec_label = 'Khám sớm'
                room = re.sub(r'\s*\d{1,2}:\d{2}', '', room).strip()
            tm = tm or DEFAULT_TIME.get(sh, '')
            for c in daycols:
                v, rng = get(r, c)
                if v is None or not str(v).strip():
                    continue
                if rng is not None and (rng.max_row - rng.min_row) > 3:
                    # tall merge = whole column note (e.g. Off on Sunday)
                    key = (str(rng), r)
                    if is_off(str(v)):
                        if (str(rng)) in seen_merges:
                            continue
                        seen_merges.add(str(rng))
                        entries.append(dict(loc=loc, spec='*', specLabel='', room='', date=dates[c], shift=None,
                                            time='', name='', off=True, status=off_label(str(v)), note='',
                                            sheet=ws.title, closed=True))
                    continue
                if rng is not None and rng.max_row > rng.min_row and rng.min_row != r:
                    continue  # handled on first row
                shifts = [sh]
                if rng is not None and rng.max_row > rng.min_row:
                    shifts = []
                    for rr in range(rng.min_row, rng.max_row + 1):
                        s2, _ = shift_from_label(ws.cell(rr, 2).value)
                        shifts.append(s2)
                    shifts = [s for s in shifts if s]
                    if not shifts:
                        shifts = [sh]
                for s in shifts:
                    t2 = tm
                    if s != sh:
                        rr = [rr for rr in range(rng.min_row, rng.max_row + 1) if shift_from_label(ws.cell(rr, 2).value)[0] == s][0]
                        t2 = shift_from_label(ws.cell(rr, 2).value)[1] or DEFAULT_TIME.get(s, '')
                    add(loc, spec_label, room, dates[c], s, t2, str(v), ws.title)
        else:
            if not a:
                continue
            room = ''
            if ws.title == 'L12':
                b = clean(ws.cell(r, 2).value or '')
                room = b if b.upper().startswith('PK') else ''
                if b and not room:
                    a = f'{a} – {b}'
            spec_label = a
            for c in daycols:
                v, rng = get(r, c)
                if v is None or not str(v).strip():
                    continue
                if rng is not None and (rng.max_row - rng.min_row) > 3:
                    if is_off(str(v)) and str(rng) not in seen_merges:
                        seen_merges.add(str(rng))
                        entries.append(dict(loc=loc, spec='*', specLabel='', room='', date=dates[c], shift=None,
                                            time='', name='', off=True, status=off_label(str(v)), note='',
                                            sheet=ws.title, closed=True))
                    continue
                add(loc, spec_label, room, dates[c], None, '', str(v), ws.title)
            # fill shift times for S/C markers
    # post: default times for marked shifts in grid sheets
for e in entries:
    if e['shift'] in ('S', 'C') and not e['time']:
        e['time'] = DEFAULT_TIME[e['shift']]
    e['time'] = (e['time'] or '').replace('-', '–').replace('h–', 'h–')

week_dates = sorted({e['date'] for e in entries})
title = clean(wb['PHÒNG KHÁM'].cell(1, 1).value).replace('\n', ' ')
# Lịch hội chẩn là lịch nội viện, không đưa lên trang cho khách
# Đổi tên gọi trong ghi chú phòng
for e in entries:
    if e.get('room'): e['room'] = e['room'].replace('Khám Vú', 'Khám Nhũ').replace('KHÁM VÚ', 'KHÁM NHŨ')
# Lịch Chủ nhật bổ sung (cong-cu/chu-nhat.json): ngày nào có thì thay lịch CN của Excel ở Khu vực khám
import os as _os
_cn = _os.path.join(_os.path.dirname(_os.path.abspath(__file__)), 'chu-nhat.json')
if _os.path.exists(_cn):
    _sup = {k: v for k, v in json.load(open(_cn, encoding='utf-8')).items() if not k.startswith('_')}
    _days = {e['date'] for e in entries}
    for _d, _rows in _sup.items():
        if _d not in _days:
            continue
        entries = [e for e in entries if not (e['date'] == _d and e['loc'] == 'Khu vực khám' and not e.get('closed'))]
        for r in _rows:
            room = 'Phòng ' + r['phong'] + (' (' + r['ghi_chu'] + ')' if r.get('ghi_chu') else '')
            for k in r['khoa']:
                entries.append(dict(loc='Khu vực khám', spec=k, specLabel='', room=room, date=_d, shift='S',
                                    time=r.get('gio') or '7h–11h30', name=r['bs'], off=False, status='', note='',
                                    sheet='chu-nhat.json'))
        print('  lịch CN bổ sung', _d, len(_rows), 'dòng')
# Giờ làm việc: 295 Phan Xích Long làm tới SÁNG chủ nhật (chiều CN nghỉ), CN chỉ mở Khu vực khám;
# Phòng khám Gold (245) làm tới hết thứ 7 (CN nghỉ). Ca nào trong Excel nằm ngoài giờ này thì bỏ.
def _sun(d):
    return datetime.date.fromisoformat(d).weekday() == 6
_kept = []
for e in entries:
    if _sun(e['date']):
        if e['loc'] == 'Phòng khám Gold':
            continue
        if e['shift'] in ('C', 'T'):
            continue
        # CN chỉ mở Khu vực khám; Lầu 12, Tầng M, Tầng 6... nghỉ
        if not e.get('closed'):
            if e['loc'] != 'Khu vực khám' or '(Tầng 6)' in (e['room'] or ''):
                print('  bỏ ca CN ngoài Khu vực khám:', e['date'], e['loc'], e['room'], e['name'])
                continue
        if e['shift'] is None and not e.get('closed'):
            e['shift'] = 'S'
    _kept.append(e)
entries = _kept
HIDE_LOCS = {'Phòng khám Gold'}
entries = [e for e in entries if e['loc'] not in HIDE_LOCS]
# Phòng ghi "(Tầng 6)" là khu Nội soi: tách thành khu khám riêng
ROOM_LOC = [('(Tầng 6)', 'Tầng 6 (Khu Nội soi)')]
for e in entries:
    for key, newloc in ROOM_LOC:
        if key in e['room']:
            e['loc'] = newloc
# Ẩn tên bác sĩ trước khi ghi (repo GitHub để công khai). Muốn hiện tên thật: AN_TEN = False
AN_TEN = True
if AN_TEN:
    import sys as _sys
    _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
    from an_ten import an_ten
    entries = an_ten(entries)
json.dump({'week': [week_dates[0], week_dates[-1]], 'locations': [l for l in list(LOC.values()) + [x[1] for x in ROOM_LOC] if l not in HIDE_LOCS], 'addr': {k: v for k, v in ADDR.items() if k not in HIDE_LOCS},
           'entries': entries}, open(OUT, 'w'), ensure_ascii=False, separators=(',',':'))
print(len(entries), week_dates[0], week_dates[-1])
