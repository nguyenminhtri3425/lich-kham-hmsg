"""Ẩn tên bác sĩ: đổi mọi tên thành 'BS Xxxx 01', 'BS Xxxx 02'...
parse.py tự gọi khi AN_TEN = True. Chạy riêng: python3 an_ten.py  (ẩn tên trong schedule.json có sẵn)."""
import json, os, re

MAU = 'BS Xxxx'
_W = r'[\wÀ-ỹ]'


def _sub_word(s, a, b):
    return re.sub(r'(?<!' + _W + ')' + re.escape(a) + r'(?!' + _W + ')', b, s)


def an_ten(entries):
    names = sorted({e['name'] for e in entries if e.get('name') and not e['name'].startswith(MAU)})
    m = {n: f'{MAU} {i + 1:02d}' for i, n in enumerate(names)}
    order = sorted(m.items(), key=lambda x: -len(x[0]))
    for e in entries:
        if e.get('name') in m:
            e['name'] = m[e['name']]
        for k in ('note', 'status', 'specLabel'):
            v = e.get(k) or ''
            if not v:
                continue
            for n, a in order:
                v = v.replace(n, a)
            for n, a in order:
                bare = re.sub(r'^BS\.?\s*', '', n)
                if len(bare) > 2:
                    v = _sub_word(v, bare, a)
            v = v.replace('BS ' + MAU, MAU)
            e[k] = v
    return entries


if __name__ == '__main__':
    f = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'schedule.json')
    d = json.load(open(f, encoding='utf-8'))
    an_ten(d['entries'])
    json.dump(d, open(f, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    print('Da an ten trong schedule.json')
