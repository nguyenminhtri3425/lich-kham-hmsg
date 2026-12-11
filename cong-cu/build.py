"""Ghép dữ liệu lịch vào trang: python3 build.py"""
import os
h = os.path.dirname(os.path.abspath(__file__))
t = open(os.path.join(h, 'template.html'), encoding='utf-8').read()
d = open(os.path.join(h, 'schedule.json'), encoding='utf-8').read().replace('</', '<\\/')
open(os.path.join(h, '..', 'index.html'), 'w', encoding='utf-8').write(t.replace('__DATA__', d))
print('Da tao index.html')
