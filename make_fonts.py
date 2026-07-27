# -*- coding: utf-8 -*-
"""
Готовит шрифты для веб-версии: скачивает вариативные файлы с Google Fonts
и «замораживает» ось насыщенности в отдельные статические начертания.

Зачем не вариативные: WebKit не всегда растеризует ось wght — заголовки
выходят тонкими, хотя font-weight задан. Статические файлы работают везде.

Запускается один раз; результат лежит в docs/fonts/ и коммитится.
Нужны: fonttools, brotli.
"""

import os
import re
import subprocess

from fontTools.ttLib import TTFont
from fontTools.varLib import instancer

UA = ('Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 '
      '(KHTML, like Gecko) Chrome/120.0 Safari/537.36')

DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'docs', 'fonts')

# семейство -> (запрос к Google Fonts, нужные насыщенности, нужные наборы символов)
FONTS = {
    'Commissioner':  ('Commissioner:wght@400..900', [600, 700], ['cyr-ext', 'cyr', 'lat']),
    'GolosText':     ('Golos+Text:wght@400..900',   [400, 600], ['cyr-ext', 'cyr', 'lat']),
    'JetBrainsMono': ('JetBrains+Mono:wght@400..700', [400, 700], ['cyr', 'lat']),
}

SUBSETS = {
    'U+0460-052F': 'cyr-ext',
    'U+0301, U+0400-045F': 'cyr',
    'U+0000-00FF': 'lat',
}


def fetch_variable(query):
    """Скачать вариативные woff2 по наборам символов. -> {'cyr': путь, ...}"""
    css = subprocess.run(
        ['curl', '-sS', '-A', UA,
         f'https://fonts.googleapis.com/css2?family={query}&display=swap'],
        capture_output=True, text=True, encoding='utf-8', check=True).stdout

    out = {}
    for block in css.split('@font-face'):
        url = re.search(r'url\((https://[^)]+\.woff2)\)', block)
        rng = re.search(r'unicode-range:\s*([^;]+);', block)
        if not url or not rng:
            continue
        for prefix, tag in SUBSETS.items():
            if rng.group(1).strip().startswith(prefix):
                path = os.path.join(DIR, f'_var-{tag}.woff2')
                subprocess.run(['curl', '-sS', '-o', path, url.group(1)], check=True)
                out[tag] = path
    return out


def main():
    os.makedirs(DIR, exist_ok=True)
    for name, (query, weights, subsets) in FONTS.items():
        sources = fetch_variable(query)
        for tag in subsets:
            src = sources.get(tag)
            if not src:
                print(f'{name} {tag}: набор символов не найден, пропускаю')
                continue
            for w in weights:
                font = instancer.instantiateVariableFont(
                    TTFont(src), {'wght': w}, inplace=False, updateFontNames=True)
                font.flavor = 'woff2'
                out = os.path.join(DIR, f'{name}-{w}-{tag}.woff2')
                font.save(out)
                check = TTFont(out)
                print(f'{os.path.basename(out):34} {os.path.getsize(out) // 1024:3} КБ  '
                      f'usWeightClass={check["OS/2"].usWeightClass} '
                      f'вариативный={"fvar" in check}')
        for path in set(sources.values()):
            os.remove(path)


if __name__ == '__main__':
    main()
