"""Контактный лист: страницы docx/pdf одной картинкой, чтобы посмотреть на вёрстку глазами.

python preview.py работа.docx лист.png [--pages 1-8,12] [--dpi 70] [--cols 4]
"""
import argparse
import os
import tempfile

import stpenv

stpenv.require()
from PIL import Image  # noqa: E402

import render  # noqa: E402


def sheet(src, out, pages=None, dpi=70, cols=4):
    with tempfile.TemporaryDirectory() as t:
        if src.lower().endswith('.docx'):
            pdf = os.path.join(t, 'a.pdf')
            render.to_pdf(src, pdf)
            src = pdf
        d = stpenv.pdflib().open(src)
        nums = range(1, len(d) + 1)
        if pages:
            nums = []
            for x in pages.split(','):
                a, _, b = x.partition('-')
                nums += range(int(a), int(b or a) + 1)
        ims = []
        for n in nums:
            if n <= len(d):
                m = d[n - 1].get_pixmap(dpi=dpi)
                ims.append(Image.frombytes('RGB', (m.width, m.height), m.samples))
        d.close()
    if not ims:
        raise SystemExit(f'Нет таких страниц: {pages}')
    w, h = max(i.width for i in ims) + 6, max(i.height for i in ims) + 6
    res = Image.new('RGB', (w * min(cols, len(ims)), h * -(-len(ims) // cols)), '#888')
    for k, i in enumerate(ims):
        res.paste(i, (k % cols * w + 3, k // cols * h + 3))
    res.save(out)
    return len(ims)



def sheets(src, folder, pages=None, dpi=80, per=6, cols=3):
    """Страницы по шесть на картинку: текст ещё читается, а картинок немного. Вернуть пути."""
    with tempfile.TemporaryDirectory() as t:
        pdf = src
        if src.lower().endswith('.docx'):
            pdf = os.path.join(t, 'a.pdf')
            render.to_pdf(src, pdf)
        with stpenv.pdflib().open(pdf) as d:
            total = len(d)
        nums = []
        for x in (pages or f'1-{total}').split(','):
            a, _, b = x.partition('-')
            nums += [n for n in range(int(a), int(b or a) + 1) if n <= total]
        out = []
        for k in range(0, len(nums), per):
            f = os.path.join(folder, f'sheet-{k // per + 1:02d}.png')
            sheet(pdf, f, ','.join(map(str, nums[k:k + per])), dpi, cols)
            out.append(f)
    return out


if __name__ == '__main__':
    a = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument('src')
    a.add_argument('out')
    a.add_argument('--pages')
    a.add_argument('--dpi', type=int, default=70)
    a.add_argument('--cols', type=int, default=4)
    x = a.parse_args()
    print('страниц на листе:', sheet(x.src, x.out, x.pages, x.dpi, x.cols))
