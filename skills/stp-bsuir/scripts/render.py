"""docx -> pdf тем, что есть на компьютере: Word (через docx2pdf), LibreOffice или wordcraft-cli.

Перед работой программа вёрстки проходит пробу: шрифт с шириной букв Times New Roman и видимая формула.
Без этого страницы в содержании и переносы таблиц были бы неверными, хотя файл выглядел бы готовым.
"""
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

import stpenv

SOFFICE = ('soffice', 'libreoffice', '/Applications/LibreOffice.app/Contents/MacOS/soffice',
           r'C:\Program Files\LibreOffice\program\soffice.exe',
           r'C:\Program Files (x86)\LibreOffice\program\soffice.exe')
SERIF = r'Times ?New ?Roman|TimesNewRoman|LiberationSerif|Liberation Serif|Tinos|Termes|NimbusRoman'
HELP = {
    'нет': 'нет программы вёрстки (WordCraft, LibreOffice или Word)',
    'сбой': 'программа вёрстки не сработала',
    'шрифт': 'нет Times New Roman или Liberation Serif: ширина букв другая, страницы не совпадут с Word',
    'формула': 'формулы не видны (в Linux к LibreOffice нужен пакет libreoffice-math)',
}
_tested = None


class NotReady(RuntimeError):
    def __init__(self, found):
        self.kinds = {k for _, k, _ in found} or {'нет'}
        why = '; '.join(f'{n}: {HELP[k]}' + (f' ({d})' if d else '') for n, k, d in found) or HELP['нет']
        super().__init__(f'Вёрстка невозможна – {why}. Выполни: {stpenv.command("setup")}')


def engines():
    """Все найденные программы [(вид, путь), …]. STP_RENDER=word|soffice|wordcraft|none выбирает вручную."""
    want, got = os.environ.get('STP_RENDER', ''), []
    if want == 'none':
        return []
    if sys.platform == 'win32' or want == 'word':
        try:
            import docx2pdf  # noqa: F401
            got.append(('word', 'docx2pdf'))
        except ImportError:
            pass
    for c in SOFFICE:
        p = shutil.which(c) or (c if os.path.isfile(c) else None)
        if p:
            got.append(('soffice', p))
            break
    x = '.exe' if sys.platform == 'win32' else ''
    for p in (shutil.which('wordcraft-cli'), stpenv.exe(), os.path.expanduser('~/.local/bin/wordcraft-cli' + x),
              os.path.join(os.environ.get('LOCALAPPDATA', ''), r'Programs\ArtCraft\WordCraft\wordcraft-cli.exe'),
              r'C:\Program Files\ArtCraft\WordCraft\wordcraft-cli.exe'):
        if p and os.path.isfile(p):
            got.append(('wordcraft', p))
    return [e for e in got if not want or e[0] == want]


def _convert(kind, path, docx, pdf):
    if kind == 'word':
        import docx2pdf
        docx2pdf.convert(docx, pdf)
    elif kind == 'soffice':
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) if sys.version_info >= (3, 10) \
                else tempfile.TemporaryDirectory() as t:
            profile = pathlib.Path(t, 'profile').absolute().as_uri()
            subprocess.run([path, '--headless', '-env:UserInstallation=' + profile, '--convert-to', 'pdf',
                            '--outdir', t, docx], check=True, capture_output=True, timeout=240)
            shutil.move(os.path.join(t, os.path.splitext(os.path.basename(docx))[0] + '.pdf'), pdf)
    else:
        subprocess.run([path, 'convert', docx, pdf], check=True, capture_output=True, timeout=240)
    if not os.path.isfile(pdf):
        raise RuntimeError('PDF не создан')


def _why(e):
    s = getattr(e, 'stderr', None)
    s = s.decode('utf8', 'replace') if isinstance(s, bytes) else s
    return ' '.join((s or str(e) or type(e).__name__).split())[-300:]


def _probe(kind, path):
    """Пробная страница: None – всё в порядке, иначе (вид неисправности, подробности)."""
    from docx import Document
    from docx.oxml import parse_xml
    from docx.shared import Pt

    import mathml
    with tempfile.TemporaryDirectory() as t:
        a, b = os.path.join(t, 'a.docx'), os.path.join(t, 'a.pdf')
        d = Document()
        d.styles['Normal'].font.name, d.styles['Normal'].font.size = 'Times New Roman', Pt(14)
        d.add_paragraph('Начало пробы')
        d.add_paragraph()._p.append(parse_xml(mathml.omml(r'Q = \frac{W}{Z}')))
        d.add_paragraph('Конец пробы')
        d.save(a)
        try:
            _convert(kind, path, a, b)
        except Exception as e:  # noqa: BLE001 – у каждой программы свои ошибки
            return 'сбой', _why(e)
        with stpenv.pdflib().open(b) as f:
            p = f[0]
            if not any(re.search(SERIF, x[3]) for x in p.get_fonts()):
                return 'шрифт', 'вместо него ' + ', '.join(sorted({x[3].split('+')[-1] for x in p.get_fonts()}))
            y = {w[4]: w for w in p.get_text('words')}
            if 'Начало' not in y or 'Конец' not in y:
                return 'сбой', 'в PDF нет текста'
            top, low = y['Начало'][3], y['Конец'][1]
            seen = [w for w in p.get_text('words') if top - 2 < (w[1] + w[3]) / 2 < low + 2]
            seen += [g for g in p.get_drawings() if top < g['rect'].y0 < low]
            seen += [g for g in p.get_image_info() if top < g['bbox'][1] < low]
            if not seen:
                return 'формула', ''
    return None


def ready(fresh=False, math=True):
    """Первая программа, которая прошла пробу: (вид, путь). Иначе NotReady с причиной и командой.

    math=False – в работе нет формул: годится и программа, которая их не показывает.
    """
    global _tested
    if fresh or _tested is None:
        _tested = []
        for k, p in engines():
            _tested.append((k, p, _probe(k, p)))
            if not _tested[-1][2]:
                break
    for k, p, x in _tested:
        if not x:
            return k, p
    for k, p, x in _tested:
        if x[0] == 'формула' and not math:
            return k, p
    raise NotReady([(k,) + x for k, _, x in _tested])


def has_math(docx):
    with zipfile.ZipFile(docx) as z:
        return b'<m:oMath' in z.read('word/document.xml')


def to_pdf(docx, pdf):
    kind, path = ready(math=has_math(docx))
    try:
        _convert(kind, path, os.path.abspath(docx), os.path.abspath(pdf))
    except Exception as e:  # noqa: BLE001
        raise RuntimeError(f'{kind} не превратил {os.path.basename(docx)} в PDF: {_why(e)}') from e
    return kind


if __name__ == '__main__':
    if len(sys.argv) < 2:
        print('python render.py файл.docx [файл.pdf]   |  найдено:', engines())
    else:
        out = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(sys.argv[1])[0] + '.pdf'
        print(to_pdf(sys.argv[1], out), '->', out)
