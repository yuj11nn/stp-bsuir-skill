"""Среда скилла: пакеты Python, программа вёрстки и шрифты. Только стандартная библиотека.

Всё скачанное лежит в одной папке (home()), системные пакеты и чужие окружения не меняются.
"""
import hashlib
import importlib
import os
import platform
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import urllib.request
import zipfile

SCRIPTS = os.path.dirname(os.path.abspath(__file__))
PACKAGES = {'docx': 'python-docx>=1.1', 'pymupdf|fitz': 'PyMuPDF>=1.23', 'PIL': 'Pillow>=9'}
PIP = 'https://bootstrap.pypa.io/pip/pip.pyz'
# Версия, на которой скилл проверен. Суммы – из SHA256SUMS.txt этого же выпуска.
WC = 'https://github.com/storytold/wordcraft/releases/download/v0.21.0/'
WORDCRAFT = {
    ('darwin', 'any'): ('wordcraft-cli-0.21.0-macos-universal.zip',
                        '10affbdc798ba17bd5d136422ac94d460fe006fa738412f2d0fcc76b387dcfd0'),
    ('linux', 'x86_64'): ('wordcraft-0.21.0-linux-x86_64.tar.gz',
                          'c2528a92a18eed37bd19439323cf86fb67d05088b5c9ef925a5105c2e9b5dde7'),
    ('linux', 'aarch64'): ('wordcraft-0.21.0-linux-aarch64.tar.gz',
                           'ccc5fe7b0b705c13dd7ab136f16a62689f58a7abbd85f3f98da9735488b3b0be'),
    ('win32', 'x86_64'): ('wordcraft-0.21.0-windows-x64-portable.zip',
                          '84a967c288c661a6ed08575501e33608cc975da788725a1a3fce170a714b66e0'),
    ('win32', 'aarch64'): ('wordcraft-0.21.0-windows-arm64-portable.zip',
                           'e1266bb4ba3bc5060a4b6549864ecbd7f756ee950c4ff51b5bc042d8daa26ff7'),
}
# Liberation: ширина букв та же, что у Times New Roman, Arial и Courier New, поэтому переносы совпадают с Word
FONTS = ('https://github.com/liberationfonts/liberation-fonts/files/7261482/liberation-fonts-ttf-2.1.5.tar.gz',
         '7191c669bf38899f73a2094ed00f7b800553364f90e2637010a69c0e268f25d0')


def say(*a):
    print(*a, file=sys.stderr, flush=True)      # stdout остаётся чистым для --json


def home():
    """Папка для скачанного: STP_HOME, кэш пользователя или временная, если остальные закрыты на запись."""
    base = os.environ.get('LOCALAPPDATA') if sys.platform == 'win32' else os.environ.get('XDG_CACHE_HOME')
    for d in (os.environ.get('STP_HOME'), os.path.join(base or os.path.expanduser('~/.cache'), 'stp-bsuir'),
              os.path.join(tempfile.gettempdir(), 'stp-bsuir-%s' % getattr(os, 'getuid', lambda: 'u')())):
        if not d:
            continue
        try:
            os.makedirs(d, exist_ok=True)
            with tempfile.TemporaryFile(dir=d):
                return os.path.abspath(d)
        except OSError:
            continue
    raise RuntimeError('Некуда записать файлы среды: задайте папку в переменной STP_HOME')


def site():
    return os.path.join(home(), 'py%d%d' % sys.version_info[:2])


def exe():
    return os.path.join(home(), 'bin', 'wordcraft-cli' + ('.exe' if sys.platform == 'win32' else ''))


def activate():
    """Подключить свои пакеты и включить UTF-8: консоль Windows иначе падает на «–» и «²»."""
    for s in (sys.stdout, sys.stderr):
        if hasattr(s, 'reconfigure'):
            s.reconfigure(encoding='utf-8', errors='replace')
    if site() not in sys.path:
        sys.path.append(site())


def missing():
    out = []
    for names, spec in PACKAGES.items():
        for n in names.split('|'):
            try:
                importlib.import_module(n)
                break
            except ImportError:
                pass
        else:
            out.append(spec)
    return out


def command(what):
    return f'"{sys.executable}" "{os.path.join(SCRIPTS, "run.py")}" {what}'


def require():
    """Понятная ошибка вместо ModuleNotFoundError."""
    activate()
    m = missing()
    if m:
        raise SystemExit(f'Не хватает пакетов: {", ".join(m)}. Выполни: {command("setup")}')


def pdflib():
    try:
        import pymupdf
        return pymupdf
    except ImportError:             # PyMuPDF до 1.24
        import fitz
        return fitz


def fetch(url, dest, sha=None):
    say('Скачиваю', url)
    err = ''
    if shutil.which('curl'):        # у curl системные сертификаты и прокси
        r = subprocess.run(['curl', '-fsSL', '--retry', '2', '-o', dest, url], capture_output=True, text=True)
        err = '' if r.returncode == 0 else r.stderr.strip() or f'curl: код {r.returncode}'
    if err or not os.path.isfile(dest):
        try:
            with urllib.request.urlopen(url, timeout=60) as r, open(dest, 'wb') as f:
                shutil.copyfileobj(r, f)
        except OSError as e:
            raise RuntimeError(f'Не скачалось {url}: {err or e}. Нужен доступ в интернет: '
                               'если агент работает в песочнице, попроси разрешить сеть') from e
    if sha:
        h = hashlib.sha256()
        with open(dest, 'rb') as f:
            for b in iter(lambda: f.read(1 << 20), b''):
                h.update(b)
        if h.hexdigest() != sha:
            os.remove(dest)
            raise RuntimeError(f'Контрольная сумма не совпала: {url}')


def unpack(archive, pick):
    """Достать из архива отдельные файлы: pick(имя) -> путь назначения или None."""
    n = 0

    def put(src, dst):
        os.makedirs(os.path.dirname(dst), exist_ok=True)
        with src, open(dst + '.part', 'wb') as f:
            shutil.copyfileobj(src, f)
        os.replace(dst + '.part', dst)
    if archive.endswith('.zip'):
        with zipfile.ZipFile(archive) as z:
            for i in z.infolist():
                d = pick(i.filename)
                if d:
                    put(z.open(i), d)
                    n += 1
    else:
        with tarfile.open(archive) as z:
            for i in z:
                d = pick(i.name) if i.isfile() else None
                if d:
                    put(z.extractfile(i), d)
                    n += 1
    if not n:
        raise RuntimeError(f'В архиве {os.path.basename(archive)} нет нужных файлов')


def install_packages():
    m = missing()
    if not m:
        return
    say('Ставлю пакеты Python:', ', '.join(m))
    os.makedirs(site(), exist_ok=True)
    # --target работает и там, где система запрещает pip install (PEP 668), и без venv
    args = ['install', '--quiet', '--disable-pip-version-check', '--upgrade', '--target', site()] + m
    has = subprocess.run([sys.executable, '-m', 'pip', '--version'], capture_output=True).returncode == 0
    if has:
        cmd = [sys.executable, '-m', 'pip']
    else:
        pip = os.path.join(home(), 'pip.pyz')
        fetch(PIP, pip)
        cmd = [sys.executable, pip]
    r = subprocess.run(cmd + args, capture_output=True, text=True)
    importlib.invalidate_caches()
    m = missing()
    if r.returncode or m:
        log = (r.stderr or r.stdout).strip()
        if re.search('NewConnectionError|ConnectTimeout|ProxyError|name resolution', log):
            log = 'нет доступа к pypi.org. Если агент работает в песочнице, попроси разрешить сеть'
        raise RuntimeError(f'Пакеты не установились ({", ".join(m)}): {log[-600:]}')


def install_wordcraft():
    cpu = {'amd64': 'x86_64', 'x86_64': 'x86_64', 'arm64': 'aarch64', 'aarch64': 'aarch64'}.get(platform.machine().lower())
    sysname = 'linux' if sys.platform.startswith('linux') else sys.platform
    got = WORDCRAFT.get((sysname, 'any')) or WORDCRAFT.get((sysname, cpu))
    if not got:
        raise RuntimeError(f'Для {sys.platform}/{platform.machine()} готового WordCraft нет: установите LibreOffice')
    say('Ставлю программу вёрстки WordCraft (120–175 МБ, один раз)')
    with tempfile.TemporaryDirectory() as t:
        a = os.path.join(t, got[0])
        fetch(WC + got[0], a, got[1])
        name = os.path.basename(exe())
        unpack(a, lambda n: exe() if n.rsplit('/', 1)[-1] == name and 'share/' not in n else None)
    os.chmod(exe(), 0o755)


def install_fonts():
    base = os.environ.get('XDG_DATA_HOME') or os.path.expanduser('~/.local/share')
    d = os.path.join(base, 'fonts', 'stp-bsuir')
    say('Ставлю шрифты Liberation (замена Times New Roman с той же шириной букв)')
    with tempfile.TemporaryDirectory() as t:
        a = os.path.join(t, 'fonts.tar.gz')
        fetch(FONTS[0], a, FONTS[1])
        unpack(a, lambda n: os.path.join(d, os.path.basename(n)) if re.search(r'\.ttf$|LICENSE$', n) else None)
    if shutil.which('fc-cache'):
        subprocess.run(['fc-cache', '-f', d], capture_output=True)


def setup(install=True):
    """Поставить недостающее и проверить пробной страницей. Вернуть (вид, путь) программы вёрстки."""
    activate()
    if install:
        install_packages()
    elif missing():
        raise RuntimeError('Не хватает пакетов: ' + ', '.join(missing()))
    import render
    tried = set()
    while True:
        try:
            return render.ready(fresh=True)
        except render.NotReady as e:
            if not install or os.environ.get('STP_RENDER') == 'none':
                raise
            try:
                if 'шрифт' in e.kinds and 'шрифт' not in tried and sys.platform.startswith('linux'):
                    tried.add('шрифт')
                    install_fonts()
                elif 'wordcraft' not in tried and not os.path.isfile(exe()):
                    tried.add('wordcraft')
                    install_wordcraft()
                else:
                    raise
            except RuntimeError as why:
                if 'формула' not in e.kinds:
                    raise
                say(f'ВНИМАНИЕ: работы с формулами собрать нельзя, остальные можно. {why}')
                return render.ready(math=False)


activate()
