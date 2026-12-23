"""Одна команда на всё: среда, сборка, проверка и картинки страниц. Запускать из любой папки.

python3 run.py setup [--check]        поставить недостающее и проверить вёрстку (--check – только проверить)
python3 run.py build работа.py [...]  выполнить скрипт с вызовами stp.Work, проверить docx, сделать картинки страниц
python3 run.py check работа.docx      нарушения с пунктами СТП (параметры как у check.py)
python3 run.py view работа.docx [--pages 3-5] [--dpi 110]   картинки страниц в папку работа_pages
python3 run.py demo [куда.docx]       образец диплома со всеми элементами

Код возврата 0 – работа собрана и нарушений нет. Любой другой – сдавать рано, причина в выводе.
"""
import os
import re
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import stpenv  # noqa: E402


def setup(install=True):
    try:
        k, p = stpenv.setup(install)
    except (RuntimeError, OSError) as e:
        stpenv.say('СРЕДА НЕ ГОТОВА:', e)
        stpenv.say('Не делай docx другим способом. Устрани причину или спроси пользователя, можно ли сдать черновик '
              'без номеров страниц и переносов таблиц: save(…, draft=True).')
        return 3
    stpenv.say(f'Среда готова: {k} ({p}), вёрстка проверена пробной страницей')
    return 0


def view(docx, pages=None, dpi=80):
    import preview
    d = os.path.splitext(docx)[0] + '_pages'
    os.makedirs(d, exist_ok=True)
    for x in os.listdir(d):
        if re.fullmatch(r'sheet-\d+\.png', x):
            os.remove(os.path.join(d, x))
    return preview.sheets(docx, d, pages, dpi)


def finish(docx):
    """Проверка и картинки готового файла. Вернуть число ошибок."""
    import check
    print(f'\n=== Проверка {docx}')
    n = check.run(docx)
    fs = view(docx)
    print(f'=== Страницы ({len(fs)} карт.): открой и посмотри каждую, потом удали папку')
    for f in fs:
        print('   ', f)
    return n


def build(script, args):
    if not os.path.isfile(script):
        print('Нет файла', os.path.abspath(script))
        return 2
    if os.environ.get('STP_RENDER') != 'none':
        c = setup()
        if c:
            return c
    stpenv.require()
    import runpy

    import check  # noqa: F401 – свои модули загружаем раньше одноимённых файлов из папки скрипта
    import preview  # noqa: F401
    import stp
    sys.path.insert(1, os.path.dirname(os.path.abspath(script)))
    sys.argv = [script] + args
    try:
        runpy.run_path(script, run_name='__main__')
    except SystemExit as e:
        if e.code not in (None, 0):
            print('Скрипт остановлен:', e.code)
            return 1
    except Exception:  # noqa: BLE001 – показываем ошибку скрипта целиком
        traceback.print_exc()
        print('\nРАБОТА НЕ СОБРАНА: исправь скрипт по сообщению выше и запусти снова.')
        return 1
    if not stp.SAVED:
        print('РАБОТА НЕ СОБРАНА: в скрипте нет вызова save().')
        return 1
    drafts = [p for p, draft in stp.SAVED.items() if draft]
    if drafts:
        print('ЧЕРНОВИК, сдавать нельзя: номера страниц и переносы таблиц не проставлены:', ', '.join(drafts))
        return 4
    n = sum([finish(p) for p in stp.SAVED])
    print('\nИТОГ:', f'ошибок {n}: исправь скрипт и собери снова' if n else 'собрано, ошибок нет')
    return 1 if n else 0


def main(a):
    if not a or a[0] in ('-h', '--help') or a[0] not in ('setup', 'build', 'check', 'view', 'demo'):
        print(__doc__)
        return 0 if a and a[0] in ('-h', '--help') else 2
    cmd, a = a[0], a[1:]
    if cmd == 'setup':
        return setup('--check' not in a)
    if cmd == 'demo':
        return build(os.path.join(stpenv.SCRIPTS, '..', 'assets', 'example', 'full.py'), a)
    if cmd == 'build' and a:
        return build(a[0], a[1:])
    if not a:
        print(__doc__)
        return 2
    c = 0 if '--no-pdf' in a or '--pdf' in a else setup()
    stpenv.require()
    if cmd == 'check':
        import check
        return check.main(a) or c
    if c:
        return c
    import argparse
    p = argparse.ArgumentParser(prog='run.py view')
    p.add_argument('docx')
    p.add_argument('--pages')
    p.add_argument('--dpi', type=int, default=80)
    x = p.parse_args(a)
    for f in view(x.docx, x.pages, x.dpi):
        print(f)
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv[1:]))
