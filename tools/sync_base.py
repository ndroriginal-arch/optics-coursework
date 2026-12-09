# -*- coding: utf-8 -*-
"""Синхронизация с GitHub и основа сборки - последняя версия курсовой от автора (решение пользователя 2026-12-09:
«файлы в гите (но не в локальной папке) периодически обновляются автором. работать надо с последней версией из гита»).

python tools/sync_base.py               fetch + fast-forward + source/КР_база_автора.docx + source/BASE.json
python tools/sync_base.py --check       только сообщить: есть ли новые коммиты, цела ли основа (код 3 - нужна синхронизация)
python tools/sync_base.py --rebase      то же, что без ключа, но при расхождении веток перенести свои коммиты (rebase)
python tools/sync_base.py --accept-base <коммит>  эта версия автора сделана поверх нашей сборки и сверена вручную -
                                                  продолжить (см. код 4; коммит - из сообщения кода 4)

Основа - курсовая из последнего коммита origin/main, сделанного автором. Свой коммит (сборка Claude) узнаётся по двум
признакам: подпись «Co-Authored-By: Claude … <noreply@anthropic.com>» (отдельная запись, имя начинается с «Claude») и
изменения в calc/, docs/, review/ или tools/ (автор их не ведёт). Оба признака
есть - коммит свой, нет ни одного - авторский; есть только один - неоднозначно, скрипт останавливается и показывает
коммит. Пункт 3 и заключение основы заменяет calc/build_docx.py.
Код возврата: 0 - готово; 2 - rebase не прошёл или после слияния остались конфликты (stash, неслитые файлы) - нужна
ручная интеграция; 3 - (--check) есть новые коммиты или основа не совпадает с коммитом автора; 4 - версия автора сделана
поверх нашей сборки: правки автора в пункте 3 и после него сборка не сохранит - сверить и запустить с --accept-base
<коммит> (основа и BASE.json до этого не меняются, --check тоже возвращает 3 или 4); принимается только сверенный
коммит: если после сверки автор выложил новую версию, скрипт снова остановится с кодом 4 и назовёт её;
5 - ветки разошлись (свои коммиты не отправлены, у автора новые): сказать пользователю, с его согласия - --rebase;
6 - неоднозначный коммит (см. выше).
"""
import io
import json
import os
import re
import subprocess
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = 'Никитин_Д.Р._КР_вариант10_испр.docx'
BASE = os.path.join(ROOT, 'source', 'КР_база_автора.docx')
META = os.path.join(ROOT, 'source', 'BASE.json')
INFRA = ('calc/', 'docs/', 'review/', 'tools/')
CLAUDE_SIGN = re.compile(r'^Claude\b[^<]*<noreply@anthropic\.com>$')


def git(*args, binary=False, check=True):
    r = subprocess.run(['git', '-c', 'core.quotepath=false', *args], cwd=ROOT, capture_output=True)
    if check and r.returncode != 0:
        raise SystemExit(f'git {" ".join(args)}: {r.stderr.decode("utf-8", "replace")}')
    return r.stdout if binary else r.stdout.decode('utf-8', 'replace').strip()


def author_commit():
    """Последний авторский коммит origin/main, изменивший курсовую; неоднозначный коммит - остановка (код 6)."""
    log = git('log', 'origin/main',
              '--format=%H%x09%an%x09%ad%x09%s%x09%(trailers:key=Co-Authored-By,valueonly,separator=;)', '--date=iso',
              '--', DOCX)
    for line in log.splitlines():
        h, name, date, subj, co = (line.split('\t') + [''])[:5]
        signed = any(CLAUDE_SIGN.match(e.strip()) for e in co.split(';'))
        infra = any(f.startswith(INFRA) for f in git('show', '--name-only', '--format=', h).splitlines())
        if signed and infra:
            continue                                  # своя сборка
        if signed != infra:
            print(f'неоднозначный коммит {h[:7]} {date} «{subj}»: подпись Claude - {"есть" if signed else "нет"}, '
                  f'изменения в {", ".join(INFRA)} - {"есть" if infra else "нет"}. Чей он - решить вручную.')
            raise SystemExit(6)
        return {'commit': h, 'author': name, 'date': date, 'subject': subj}
    raise SystemExit('нет коммитов автора с курсовой в origin/main')


def file_blob(path):
    return git('hash-object', '--', path)


def over_build(data):
    """Версия автора сделана поверх нашей сборки: в ней закладки _Toc9009…, их ставит calc/build_docx.py."""
    return b'_Toc9009' in zipfile.ZipFile(io.BytesIO(data)).read('word/document.xml')


def over_msg(commit):
    return (f'ВНИМАНИЕ: версия автора {commit[:12]} сделана поверх нашей сборки. Сверьте пункт 3, заключение и источники '
            f'этой версии (git show {commit[:12]}:{DOCX}) с calc/build_docx.py до пересборки: правки автора в них сборка '
            f'не сохранит. Основа и BASE.json не обновлены. После сверки - python tools/sync_base.py --accept-base '
            f'{commit[:12]}')


def accepted(argv, commit):
    """Коммит после --accept-base совпадает с выбранной версией автора (не короче 7 знаков); иначе - None или текст
    ошибки: принимается только та версия, которую сверили."""
    if '--accept-base' not in argv:
        return None
    k = argv.index('--accept-base')
    val = argv[k + 1] if k + 1 < len(argv) else ''
    if len(val) < 7 or not re.fullmatch(r'[0-9a-f]+', val) or not commit.startswith(val):
        return (f'--accept-base {val or "<без коммита>"}: сверена другая версия - последняя версия автора сейчас '
                f'{commit[:12]}')
    return True


def conflicts(stash_before):
    """Неслитые файлы и оставшийся после --autostash stash (его не удалось вернуть без конфликта)."""
    out = []
    unmerged = git('diff', '--name-only', '--diff-filter=U')
    if unmerged:
        out.append('неслитые файлы: ' + ', '.join(unmerged.splitlines()))
    if len(git('stash', 'list').splitlines()) > stash_before:
        out.append('локальные изменения остались в git stash (автовозврат не прошёл): git stash list')
    return out


def main():
    check = '--check' in sys.argv
    git('fetch', 'origin')
    behind = int(git('rev-list', '--count', 'HEAD..origin/main'))
    ahead = int(git('rev-list', '--count', 'origin/main..HEAD'))
    info = author_commit()
    old = json.load(open(META, encoding='utf-8')) if os.path.exists(META) else {}
    new_base = old.get('commit') != info['commit']
    want = git('rev-parse', f'{info["commit"]}:{DOCX}')
    base_ok = os.path.exists(BASE) and file_blob(BASE) == want
    print(f'origin/main: локально позади на {behind}, впереди на {ahead}; последняя версия автора - '
          f'{info["commit"][:7]} {info["date"]} «{info["subject"]}»' + (' (НОВАЯ)' if new_base else '') +
          ('' if base_ok else '; основа source/КР_база_автора.docx отсутствует или не совпадает с ней'))
    if check:
        if behind or new_base or not base_ok:
            return 3
        if over_build(open(BASE, 'rb').read()) and old.get('accepted_over_build') != info['commit']:
            print(over_msg(info['commit']))
            return 4
        return 0
    stash_before = len(git('stash', 'list').splitlines())
    if behind and ahead and '--rebase' not in sys.argv:
        print('ветки разошлись: свои коммиты не отправлены, у автора новые. Сказать пользователю; с его согласия - '
              'python tools/sync_base.py --rebase (свои коммиты переносятся поверх версии автора, его работа не '
              'перезаписывается).')
        return 5
    if behind and not ahead:
        print(git('merge', '--ff-only', '--autostash', 'origin/main'))
    elif behind and ahead:
        r = subprocess.run(['git', 'rebase', '--autostash', 'origin/main'], cwd=ROOT, capture_output=True)
        if r.returncode != 0:
            subprocess.run(['git', 'rebase', '--abort'], cwd=ROOT, capture_output=True)
            print('rebase на origin/main не прошёл (отменён):\n' + r.stderr.decode('utf-8', 'replace') +
                  '\nРазрешить вручную: git rebase origin/main; для собранного docx - пересобрать '
                  '(calc/build_docx.py --all) и git add; работу автора не перезаписывать.')
            return 2
        print(f'локальные коммиты ({ahead}) перенесены поверх origin/main')
    bad = conflicts(stash_before)
    if bad:
        print('после синхронизации: ' + '; '.join(bad) + '. Разрешить вручную, затем запустить снова.')
        return 2
    os.makedirs(os.path.dirname(BASE), exist_ok=True)
    data = git('show', f'{info["commit"]}:{DOCX}', binary=True)
    # автор правил поверх нашей сборки: сборка заменит пункт 3 и всё после него, правки автора там пропадут. Кандидат
    # проверяется до записи: пока сверки нет, основа и BASE.json старые, и --check не сообщит об успехе
    over = over_build(data)
    acc = accepted(sys.argv, info['commit'])
    if isinstance(acc, str):                          # ключ передан, а версия автора уже другая - до записи основы
        print(acc + '. Основа и BASE.json не обновлены: сверьте эту версию и запустите снова.')
        if over:
            print(over_msg(info['commit']))
        return 4
    if over and acc is not True and old.get('accepted_over_build') != info['commit']:
        print(over_msg(info['commit']))
        return 4
    if not base_ok:                                   # время файла - признак свежести сборки: без нужды не трогать
        with open(BASE, 'wb') as f:
            f.write(data)
    if over:
        info['accepted_over_build'] = info['commit']
    with open(META, 'w', encoding='utf-8') as f:
        json.dump(info, f, ensure_ascii=False, indent=1)
    print(f'основа сборки: {os.path.relpath(BASE, ROOT)} <- {info["commit"][:7]}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
