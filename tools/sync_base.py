# -*- coding: utf-8 -*-
"""Синхронизация с GitHub и основа сборки - последняя версия курсовой от автора (решение пользователя 2026-12-09:
«файлы в гите (но не в локальной папке) периодически обновляются автором. работать надо с последней версией из гита»).

python tools/sync_base.py            fetch + fast-forward + source/КР_база_автора.docx + source/BASE.json
python tools/sync_base.py --check    только сообщить, есть ли новые коммиты автора (код 3 - есть, 0 - нет)

Основа - курсовая из последнего коммита origin/main, автор которого не равен git user.email этой машины (наши коммиты
собирают документ сами и основой быть не могут). Пункт 3 и заключение основы заменяет calc/build_docx.py.
Код возврата: 0 - готово (при расхождении веток локальные коммиты переносятся rebase поверх origin/main);
2 - rebase не прошёл, нужна ручная интеграция; 3 - (--check) есть новые коммиты.
"""
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCX = 'Никитин_Д.Р._КР_вариант10_испр.docx'
BASE = os.path.join(ROOT, 'source', 'КР_база_автора.docx')
META = os.path.join(ROOT, 'source', 'BASE.json')


def git(*args, binary=False, check=True):
    r = subprocess.run(['git', '-c', 'core.quotepath=false', *args], cwd=ROOT, capture_output=True)
    if check and r.returncode != 0:
        raise SystemExit(f'git {" ".join(args)}: {r.stderr.decode("utf-8", "replace")}')
    return r.stdout if binary else r.stdout.decode('utf-8', 'replace').strip()


def author_commit():
    me = git('config', 'user.email')
    for line in git('log', 'origin/main', '--format=%H\t%ae\t%an\t%ad\t%s', '--date=iso', '--', DOCX).splitlines():
        h, email, name, date, subj = line.split('\t', 4)
        if email.lower() != me.lower():
            return {'commit': h, 'email': email, 'author': name, 'date': date, 'subject': subj}
    raise SystemExit('нет коммитов автора с курсовой в origin/main')


def main():
    check = '--check' in sys.argv
    git('fetch', 'origin')
    behind = int(git('rev-list', '--count', 'HEAD..origin/main'))
    ahead = int(git('rev-list', '--count', 'origin/main..HEAD'))
    info = author_commit()
    old = json.load(open(META, encoding='utf-8')) if os.path.exists(META) else {}
    new_base = old.get('commit') != info['commit']
    print(f'origin/main: локально позади на {behind}, впереди на {ahead}; последняя версия автора - '
          f'{info["commit"][:7]} {info["date"]} «{info["subject"]}»' + (' (НОВАЯ)' if new_base else ''))
    if check:
        return 3 if (behind or new_base) else 0
    # локальные изменения (собранный документ) прячутся в stash и возвращаются; при конфликте stash остаётся в списке
    # (git stash list) - документ всё равно пересобирается из новой базы
    if behind and not ahead:
        print(git('merge', '--ff-only', '--autostash', 'origin/main'))
    elif behind and ahead:
        r = subprocess.run(['git', 'rebase', '--autostash', 'origin/main'], cwd=ROOT, capture_output=True)
        if r.returncode != 0:
            subprocess.run(['git', 'rebase', '--abort'], cwd=ROOT, capture_output=True)
            print('ветки разошлись, rebase на origin/main не прошёл (отменён):\n' +
                  r.stderr.decode('utf-8', 'replace') + '\nРазрешить вручную: git rebase origin/main; для собранного '
                  'docx - пересобрать (calc/build_docx.py --all) и git add; работу автора не перезаписывать.')
            return 2
        print(f'локальные коммиты ({ahead}) перенесены поверх origin/main')
    os.makedirs(os.path.dirname(BASE), exist_ok=True)
    data = git('show', f'{info["commit"]}:{DOCX}', binary=True)
    if not os.path.exists(BASE) or open(BASE, 'rb').read() != data:   # время файла - признак свежести сборки
        with open(BASE, 'wb') as f:
            f.write(data)
    with open(META, 'w', encoding='utf-8') as f:
        json.dump({k: v for k, v in info.items() if k != 'email'}, f, ensure_ascii=False, indent=1)  # без почты
    print(f'основа сборки: {os.path.relpath(BASE, ROOT)} <- {info["commit"][:7]}')
    # автор правил поверх нашей сборки (в базе - закладки _Toc9009…, их ставит calc/build_docx.py): сборка заменит пункт 3
    # и всё после него, и правки автора там пропадут - сверить вручную
    import zipfile
    if b'_Toc9009' in zipfile.ZipFile(BASE).read('word/document.xml'):
        print('ВНИМАНИЕ: версия автора сделана поверх нашей сборки. Сверьте пункт 3, заключение и источники базы с '
              'calc/build_docx.py до пересборки: правки автора в них сборка не сохранит.')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
