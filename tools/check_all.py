# -*- coding: utf-8 -*-
"""Все проверки проекта одной командой (перед коммитом и в конце фазы).

python tools/check_all.py [--no-git]

1. Синтаксис calc/*.py и tools/*.py (py_compile).
2. calc/optics.py: пересчёт results.json; контрольные равенства results.json["checks"] выполнены.
3. calc/audit_p12.py: числа пунктов 1-2 базы автора = расчёт.
4. Документ свежий: чистовик, черновик и вариант «без ИИ» не старше самого нового из results.json, базы автора, рисунков и скриптов сборки (DEPS); рисунки пункта 3 -
   ровно FIGS (рисунок 10 и другие лишние файлы figNN.png - ошибка) и совпадают с построенными заново
   (calc/figures.py --check: правка figures.py или results.json без перестроения рисунков - ошибка).
5. calc/check_docx.py --require-render: нумерация, ссылки, числа пункта 3, пометки, дампы, рендер (нет свежего рендера -
   ошибка).
6. tools/ai_markers.py --strict: в варианте «без ИИ» нет сильных признаков ИИ-текста (docs/ai_markers.md).
7. Правило дефиса (CLAUDE.md): в своих скриптах и документах нет длинного и короткого тире (U+2014, U+2013).
8. (без --no-git) tools/sync_base.py --check: нет новых коммитов автора в origin/main.
Код возврата: 0 - всё в порядке, 1 - есть ошибки.
"""
import glob
import json
import os
import py_compile
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PY = sys.executable
ENV = dict(os.environ, PYTHONUTF8='1')
FINAL = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр.docx')
DRAFT = os.path.join(ROOT, 'output', 'КР_черновик_с_пометками.docx')
NOAI = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр_без_ИИ.docx')
OWN = ['calc/*.py', 'tools/*.py', 'docs/*.md', 'CLAUDE.md', 'AGENTS.md', '.claude/rules/*.md', 'ai-clone/**/*.md',
       'review/review_*.md', 'review/inputs/*.md', 'retrospectives/*.md']
DEPS = ['calc/results.json', 'source/КР_база_автора.docx', 'calc/build_docx.py', 'calc/omml.py', 'figures/*.png']
FIGS = ['fig07.png', 'fig08.png', 'fig09.png']           # рисунки пункта 3 (calc/figures.py)


def run(args):
    r = subprocess.run([PY, *args], cwd=ROOT, env=ENV, capture_output=True)
    return r.returncode, (r.stdout + r.stderr).decode('utf-8', 'replace').strip()


def main():
    errs = []

    def step(title, ok, detail=''):
        print(f'{"OK  " if ok else "FAIL"} {title}' + (f': {detail}' if detail else ''))
        if not ok:
            errs.append(title)

    # 1
    bad = []
    for p in glob.glob(os.path.join(ROOT, 'calc', '*.py')) + glob.glob(os.path.join(ROOT, 'tools', '*.py')):
        try:
            py_compile.compile(p, doraise=True)
        except py_compile.PyCompileError as e:
            bad.append(f'{os.path.relpath(p, ROOT)}: {e.msg.strip()}')
    step('синтаксис скриптов', not bad, '; '.join(bad))
    # 2
    code, out = run(['calc/optics.py'])
    checks = json.load(open(os.path.join(ROOT, 'calc', 'results.json'), encoding='utf-8')).get('checks', {})
    # checks - невязки контрольных равенств (два метода, det = 1, …): все меньше 1e-9
    failed = [k for k, v in checks.items() if not (isinstance(v, (int, float)) and abs(v) < 1e-9)]
    step('расчёт и контрольные равенства', code == 0 and bool(checks) and not failed,
         f'невязок {len(checks)}, все < 1e-9' if not failed else f'не выполнены: {failed}' +
         ('' if code == 0 else f'; {out[-300:]}'))
    # 3
    code, out = run(['calc/audit_p12.py'])
    step('числа пунктов 1-2 (база автора)', code == 0, out.splitlines()[-1] if out else '')
    # 4
    deps = [p for d in DEPS for p in glob.glob(os.path.join(ROOT, d))]
    newest = max(deps, key=os.path.getmtime)
    stale = [os.path.relpath(x, ROOT) for x in (FINAL, DRAFT, NOAI)
             if not os.path.exists(x) or os.path.getmtime(x) < os.path.getmtime(newest)]
    step('документ собран после последних изменений', not stale,
         f'устарели {stale} (новее: {os.path.relpath(newest, ROOT)}) - python calc/build_docx.py --all' if stale else '')
    figs = sorted(os.path.basename(p) for p in glob.glob(os.path.join(ROOT, 'figures', 'fig*.png')))
    code, out = run(['calc/figures.py', '--check'])     # рисунки построены текущими figures.py и results.json
    step('рисунки пункта 3', figs == FIGS and code == 0,
         (out.splitlines()[-1] if out else '') if figs == FIGS else f'есть {figs}, нужны {FIGS}')
    # 5
    code, out = run(['calc/check_docx.py', '--require-render'])
    step('документ: нумерация, ссылки, числа, пометки, рендер', code == 0, out.splitlines()[-1] if out else '')
    if code:
        print('\n'.join('     ' + l for l in out.splitlines() if 'ОШИБКА' in l))
    # 6
    code, out = run(['tools/ai_markers.py', '--strict', NOAI])
    step('вариант «без ИИ»: нет сильных признаков ИИ-текста', code == 0, out.splitlines()[-1] if out else '')
    # 7 - свои файлы; README (автор), ответы рецензентов, промпты прошлых кругов и дампы документа не проверяются
    own = [p for g in OWN for p in glob.glob(os.path.join(ROOT, g), recursive=True)]
    dash = []
    for p in own:
        s = open(p, encoding='utf-8', errors='replace').read()
        k = s.count('\N{EM DASH}') + s.count('\N{EN DASH}')
        if k:
            dash.append(f'{os.path.relpath(p, ROOT)} ({k})')
    step('правило дефиса: нет тире в своих файлах', not dash, ', '.join(dash))
    # 8
    if '--no-git' not in sys.argv:
        code, out = run(['tools/sync_base.py', '--check'])
        step('нет новых коммитов автора в origin/main', code == 0, out.splitlines()[-1] if out else '')
    print('итог:', 'ошибок нет' if not errs else f'ошибок {len(errs)}')
    return 1 if errs else 0


if __name__ == '__main__':
    sys.exit(main())
