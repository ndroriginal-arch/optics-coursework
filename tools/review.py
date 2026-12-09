# -*- coding: utf-8 -*-
"""Запуск рецензентов: Codex CLI (GPT-6.2 Astra) и Antigravity CLI (Gemini 4 Neon). Правила - .claude/rules/review.md.

python tools/review.py --who codex|agy|both --name <имя> [--effort xhigh|high] [--dry-run] [--force]

Codex:       промпт review/prompt_<имя>.md -> stdin; рабочая папка - корень проекта (Codex сам читает файлы, песочница
             read-only); картинки - review/images_<имя>.txt (по пути в строке, если файл есть) -> -i;
             ответ -> review/codex_<имя>.md, журнал -> review/codex_<имя>.log. К промпту дописывается CODEX_HINT:
             как читать UTF-8 в PowerShell 5.1 (без него Codex первым чтением получает кракозябры и тратит команды).
Antigravity: промпт review/prompt_agy_<имя>.md (если есть, иначе review/prompt_<имя>.md, не длиннее 30 000 знаков - предел
             командной строки Windows) -> agy --mode plan -p; ответ -> review/agy_<имя>.md, журнал -> review/agy_<имя>.log.
             «Eligibility check failed» (регион) - до 3 попыток с паузой 60 с, без смены условий; затем статус как есть.
Первый круг - xhigh, подтверждения - high. Модель Codex - только gpt-6.2-astra. Ограничения сервисов не обходятся:
никаких --dangerously-* и agy-unlock-analog. Ответ уже есть - без --force не перезаписывается.
Код возврата: 0 - все запрошенные ответы получены; 1 - хотя бы один рецензент без ответа (статус - в журнале).
"""
import argparse
import os
import shutil
import subprocess
import sys
import threading
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REVIEW = os.path.join(ROOT, 'review')
CODEX_MODEL = 'gpt-6.2-astra'
AGY_MODEL = 'gemini-4-neon-{effort}'
AGY_LIMIT = 30000
AGY_TRIES, AGY_PAUSE = 3, 60
REGION = 'Eligibility check failed'
# Журналы кругов p3_r1-noai_r2: первое чтение файла через Get-Content давало кракозябры (вывод консоли не в UTF-8),
# Codex повторял чтение с другой кодировкой. Подсказка экономит эти повторы.
CODEX_HINT = ('\n\nТехническое: файлы проекта - в UTF-8. В PowerShell 5.1 перед чтением выполни '
              '`[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)` и читай '
              '`Get-Content -Raw -Encoding utf8 <файл>`; можно `python -X utf8`.\n')


def rel(p):
    return os.path.relpath(p, ROOT)


def codex_cmd(name, effort):
    exe = shutil.which('codex') or 'codex'
    cmd = [exe, 'exec', '-m', CODEX_MODEL, '-c', f'model_reasoning_effort={effort}', '--sandbox', 'read-only',
           '--skip-git-repo-check', '-o', os.path.join(REVIEW, f'codex_{name}.md'), '-']
    lst = os.path.join(REVIEW, f'images_{name}.txt')
    if os.path.exists(lst):
        for line in open(lst, encoding='utf-8'):
            p = line.strip()
            if p and not p.startswith('#'):
                p = os.path.join(ROOT, p)
                if not os.path.exists(p):
                    raise SystemExit(f'нет картинки для Codex: {rel(p)}')
                cmd += ['-i', p]
    return cmd


def run_codex(name, effort, dry, status):
    prompt = os.path.join(REVIEW, f'prompt_{name}.md')
    out, log = os.path.join(REVIEW, f'codex_{name}.md'), os.path.join(REVIEW, f'codex_{name}.log')
    cmd = codex_cmd(name, effort)
    if dry:
        print('Codex:', ' '.join(rel(c) if os.path.isabs(c) and c.startswith(ROOT) else c for c in cmd), '<', rel(prompt))
        return
    t0 = time.time()
    text = open(prompt, encoding='utf-8').read() + CODEX_HINT
    with open(log, 'wb') as flog:
        r = subprocess.run(cmd, cwd=ROOT, input=text.encode('utf-8'), stdout=flog, stderr=subprocess.STDOUT)
    ok = r.returncode == 0 and os.path.exists(out) and os.path.getsize(out) > 0
    status['codex'] = (f'ответ {rel(out)}' if ok else f'НЕТ ОТВЕТА (код {r.returncode}), журнал {rel(log)}') + \
        f', {time.time() - t0:.0f} с'


def run_agy(name, effort, dry, status):
    prompt = os.path.join(REVIEW, f'prompt_agy_{name}.md')
    if not os.path.exists(prompt):
        prompt = os.path.join(REVIEW, f'prompt_{name}.md')
    text = open(prompt, encoding='utf-8').read()
    if len(text) > AGY_LIMIT:
        raise SystemExit(f'промпт Antigravity {rel(prompt)}: {len(text)} знаков > {AGY_LIMIT}')
    out, log = os.path.join(REVIEW, f'agy_{name}.md'), os.path.join(REVIEW, f'agy_{name}.log')
    exe = shutil.which('agy') or 'agy'
    cmd = [exe, '--model', AGY_MODEL.format(effort=effort), '--mode', 'plan', '--print-timeout', '0', '-p', text]
    if dry:
        print('Antigravity:', ' '.join(cmd[:-1]), f'<текст {rel(prompt)}, {len(text)} знаков>')
        return
    t0 = time.time()
    with open(log, 'w', encoding='utf-8') as flog:
        for k in range(1, AGY_TRIES + 1):
            r = subprocess.run(cmd, cwd=ROOT, capture_output=True)
            so = r.stdout.decode('utf-8', 'replace')
            se = r.stderr.decode('utf-8', 'replace')
            flog.write(f'--- попытка {k}: код {r.returncode}\n--- stderr\n{se}\n--- stdout\n{so}\n')
            flog.flush()
            region = REGION in so or REGION in se
            if r.returncode == 0 and so.strip() and not region:
                open(out, 'w', encoding='utf-8').write(so)
                status['agy'] = f'ответ {rel(out)} (попытка {k}), {time.time() - t0:.0f} с'
                return
            if not region or k == AGY_TRIES:
                break
            time.sleep(AGY_PAUSE)
    first = next((l for l in (se + '\n' + so).splitlines() if l.strip()), '')
    status['agy'] = f'НЕТ ОТВЕТА (код {r.returncode}, попыток {k}): «{first[:300]}», журнал {rel(log)}'


def check_inputs(who, name):
    """Проверить промпты и картинки до запуска потоков: ошибка в потоке пропала бы молча."""
    if 'codex' in who:
        p = os.path.join(REVIEW, f'prompt_{name}.md')
        if not os.path.exists(p):
            raise SystemExit(f'нет промпта Codex: {rel(p)}')
        codex_cmd(name, 'high')
    if 'agy' in who:
        p = os.path.join(REVIEW, f'prompt_agy_{name}.md')
        p = p if os.path.exists(p) else os.path.join(REVIEW, f'prompt_{name}.md')
        if not os.path.exists(p):
            raise SystemExit(f'нет промпта Antigravity: {rel(p)}')
        n = len(open(p, encoding='utf-8').read())
        if n > AGY_LIMIT:
            raise SystemExit(f'промпт Antigravity {rel(p)}: {n} знаков > {AGY_LIMIT}')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--who', choices=('codex', 'agy', 'both'), required=True)
    ap.add_argument('--name', required=True)
    ap.add_argument('--effort', choices=('xhigh', 'high'), default='xhigh')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--force', action='store_true')
    a = ap.parse_args()
    who = ('codex', 'agy') if a.who == 'both' else (a.who,)
    check_inputs(who, a.name)
    for wname in who:
        out = os.path.join(REVIEW, f'{wname}_{a.name}.md')
        if os.path.exists(out) and not a.force and not a.dry_run:
            raise SystemExit(f'ответ уже есть: {rel(out)} (перезапуск - --force)')
    status, threads = {}, []
    for wname in who:
        fn = run_codex if wname == 'codex' else run_agy
        th = threading.Thread(target=fn, args=(a.name, a.effort, a.dry_run, status))
        th.start()
        threads.append(th)
    for th in threads:
        th.join()
    if a.dry_run:
        return 0
    for wname in who:
        print(f'{wname}: {status.get(wname, "НЕТ СТАТУСА (сбой запуска, см. вывод выше)")}')
    return 0 if all(not status.get(x, 'НЕТ').startswith('НЕТ') for x in who) else 1


if __name__ == '__main__':
    sys.exit(main())
