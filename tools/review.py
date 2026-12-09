# -*- coding: utf-8 -*-
"""Запуск рецензентов: Codex CLI (GPT-6.2 Astra) и Antigravity CLI (Gemini 4 Neon). Правила - .claude/rules/review.md.

python tools/review.py --who codex|agy|both --name <имя> [--effort xhigh|high] [--dry-run] [--force] [--images]

Codex:       промпт review/prompt_<имя>.md -> stdin; рабочая папка - корень проекта (Codex сам читает файлы, песочница
             read-only); ответ -> review/codex_<имя>.md, журнал -> review/codex_<имя>.log. К промпту дописывается
             CODEX_HINT: как читать UTF-8 из PowerShell 5.1 (без него Codex первым чтением получает кракозябры).
             Картинки (review/images_<имя>.txt -> -i) передаются только с ключом --images: наружу уходит текст для
             рецензентов (AGENTS.md, разд. 1, п. 2), передача изображений - отдельное разрешение пользователя.
Antigravity: промпт review/prompt_agy_<имя>.md (если есть, иначе review/prompt_<имя>.md, не длиннее 30 000 знаков; вся
             командная строка - не длиннее 32 000 знаков, предел CreateProcess) -> agy --mode plan -p; ответ ->
             review/agy_<имя>.md, журнал -> review/agy_<имя>.log. «Eligibility check failed» (регион) - до 3 попыток с
             паузой 60 с, без смены условий; затем статус как есть.
Ответ и журнал заменяются только удачной попыткой: ответ пишется во временный файл и проверяется; неудача оставляет
прежнюю пару «ответ и журнал» как есть и пишет журнал попытки в review/<кто>_<имя>.fail.log.
Первый круг - xhigh, подтверждения - high. Модель Codex - только gpt-6.2-astra. Ограничения сервисов не обходятся:
никаких --dangerously-* и agy-unlock-analog. Ответ уже есть - без --force не перезапускается.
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
CMDLINE_LIMIT = 32000                 # CreateProcess: 32 767 единиц UTF-16 на всю командную строку с нулём в конце
AGY_TRIES, AGY_PAUSE = 3, 60
REGION = 'Eligibility check failed'
# Журналы кругов p3_r1-noai_r2: чтение через Get-Content давало кракозябры - PowerShell 5.1 выводит текст в кодировке
# консоли, а сменить её ([Console]::OutputEncoding) в ограниченном режиме песочницы нельзя (all_r1_b:
# CannotCreateTypeConstrainedLanguage). Байты UTF-8 доходят без искажений, если их выводит внешняя программа.
CODEX_HINT = ('\n\nТехническое: файлы проекта - в UTF-8, а вывод PowerShell 5.1 - не в UTF-8 (сменить кодировку вывода в '
              'песочнице нельзя). Читай файлы внешней программой, которая выводит байты как есть: '
              '`cmd /c type <файл>`, `git show HEAD:<путь>` (файл в git без изменений) или '
              '`python -X utf8 -c "import sys; sys.stdout.write(open(r\'<файл>\', encoding=\'utf-8\').read())"`; '
              'не через Get-Content.\n')


def rel(p):
    return os.path.relpath(p, ROOT)


def codex_cmd(name, effort, out, images=False):
    exe = shutil.which('codex') or 'codex'
    cmd = [exe, 'exec', '-m', CODEX_MODEL, '-c', f'model_reasoning_effort={effort}', '--sandbox', 'read-only',
           '--skip-git-repo-check', '-o', out, '-']
    lst = os.path.join(REVIEW, f'images_{name}.txt')
    if os.path.exists(lst) and images:
        for line in open(lst, encoding='utf-8'):
            p = line.strip()
            if p and not p.startswith('#'):
                p = os.path.join(ROOT, p)
                if not os.path.exists(p):
                    raise SystemExit(f'нет картинки для Codex: {rel(p)}')
                cmd += ['-i', p]
    return cmd


def settle(who, name, ok, answer_tmp, log_tmp):
    """Удачная попытка - её ответ и журнал становятся итоговой парой; неудачная - прежняя пара не трогается, журнал
    попытки -> <кто>_<имя>.fail.log, временный ответ удаляется. Возвращает путь журнала."""
    out, log = os.path.join(REVIEW, f'{who}_{name}.md'), os.path.join(REVIEW, f'{who}_{name}.log')
    if ok:
        # пара заменяется целиком: не удалась вторая замена - ответ возвращается к прежнему; не удался и возврат -
        # копия прежнего ответа и журнал попытки остаются, пути - в сообщении
        bak = out + f'.{os.getpid()}.bak'
        had = os.path.exists(out)
        if had:
            shutil.copy2(out, bak)
        try:
            os.replace(answer_tmp, out)
        except OSError:
            if had:
                os.remove(bak)
            raise
        try:
            os.replace(log_tmp, log)
        except OSError as e:
            try:
                if had:
                    os.replace(bak, out)
                else:
                    os.remove(out)
            except OSError as e2:
                raise SystemExit(f'журнал {rel(log)} не заменён ({e}), прежний ответ не возвращён ({e2}): новый ответ - '
                                 f'{rel(out)}, прежний - {rel(bak) if had else "не было"}, журнал попытки - '
                                 f'{rel(log_tmp)}')
            raise
        if had:
            os.remove(bak)
        return log
    fail = os.path.join(REVIEW, f'{who}_{name}.fail.log')
    os.replace(log_tmp, fail)
    if os.path.exists(answer_tmp):
        os.remove(answer_tmp)
    return fail


def run_codex(name, effort, dry, status, images=False):
    prompt = os.path.join(REVIEW, f'prompt_{name}.md')
    out = os.path.join(REVIEW, f'codex_{name}.md')
    tmp, log_tmp = out + f'.{os.getpid()}.tmp', os.path.join(REVIEW, f'codex_{name}.log.{os.getpid()}.tmp')
    cmd = codex_cmd(name, effort, tmp, images)
    if dry:
        print('Codex:', ' '.join(rel(c) if os.path.isabs(c) and c.startswith(ROOT) else c for c in cmd), '<', rel(prompt))
        return
    t0 = time.time()
    text = open(prompt, encoding='utf-8').read() + CODEX_HINT
    if os.path.exists(tmp):
        os.remove(tmp)
    code = None
    with open(log_tmp, 'wb') as flog:
        try:
            code = subprocess.run(cmd, cwd=ROOT, input=text.encode('utf-8'), stdout=flog,
                                  stderr=subprocess.STDOUT).returncode
        except OSError as e:                         # запуск не удался: причина - в журнал неудачной попытки
            flog.write(f'--- сбой запуска: {e!r}\n'.encode('utf-8'))
    ok = code == 0 and os.path.exists(tmp) and os.path.getsize(tmp) > 0
    log = settle('codex', name, ok, tmp, log_tmp)
    status['codex'] = (f'ответ {rel(out)}' if ok else f'НЕТ ОТВЕТА (код {code}), журнал {rel(log)}') + \
        f', {time.time() - t0:.0f} с'


def agy_cmd(name, effort):
    """Команда Antigravity и путь промпта; длина промпта и всей командной строки проверяется здесь."""
    prompt = os.path.join(REVIEW, f'prompt_agy_{name}.md')
    if not os.path.exists(prompt):
        prompt = os.path.join(REVIEW, f'prompt_{name}.md')
    if not os.path.exists(prompt):
        raise SystemExit(f'нет промпта Antigravity: {rel(prompt)}')
    text = open(prompt, encoding='utf-8').read()
    if len(text) > AGY_LIMIT:
        raise SystemExit(f'промпт Antigravity {rel(prompt)}: {len(text)} знаков > {AGY_LIMIT}')
    exe = shutil.which('agy') or 'agy'
    if exe.lower().endswith(('.cmd', '.bat')):
        raise SystemExit(f'agy запускается через {exe}: предел cmd.exe - 8191 знак, промпт не поместится')
    cmd = [exe, '--model', AGY_MODEL.format(effort=effort), '--mode', 'plan', '--print-timeout', '0', '-p', text]
    n = len(subprocess.list2cmdline(cmd).encode('utf-16-le')) // 2 + 1        # единицы UTF-16 и нуль в конце
    if n > CMDLINE_LIMIT:
        raise SystemExit(f'командная строка Antigravity {n} знаков > {CMDLINE_LIMIT} (с экранированием кавычек)')
    return cmd, prompt, text


def run_agy(name, effort, dry, status):
    cmd, prompt, text = agy_cmd(name, effort)
    out = os.path.join(REVIEW, f'agy_{name}.md')
    tmp, log_tmp = out + f'.{os.getpid()}.tmp', os.path.join(REVIEW, f'agy_{name}.log.{os.getpid()}.tmp')
    if dry:
        print('Antigravity:', ' '.join(cmd[:-1]), f'<текст {rel(prompt)}, {len(text)} знаков>')
        return
    t0 = time.time()
    ok = False
    with open(log_tmp, 'w', encoding='utf-8') as flog:
        for k in range(1, AGY_TRIES + 1):
            try:
                r = subprocess.run(cmd, cwd=ROOT, capture_output=True)
            except OSError as e:                     # запуск не удался: причина - в журнал неудачной попытки
                flog.write(f'--- попытка {k}: сбой запуска {e!r}\n')
                so, se, r = '', repr(e), subprocess.CompletedProcess(cmd, None)
                break
            so = r.stdout.decode('utf-8', 'replace')
            se = r.stderr.decode('utf-8', 'replace')
            flog.write(f'--- попытка {k}: код {r.returncode}\n--- stderr\n{se}\n--- stdout\n{so}\n')
            flog.flush()
            region = REGION in so or REGION in se
            if r.returncode == 0 and so.strip() and not region:
                open(tmp, 'w', encoding='utf-8').write(so)
                ok = True
                break
            if not region or k == AGY_TRIES:
                break
            time.sleep(AGY_PAUSE)
    log = settle('agy', name, ok, tmp, log_tmp)
    if ok:
        status['agy'] = f'ответ {rel(out)} (попытка {k}), {time.time() - t0:.0f} с'
        return
    first = next((l for l in (se + '\n' + so).splitlines() if l.strip()), '')
    status['agy'] = f'НЕТ ОТВЕТА (код {r.returncode}, попыток {k}): «{first[:300]}», журнал {rel(log)}'


def check_inputs(who, name, images):
    """Проверить промпты и картинки до запуска потоков: ошибка в потоке пропала бы молча."""
    if 'codex' in who:
        p = os.path.join(REVIEW, f'prompt_{name}.md')
        if not os.path.exists(p):
            raise SystemExit(f'нет промпта Codex: {rel(p)}')
        codex_cmd(name, 'high', os.devnull, images)
        lst = os.path.join(REVIEW, f'images_{name}.txt')
        if os.path.exists(lst) and not images:
            print(f'Codex: {rel(lst)} есть, но картинки не передаются (нужен ключ --images и разрешение пользователя)')
    if 'agy' in who:
        agy_cmd(name, 'high')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--who', choices=('codex', 'agy', 'both'), required=True)
    ap.add_argument('--name', required=True)
    ap.add_argument('--effort', choices=('xhigh', 'high'), default='xhigh')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--force', action='store_true')
    ap.add_argument('--images', action='store_true', help='передать Codex картинки (с разрешения пользователя)')
    a = ap.parse_args()
    who = ('codex', 'agy') if a.who == 'both' else (a.who,)
    check_inputs(who, a.name, a.images)
    for wname in who:
        out = os.path.join(REVIEW, f'{wname}_{a.name}.md')
        if os.path.exists(out) and not a.force and not a.dry_run:
            raise SystemExit(f'ответ уже есть: {rel(out)} (перезапуск - --force)')
    status, threads = {}, []
    for wname in who:
        fn, args = ((run_codex, (a.name, a.effort, a.dry_run, status, a.images)) if wname == 'codex' else
                    (run_agy, (a.name, a.effort, a.dry_run, status)))
        th = threading.Thread(target=fn, args=args)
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
