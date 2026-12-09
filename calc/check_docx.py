# -*- coding: utf-8 -*-
"""Проверка собранной курсовой (правила - .claude/rules/docx.md).

python calc/check_docx.py [чистовик.docx] [--draft черновик.docx]
Проверяет: сквозную нумерацию рисунков, таблиц, формул (без пропусков и повторов); ссылки в тексте на каждый рисунок и
таблицу; ключевые числа пункта 3 = calc/results.json; нет пометок «[уч.» в чистовике (и они есть в черновике); нет
десятичной точки в числах; в PDF-рендере нет «¿» (ошибка формулы); содержание - строки на все заголовки.
Код возврата: 0 - ошибок нет, 1 - есть ошибки.
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dump_docx import dump  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр.docx')
DRAFT = os.path.join(ROOT, 'output', 'КР_черновик_с_пометками.docx')
RES = json.load(open(os.path.join(ROOT, 'calc', 'results.json'), encoding='utf-8'))


def c(x, n):
    return f'{x:.{n}f}'.replace('.', ',').replace('-', '')


def check(path, draft):
    errs, warns = [], []
    lines = dump(path)
    text = '\n'.join(lines)
    caps_fig = [int(m) for m in re.findall(r'^<FigCaption> Рисунок (\d+) —', text, re.M)]
    caps_tab = [int(m) for m in re.findall(r'^<TabCaption> Таблица (\d+) —', text, re.M)]
    eqs = [int(m) for m in re.findall(r'\((\d+)\)\s*$', '\n'.join(l for l in lines if l.startswith('    ФОРМУЛА:')),
                                      re.M)]
    for name, seq in (('рисунков', caps_fig), ('таблиц', caps_tab), ('формул', eqs)):
        if seq != list(range(1, len(seq) + 1)):
            errs.append(f'нумерация {name} не сквозная: {seq}')
    body = '\n'.join(l for l in lines if not l.startswith(('<FigCaption>', '<TabCaption>', '<10>', '<20>')))
    i3 = next(i for i, l in enumerate(lines) if l.startswith('<1> 3 '))
    pos = {}
    for i, l in enumerate(lines):
        m = re.match(r'^<(Fig|Tab)Caption> (?:Рисунок|Таблица) (\d+) —', l)
        if m:
            pos[(m.group(1), int(m.group(2)))] = i
    for kind, word, seq in (('Fig', 'рисун', caps_fig), ('Tab', 'таблиц', caps_tab)):
        for n in seq:
            if not re.search(rf'{word}\w*\s+{n}\b', body, re.I):
                msg = f'нет ссылки в тексте на {"рисунок" if kind == "Fig" else "таблицу"} {n}'
                (errs if pos[(kind, n)] > i3 else warns).append(msg + ('' if pos[(kind, n)] > i3 else
                                                                      ' (пункты 1–2 автора — в аудит)'))
    # пункт 3: ключевые числа
    s3 = '\n'.join(lines[i3:])
    p3 = RES['p3']
    keys = {
        '(α1max)1': c(p3['diaphragms'][0]['alpha_max'], 6), '(α1max)2': c(p3['diaphragms'][1]['alpha_max'], 6),
        '(α1max)3': c(p3['diaphragms'][2]['alpha_max'], 6), "S'P'": c(p3['exit']['S_P_prime'], 3),
        'βор2': c(p3['exit']['beta_op2'], 6), "D'": c(p3['exit']['D_prime'], 3),
        'H3': c(p3['second_ray']['ray']['rows'][-1]['h'], 6), "β'3": c(p3['second_ray']['ray']['rows'][-1]['a'], 6),
        'σA': c(p3['angles']['sigma_A_deg'], 3), "σ'A": c(p3['angles']['sigma_A_prime_deg'], 3),
        "tgσ'A": c(p3['angles']['tg_sigma_A_prime'], 6), "y'": c(RES['p2']['y_prime'], 3),
        'L3_21': c(p3['diaphragms'][2]['L'][1][0], 6), 'L3_22': c(p3['diaphragms'][2]['L'][1][1], 6),
    }
    for k, v in keys.items():
        if v not in s3:
            errs.append(f'в пункте 3 нет числа {k} = {v}')
    # пометки
    nmarks = s3.count('[уч.')
    if draft and nmarks == 0:
        errs.append('в черновике нет пометок [уч. …]')
    if not draft and '[уч.' in text:
        errs.append('в чистовике остались пометки [уч. …]')
    # правки аудита пунктов 1-2 (build_docx.AUDIT_FIXES): в черновике у каждой пометка «[аудит Аn]», в чистовике - ни одной
    import build_docx
    naudit = text.count('[аудит ')
    if draft and naudit != len(build_docx.AUDIT_FIXES):
        errs.append(f'в черновике пометок [аудит …] {naudit}, правок аудита {len(build_docx.AUDIT_FIXES)}')
    if not draft and naudit:
        errs.append('в чистовике остались пометки [аудит …]')
    for kind, fid, old, new in build_docx.AUDIT_FIXES:
        if kind == 'replace' and new not in text.replace(f' [аудит {fid}]', ''):
            errs.append(f'правка аудита {fid} не видна в документе: «{new[:60]}»')
    # десятичная точка в числах пункта 3 (номера формул и разделов учебника вида 2.12, 5.1 допускаются)
    for m in re.finditer(r'\d\.\d{3,}', s3):
        errs.append(f'десятичная точка: …{s3[max(0, m.start() - 20):m.end() + 10]}…')
    # содержание
    heads = re.findall(r'^<[12]> (.+)$', s3, re.M)
    toc = re.findall(r'^<(?:10|20)> (.+?)\t', text, re.M)
    for h in heads:
        if h not in toc:
            errs.append(f'нет строки содержания: {h}')
    # рендер
    pdf = os.path.join(ROOT, 'output', 'render', os.path.splitext(os.path.basename(path))[0] + '.pdf')
    if os.path.exists(pdf):
        import pymupdf
        doc = pymupdf.open(pdf)
        bad = [i + 1 for i, pg in enumerate(doc) if '¿' in pg.get_text()]
        if bad:
            errs.append(f'в PDF-рендере «¿» (ошибка формулы) на страницах {bad}')
        if os.path.getmtime(pdf) < os.path.getmtime(path):
            warns.append('PDF-рендер старше документа')
    else:
        warns.append(f'нет рендера {os.path.relpath(pdf, ROOT)}')
    info = (f'{os.path.relpath(path, ROOT)}: рисунков {len(caps_fig)}, таблиц {len(caps_tab)}, формул {len(eqs)}, '
            f'пометок в п. 3: {nmarks}')
    return errs, warns, info


def main():
    args = sys.argv[1:]
    final = args[0] if args and not args[0].startswith('--') else FINAL
    draft = args[args.index('--draft') + 1] if '--draft' in args else DRAFT
    total = 0
    for path, is_draft in ((final, False), (draft, True)):
        if not os.path.exists(path):
            print(f'нет файла {path}')
            total += 1
            continue
        errs, warns, info = check(path, is_draft)
        print(info)
        for e in errs:
            print('  ОШИБКА:', e)
        for wn in warns:
            print('  предупреждение:', wn)
        total += len(errs)
    print('итог: ошибок', total)
    return 1 if total else 0


if __name__ == '__main__':
    raise SystemExit(main())
