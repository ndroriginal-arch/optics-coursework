# -*- coding: utf-8 -*-
"""Числовой аудит пунктов 1-2 последней версии автора (source/КР_база_автора.docx) против calc/results.json.

python calc/audit_p12.py   -> output/audit_p12_numbers.txt и сводка в stdout
Сверяются: таблицы хода лучей 1, 2, 3, 5 (все 10 столбцов, по 6 знаков), матрицы п. 1.4, итоговые числа формул (2)-(26)
и таблиц 4, 6. Расхождение больше половины последнего знака записи - замечание.
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dump_docx import dump  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE = os.path.join(ROOT, 'source', 'КР_база_автора.docx')
RES = json.load(open(os.path.join(ROOT, 'calc', 'results.json'), encoding='utf-8'))
OUT = os.path.join(ROOT, 'output', 'audit_p12_numbers.txt')


def num(s):
    s = s.strip().replace('−', '-').replace(',', '.')
    return float(s) if re.fullmatch(r'-?\d+(\.\d+)?', s) else None


def tol(s):
    s = s.strip().replace('−', '-')
    dec = len(s.split(',')[1]) if ',' in s else 0
    return 0.5 * 10 ** -dec + 1e-12


def table_rows(lines, caption_prefix):
    i = next(k for k, l in enumerate(lines) if l.startswith('<TabCaption> ' + caption_prefix))
    rows = []
    for l in lines[i + 2:]:
        if not l.startswith('  |'):
            break
        rows.append([c.strip() for c in l.strip().strip('|').split('|')])
    return rows


def main():
    lines = dump(BASE)
    p1, p2 = RES['p1'], RES['p2']
    report, bad = [], 0
    cols = ['r', 'n', 'dn', 'dn_r', 'd_an', 'an', 'a', 'd', 'ad', 'h']

    def cmp(label, shown, value):
        nonlocal bad
        x = num(shown)
        if x is None:
            return
        ok = abs(x - value) <= tol(shown)
        if not ok:
            bad += 1
        report.append(f'{"OK " if ok else "!! "}{label}: в документе {shown}, расчёт {value:.7f}')

    for cap, ray, init in (('Таблица 1', p1['forward'], 0.0), ('Таблица 2', p1['reverse'], 0.0),
                           ('Таблица 3', p1['normalization'], 0.0), ('Таблица 5', p2['ray'], p2['alpha1'])):
        rows = table_rows(lines, cap)
        data = rows[3:]           # заголовок, номера столбцов, начальная строка
        cmp(f'{cap} нач. αn', rows[2][5], init)
        for k, (row, calc) in enumerate(zip(data, ray['rows'])):
            for j, key in enumerate(cols):
                if key in calc and j < len(row) and row[j]:
                    cmp(f'{cap} пов. {k + 1} {key}', row[j], calc[key])
    # итоговые числа (последнее число в формуле с номером)
    targets = {
        2: p1['ray']['f_prime'], 3: p1['ray']['SF_prime'], 4: p1['ray']['SH_prime'], 5: p1['ray']['f'],
        6: p1['ray']['SF'], 7: p1['ray']['SH'], 10: p1['matrix']['f_prime'], 11: p1['matrix']['SF_prime'],
        12: p1['matrix']['SH_prime'], 13: p1['matrix']['f'], 14: p1['matrix']['SF'], 15: p1['matrix']['SH'],
        16: p2['alpha1'], 17: p2['S_prime'], 18: p2['beta'], 19: p2['y_prime'], 24: p2['S_prime_matrix'],
        25: p2['beta_matrix'], 26: p2['y_prime'],
    }
    for l in lines:
        m = re.match(r'^    ФОРМУЛА: «(.*)»\s+\((\d+)\)$', l)
        if m and int(m.group(2)) in targets:
            nums = re.findall(r'-?\d+,\d+', m.group(1).split('=')[-1])
            if nums:
                cmp(f'формула ({m.group(2)})', nums[-1], targets[int(m.group(2))])
    # матрица M и det
    M = p1['M']
    txt = '\n'.join(lines)
    for shown, val, lab in ((r'0,924943', M[0][0], 'M11'), (r'2,357018', M[0][1], 'M12'),
                            (r'-0,033220', M[1][0], 'M21'), (r'0,996494', M[1][1], 'M22')):
        cmp(f'матрица (9) {lab}', shown if shown in txt else 'нет', val)
    # матрицы п. 2.2: произведение M·T0 (22) - элементы 12 и 22
    MT0 = p2['MT0']
    for shown, val, lab in (('43,979453', MT0[0][1], 'M·T0 12'), ('-0,498404', MT0[1][1], 'M·T0 22')):
        cmp(f'формулы (22)-(23) {lab}', shown if shown in txt else 'нет', val)
    # таблица 4: строка «величина» -> ключ; столбцы - первый луч, матричный метод
    keys4 = {"«f', мм»": 'f_prime', "«S_{F'}^{'}, мм»": 'SF_prime', "«S_{H'}^{'}, мм»": 'SH_prime',
             '«f, мм»': 'f', '«S_{F}, мм»': 'SF', '«S_{H}, мм»': 'SH'}
    rows4 = [r for r in table_rows(lines, 'Таблица 4') if r[0] in keys4]
    if len(rows4) != len(keys4):
        bad += 1
        report.append(f'!! таблица 4: найдено строк {len(rows4)} из {len(keys4)}')
    for row in rows4:
        k = keys4[row[0]]
        cmp(f'таблица 4 {k} (луч)', row[1], p1['ray'][k])
        cmp(f'таблица 4 {k} (матрица)', row[2], p1['matrix'][k])
    # таблица 6
    keys6 = {"«S'», мм": ('S_prime', 'S_prime_matrix'), '«β_{0}»': ('beta', 'beta_matrix'),
             "«y'», мм": ('y_prime', 'y_prime')}
    rows6 = [r for r in table_rows(lines, 'Таблица 6') if r[0] in keys6]
    if len(rows6) != len(keys6):
        bad += 1
        report.append(f'!! таблица 6: найдено строк {len(rows6)} из {len(keys6)}')
    for row in rows6:
        k1, k2 = keys6[row[0]]
        cmp(f'таблица 6 {k1} (луч)', row[1], p2[k1])
        cmp(f'таблица 6 {k2} (матрица)', row[2], p2[k2])
    # проверка по формуле Ньютона (п. 2.3): z = S1 - SF, z' = f f'/z, S' = S'F' + z', β0 = -f/z
    ray, S1 = p1['ray'], RES['input']['S1']
    z = S1 - ray['SF']
    zp = ray['f'] * ray['f_prime'] / z
    newton = {'z': z, "z'": zp, "S'": ray['SF_prime'] + zp, 'β_{0}': -ray['f'] / z}
    nl = next((l for l in lines if l.startswith('Контроль по формуле Ньютона')), '')
    if not nl:
        bad += 1
        report.append('!! п. 2.3: нет абзаца «Контроль по формуле Ньютона»')
    for m in re.finditer(r'«(z|z\'|S\'|β_\{0\})=[^»]*?=(-?\d+,\d+)', nl):
        cmp(f'п. 2.3 Ньютон {m.group(1)}', m.group(2), newton[m.group(1)])
    report.append('')
    report.append(f'итого расхождений: {bad}')
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    open(OUT, 'w', encoding='utf-8').write('\n'.join(report) + '\n')
    print('\n'.join(r for r in report if r.startswith('!!')) or 'расхождений нет')
    print(f'проверено значений: {len(report) - 2}, расхождений: {bad} -> {os.path.relpath(OUT, ROOT)}')
    return 1 if bad else 0


if __name__ == '__main__':
    raise SystemExit(main())
