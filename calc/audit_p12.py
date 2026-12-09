# -*- coding: utf-8 -*-
"""Числовой аудит пунктов 1-2 последней версии автора (source/КР_база_автора.docx) против calc/results.json.

python calc/audit_p12.py   -> output/audit_p12_numbers.txt и сводка в stdout
Сверяются: таблицы хода лучей 1, 2, 3, 5 (все 10 столбцов, по 6 знаков), матрица (9), итоговые числа формул (2)-(26),
все 4 элемента итоговой матрицы (22), все числа формулы (23) и её элементы со знаком действия, каждая строка
таблиц 4, 6 (ровно по одному разу). Расхождение больше половины последнего
знака записи - замечание; ожидаемое значение, которого нет на своём месте (строка таблицы, ячейка, элемент матрицы в своей
формуле), - тоже замечание.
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
        x = num(shown) if shown is not None else None
        if x is None:
            bad += 1
            report.append(f'!! {label}: в документе нет числа ({shown!r}), расчёт {value:.7f}')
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
        if len(data) != len(ray['rows']):
            bad += 1
            report.append(f'!! {cap}: строк поверхностей {len(data)}, в расчёте {len(ray["rows"])}')
        for k, (row, calc) in enumerate(zip(data, ray['rows'])):
            for j, key in enumerate(cols):
                if key in calc:
                    cmp(f'{cap} пов. {k + 1} {key}', row[j] if j < len(row) and row[j] else None, calc[key])
    # итоговые числа (последнее число в формуле с номером)
    targets = {
        2: p1['ray']['f_prime'], 3: p1['ray']['SF_prime'], 4: p1['ray']['SH_prime'], 5: p1['ray']['f'],
        6: p1['ray']['SF'], 7: p1['ray']['SH'], 10: p1['matrix']['f_prime'], 11: p1['matrix']['SF_prime'],
        12: p1['matrix']['SH_prime'], 13: p1['matrix']['f'], 14: p1['matrix']['SF'], 15: p1['matrix']['SH'],
        16: p2['alpha1'], 17: p2['S_prime'], 18: p2['beta'], 19: p2['y_prime'], 24: p2['S_prime_matrix'],
        25: p2['beta_matrix'], 26: p2['y_prime'],
    }
    formulas = {}
    for l in lines:
        m = re.match(r'^    ФОРМУЛА: «(.*)»\s+\((\d+)\)$', l)
        if m:
            formulas[int(m.group(2))] = m.group(1)
    for n, val in targets.items():
        nums = re.findall(r'-?\d+,\d+', formulas.get(n, '').split('=')[-1])
        cmp(f'формула ({n})', nums[-1] if nums else None, val)

    def last_matrix(n):
        """Элементы последней числовой матрицы [[a, b], [c, d]] в формуле (n): строки чисел или None."""
        ms = re.findall(r'\[\[([^\[\]]*)\], \[([^\[\]]*)\]\]', formulas.get(n, ''))
        ms = [[[c.strip() for c in row.split(', ')] for row in m] for m in ms]
        ms = [m for m in ms if all(num(c) is not None for row in m for c in row)]
        return ms[-1] if ms else [[None, None], [None, None]]
    # матрица M (9): элементы - из самой формулы (9); M·T0 (22): элементы 12 и 22 - из формулы (22)
    M, sh = p1['M'], last_matrix(9)
    for i, j, lab in ((0, 0, 'M11'), (0, 1, 'M12'), (1, 0, 'M21'), (1, 1, 'M22')):
        cmp(f'матрица (9) {lab}', sh[i][j] if len(sh) > i and len(sh[i]) > j else None, M[i][j])
    MT0, sh = p2['MT0'], last_matrix(22)
    for i, j, lab in ((0, 0, 'M·T0 11'), (0, 1, 'M·T0 12'), (1, 0, 'M·T0 21'), (1, 1, 'M·T0 22')):
        cmp(f'формула (22) {lab}', sh[i][j] if len(sh) > i and len(sh[i]) > j else None, MT0[i][j])
    # (23): M_ОП = [[1, S'], [0, 1]]·(M·T0) = [[A11 + A21·S', A12 + A22·S'], [A21, A22]] - все числа по порядку
    from check_docx import toks
    a = MT0
    want23 = [('1', 1.0), ('0', 0.0), ('1', 1.0)] + [(None, v) for row in a for v in row] + [
        (None, a[0][0]), (None, abs(a[1][0])), (None, a[0][1]), (None, abs(a[1][1])), (None, a[1][0]), (None, a[1][1])]
    have23 = toks(formulas.get(23, ''))
    if len(have23) != len(want23):
        bad += 1
        report.append(f'!! формула (23): чисел {len(have23)}, ожидалось {len(want23)}')
    for k, (sh_, (exact, val)) in enumerate(zip(have23, want23)):
        if exact is not None:
            ok = sh_ == exact
            bad += not ok
            report.append(f'{"OK " if ok else "!! "}формула (23) число {k + 1}: в документе {sh_}, ожидалось {exact}')
        else:
            cmp(f'формула (23) число {k + 1}', sh_, val)
    # знаки действий в элементах (23): A11 + A21·S' и A12 + A22·S' (при A21, A22 < 0 - через «-»); числа выше идут без
    # знака действия, поэтому «+» вместо «-» их не меняет
    f23 = re.sub(r'\s+', '', formulas.get(23, '').replace('−', '-'))     # пробелы вокруг знака действия не важны
    for j, lab in ((0, '11'), (1, '12')):
        el = f"{a[0][j]:.6f}{'-' if a[1][j] < 0 else '+'}{abs(a[1][j]):.6f}S'".replace('.', ',')
        ok = el in f23
        bad += not ok
        report.append(f'{"OK " if ok else "!! "}формула (23) элемент {lab}: «{el}» {"есть" if ok else "НЕТ"}')
    # таблица 4: строка «величина» -> ключ; столбцы - первый луч, матричный метод
    keys4 = {"«f', мм»": 'f_prime', "«S_{F'}^{'}, мм»": 'SF_prime', "«S_{H'}^{'}, мм»": 'SH_prime',
             '«f, мм»': 'f', '«S_{F}, мм»': 'SF', '«S_{H}, мм»': 'SH'}
    def rows_once(cap, keys):
        """Строки таблицы по названию величины: каждая - ровно один раз и не короче трёх ячеек."""
        nonlocal bad
        rows = table_rows(lines, cap)
        out = {}
        for name in keys:
            found = [r for r in rows if r and r[0] == name]
            if len(found) != 1 or len(found[0]) < 3:
                bad += 1
                report.append(f'!! {cap.lower()}: строка {name} - найдено {len(found)}'
                              + (f', ячеек {len(found[0])}' if found else ''))
            else:
                out[name] = found[0]
        return out
    for name, row in rows_once('Таблица 4', keys4).items():
        k = keys4[name]
        cmp(f'таблица 4 {k} (луч)', row[1], p1['ray'][k])
        cmp(f'таблица 4 {k} (матрица)', row[2], p1['matrix'][k])
    # таблица 6
    keys6 = {"«S'», мм": ('S_prime', 'S_prime_matrix'), '«β_{0}»': ('beta', 'beta_matrix'),
             "«y'», мм": ('y_prime', 'y_prime')}
    for name, row in rows_once('Таблица 6', keys6).items():
        k1, k2 = keys6[name]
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
    found = {m.group(1): m.group(2) for m in re.finditer(r'«(z|z\'|S\'|β_\{0\})=[^»]*?=(-?\d+,\d+)', nl)}
    for key, val in newton.items():
        cmp(f'п. 2.3 Ньютон {key}', found.get(key), val)
    report.append('')
    report.append(f'итого расхождений: {bad}')
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    open(OUT, 'w', encoding='utf-8').write('\n'.join(report) + '\n')
    print('\n'.join(r for r in report if r.startswith('!!')) or 'расхождений нет')
    print(f'проверок: {len(report) - 2} (числа и записи элементов (23)), расхождений: {bad} -> '
          f'{os.path.relpath(OUT, ROOT)}')
    return 1 if bad else 0


if __name__ == '__main__':
    raise SystemExit(main())
