# -*- coding: utf-8 -*-
"""Проверка собранной курсовой (правила - .claude/rules/docx.md).

python calc/check_docx.py [чистовик.docx] [--draft черновик.docx] [--noai вариант_без_ИИ.docx] [--require-render]
(без аргументов - чистовик, черновик и вариант «без ИИ»)
Проверяет:
- нумерацию рисунков, таблиц, формул: сквозная, без пропусков и повторов; последние номера = последние номера пунктов 1-2
  базы автора + объекты пункта 3 (P3_COUNT); рисунков и таблиц столько же, сколько подписей;
- ссылку в тексте на каждый рисунок и таблицу - до самого объекта;
- ключевые числа пункта 3 = calc/results.json - со знаком и в своей формуле или строке таблицы;
- пометки «[уч.» и «[аудит» - только в черновике; правки аудита и «без ИИ» видны в тексте, удалённый текст исчез, знак
  в конце формулы стоит;
- десятичная запятая в числах пункта 3; во всём документе нет длинного и короткого тире (правило дефиса, CLAUDE.md);
  содержание - строки на все заголовки;
- рендер: в PDF нет «¿» (ошибка формулы); по ODT-рендеру ни одна формула не шире ячейки или полосы набора (LibreOffice
  обрезает такие формулы, в PDF это не видно по тексту); с --require-render нет рендера или он старше документа -
  ошибка, без ключа - предупреждение;
- текстовые дампы output/*_дамп.txt (их получают рецензенты) - от текущих документов;
- в варианте «без ИИ» формулы и таблицы те же, что в чистовике (кроме знаков в конце формул из NOAI_EDITS).
Код возврата: 0 - ошибок нет, 1 - есть ошибки.
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dump_docx import dump, masked  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр.docx')
DRAFT = os.path.join(ROOT, 'output', 'КР_черновик_с_пометками.docx')
NOAI = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр_без_ИИ.docx')
BASE = os.path.join(ROOT, 'source', 'КР_база_автора.docx')
DUMPS = {FINAL: os.path.join(ROOT, 'output', 'чистовик_дамп.txt'),
         DRAFT: os.path.join(ROOT, 'output', 'КР_черновик_дамп.txt'),
         NOAI: os.path.join(ROOT, 'output', 'без_ИИ_дамп.txt'),
         BASE: os.path.join(ROOT, 'output', 'база_автора_дамп.txt')}
RES = json.load(open(os.path.join(ROOT, 'calc', 'results.json'), encoding='utf-8'))
# объекты пункта 3 (рисунки 7-9, таблицы 7-9, формулы (27)-(49) при текущей базе): меняются только вместе с пунктом 3
P3_COUNT = {'fig': 3, 'tab': 3, 'eq': 23}

CM = {'cm': 1.0, 'mm': 0.1, 'in': 2.54, 'pt': 2.54 / 72}
CELL_CM, TEXT_CM = 8555 / 566.93, 9355 / 566.93     # ячейка формулы и полоса набора (twip -> см)
CAP = r'^<(Fig|Tab)Caption> (?:Рисунок|Таблица) (\d+) [-\N{EM DASH}]'


def sv(x, n):
    """Число со знаком, как в документе после замены «−» на «-»: десятичная запятая, n знаков."""
    return f'{x:.{n}f}'.replace('.', ',')


def formula_widths(odt):
    """Ширина формул по раскладке LibreOffice: размер объекта формулы (svg:width) в ODT-рендере. Формула в формульной
    таблице шире ячейки или формула в тексте шире полосы набора -> ошибка (LibreOffice обрезает её, Word переносит или
    выводит за поле); запас меньше 0,6 см -> предупреждение."""
    import zipfile
    from lxml import etree
    D = '{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}'
    S = '{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}'
    T = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}'
    root = etree.fromstring(zipfile.ZipFile(odt).read('content.xml'))
    errs, warns = [], []
    for fr in root.iter(D + 'frame'):
        if fr.find(D + 'object') is None:
            continue
        m = re.fullmatch(r'([\d.]+)(cm|mm|in|pt)', fr.get(S + 'width') or '')
        if not m:
            continue
        wcm = float(m.group(1)) * CM[m.group(2)]
        cell = next((a for a in fr.iterancestors() if a.tag == T + 'table-cell'), None)
        if cell is None:
            limit, where = TEXT_CM, 'формула в тексте'
        else:
            nxt = cell.getnext()
            num = ''.join(nxt.itertext()).strip() if nxt is not None else None
            if cell.getprevious() is not None or num is None or not re.fullmatch(r'(\(\d+\))?', num):
                continue                                  # ячейка обычной таблицы
            tbl = next(a for a in cell.iterancestors() if a.tag == T + 'table')
            last = ''.join(list(tbl.iter(T + 'table-cell'))[-1].itertext()).strip()
            limit, where = CELL_CM, f'формула {last or "без номера"}'
        if wcm > limit:
            errs.append(f'{where}: ширина {wcm:.2f} см больше {limit:.2f} см - обрезается, разбить на строки')
        elif wcm > limit - 0.6:
            warns.append(f'{where}: ширина {wcm:.2f} см при пределе {limit:.2f} см - впритык')
    return errs, warns


def eq_numbers(lines):
    return [int(m) for m in re.findall(r'\((\d+)\)\s*$', '\n'.join(l for l in lines if l.startswith('    ФОРМУЛА:')),
                                       re.M)]


def base_last():
    """Последние номера рисунка, таблицы и формулы пунктов 1-2 в базе автора (до заголовка пункта 3)."""
    lines = dump(BASE)
    i3 = next((i for i, l in enumerate(lines) if l.startswith('<1> 3 ')), len(lines))
    head = lines[:i3]
    nums = {'fig': [], 'tab': []}
    for l in head:
        m = re.match(CAP, l)
        if m:
            nums['fig' if m.group(1) == 'Fig' else 'tab'].append(int(m.group(2)))
    return {'fig': max(nums['fig']), 'tab': max(nums['tab']), 'eq': max(eq_numbers(head))}


def toks(s):
    """Числа выражения по порядку, со знаком. Индексы и показатели (_{…}, ^{…}) убираются; минус входит в число, если
    перед ним нет буквы, цифры, штриха или закрывающей скобки (иначе это знак действия)."""
    s = s.replace('−', '-')
    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"[_^]\{[^{}]*\}", '', s)
    return re.findall(r"(?:(?<![\w)\]'])-)?(?<![\w,])\d+(?:,\d+)?", s)


def p3_expect():
    """Что должно стоять в пункте 3 и заключении по calc/results.json и исходным данным.
    formulas - числа каждой формулы пункта 3 по порядку, со знаком (формула k = последний номер базы + k);
    tables - строки данных таблиц пункта 3 (таблица k = последний номер базы + k), ячейки по порядку;
    inline - формулы в тексте, которые должны встретиться целиком (итоги пункта 3 и заключения).
    Расчёт сюда не переносится: числа берутся из results.json, а порядок - из записи формул в документе."""
    p1, p2, p3, inp = RES['p1'], RES['p2'], RES['p3'], RES['input']
    dia, ex, en, sec = p3['diaphragms'], p3['exit'], p3['entrance'], p3['second_ray']
    rl = sec['ray']['rows'][-1]
    s6, s3 = (lambda x: sv(x, 6)), (lambda x: sv(x, 3))
    z3 = lambda x: '0' if abs(x) < 1e-9 else s3(x)    # нулевой отрезок в тексте записан как «0 мм»

    def nx(x):                       # элемент матрицы звена: точные 0 и 1 - без знаков после запятой
        r_ = round(x)
        return str(int(r_)) if abs(x - r_) < 1e-12 and r_ in (0, 1) else s6(x)
    m6 = lambda a: [s6(v) for row in a for v in row]
    mx = lambda a: [nx(v) for row in a for v in row]
    T1, R1, T2, R2, M = p1['T1'], p1['R1'], p1['T2'], p1['R2'], p1['M']
    T2R2 = [[sum(T2[i][k] * R2[k][j] for k in range(2)) for j in range(2)] for i in range(2)]
    L2, L3 = dia[1]['L'], dia[2]['L']
    Dsv, R, y1, S1 = sv(inp['D_sv'], 1), sv(-inp['S1'], 0), sv(inp['y1'], 0), sv(inp['S1'], 0)

    def amax(i, L):                  # (α1max)i = Dsv/(2·(L11·R + L12)) ≈ Dsv/(2·(L11R+L12)) = …
        return [Dsv, '2', s6(L[0][0]), R, s6(L[0][1]), Dsv, '2', s6(dia[i]['LR']), s6(dia[i]['alpha_max'])]
    formulas = [
        [],                                                                          # (27) β_ОР через диаметры
        ['2'],                                                                       # (28) общая формула (5.1)
        ['1', '0', '0', '1', Dsv, '2', '1', R, '0', s6(dia[0]['alpha_max'])],         # (29) L1 = E
        mx(T1) + mx(R1) + m6(L2),                                                   # (30) L2 = T1R1
        amax(1, L2),                                                                 # (31)
        mx(T2) + mx(R2) + m6(T2R2),                                                 # (32) T2R2
        m6(T2R2) + m6(L2) + m6(L3),                                                 # (33) L3 = (T2R2)L2
        amax(2, L3),                                                                 # (34)
        ['1', '0', '1'],                                                             # (35)
        ['0'],                                                                       # (36)
        ['0', '1', '0', s3(en['beta_op1']), Dsv, '1', s3(en['D'])],                  # (37) входной зрачок
        ['1', '0', '1'],                                                             # (38)
        ['0'],                                                                       # (39)
        ['1'],                                                                       # (40)
        m6(M),                                                                       # (41) Qs = M
        [s6(M[0][1]), s6(M[1][1]), s3(ex['S_P_prime'])],                             # (42) S'P'
        ['1', s6(M[1][1]), s6(ex['beta_op2']), s3(ex['beta_op2'])],                  # (43) βОР2
        [s6(ex['beta_op2']), Dsv, s3(ex['D_prime'])],                                # (44) D'
        [],                                                                          # (45) второй луч
        ['0', y1, S1, s6(sec['beta1'])],                                             # (46) H1, β1
        [s6(rl['h']), s6(rl['a']), s3(sec['S_P_prime'])],                            # (47) S'P'
        [s6(sec['beta1']), s6(rl['a']), s6(sec['beta_op']), s3(sec['beta_op'])],     # (48) βОР
        [s6(sec['beta_op']), Dsv, s3(sec['D_prime'])],                               # (49) D'
    ]
    t7 = [[f'{i + 1}-й поверхности', sv(d['D'], 1), s6(d['L'][0][0]), s6(d['L'][0][1]), s6(d['LR']),
           s6(d['alpha_max'])] for i, d in enumerate(dia)]
    t8 = [[str(k) for k in range(1, 11)], ['', s6(1.0), '', '', '', s6(sec['beta1']), s6(sec['beta1']), '', '', '']]
    t8 += [[sv(r_['r'], 1), s6(r_['n']), s6(r_['dn']), s6(r_['dn_r']), s6(r_['d_an']), s6(r_['an']), s6(r_['a']),
            sv(r_['d'], 1) if 'd' in r_ else '', s6(r_['ad']) if 'ad' in r_ else '', s6(r_['h'])]
           for r_ in sec['ray']['rows']]
    t9 = [[a, s3(x), s3(y)] for a, x, y in (
        ('«S_{P}», мм', en['S_P'], sec['S_P']), ('«D», мм', en['D'], sec['D']),
        ("«S_{P'}^{'}», мм", ex['S_P_prime'], sec['S_P_prime']), ('«β_{ОР}»', ex['beta_op'], sec['beta_op']),
        ("«D'», мм", ex['D_prime'], sec['D_prime']))]
    ray, mtx = p1['ray'], p1['matrix']
    inline = [
        f"«(α_{{1max}})_{{1}}={s6(dia[0]['alpha_max'])} рад»", f"«S_{{АД}}={z3(p3['S_AD'])} мм»",
        f"«D_{{АД}}={s3(p3['D_AD'])} мм»", f"«S_{{P}}=-P={z3(en['S_P'])} мм»",
        f"«D={s3(en['D'])} мм»", f"«β_{{ОР}}=β_{{ОР1}}β_{{ОР2}}={s3(en['beta_op1'])}·{s6(ex['beta_op2'])}="
        f"{s3(ex['beta_op'])}»", f"«S_{{P'}}^{{'}}={s3(ex['S_P_prime'])} мм»",
        # заключение
        f"«f'={s3(mtx['f_prime'])} мм»", f"«f={s3(mtx['f'])} мм»", f"«S_{{F'}}^{{'}}={s3(mtx['SF_prime'])} мм»",
        f"«S_{{F}}={s3(mtx['SF'])} мм»", f"«S_{{H'}}^{{'}}={s3(mtx['SH_prime'])} мм»", f"«S_{{H}}={s3(mtx['SH'])} мм»",
        f"«y_{{1}}={y1} мм»", f"«S_{{1}}={S1} мм»", f"«β_{{0}}={sv(p2['beta'], 4)}»", f"«y'={s3(p2['y_prime'])} мм»",
        f"«S'={s3(p2['S_prime'])} мм»", f"«S_{{P}}={z3(en['S_P'])} мм»",
        f"«D'={s3(ex['D_prime'])} мм»", f"«β_{{ОР}}={s3(ex['beta_op'])}»",
    ]
    assert abs(ray['f_prime'] - mtx['f_prime']) < 5e-4
    return formulas, {1: t7, 2: t8, 3: t9}, inline


def allowed_numbers():
    """Все десятичные числа, которые могут стоять в тексте пункта 3 и заключения: значения results.json с 1-6 знаками."""
    vals = []

    def walk(x):
        if isinstance(x, dict):
            for v in x.values():
                walk(v)
        elif isinstance(x, list):
            for v in x:
                walk(v)
        elif isinstance(x, (int, float)) and not isinstance(x, bool):
            vals.append(float(x))
    walk({k: v for k, v in RES.items() if k not in ('checks', 'checks_ok')})
    return {sv(x, n) for x in vals for n in range(1, 7)}


def formula_groups(lines):
    """Формулы дампа: [(номер, текст)]; строки многострочной формулы (без номера) склеиваются со строкой номера."""
    out, acc = [], []
    for l in lines:
        if not l.startswith('    ФОРМУЛА:'):
            acc = []
            continue
        m = re.match(r'^    ФОРМУЛА: (.*?)\s*(?:\((\d+)\))?\s*$', l)
        acc.append(m.group(1))
        if m.group(2):
            out.append((int(m.group(2)), ' '.join(acc)))
            acc = []
    return out


def table_after(lines, n):
    """Строки таблицы n (ячейки, «−» -> «-»), начиная со второй (без шапки), или None, если подписи нет."""
    i = next((k for k, l in enumerate(lines) if re.match(rf'^<TabCaption> Таблица {n} [-\N{{EM DASH}}]', l)), None)
    if i is None or not lines[i + 1].startswith('[ТАБЛИЦА:'):
        return None
    rows = []
    for l in lines[i + 2:]:
        if not l.startswith('  | '):
            break
        rows.append([c.strip() for c in l.replace('−', '-').strip()[1:-1].split('|')])
    return rows[1:]


def p3_numbers(lines, i3):
    """Числа пункта 3 и заключения против results.json: каждая формула и строка таблиц 7-9 - целиком, итоги в тексте -
    целыми формулами, остальные десятичные числа текста - только значения results.json."""
    errs = []
    E = base_last()
    formulas, tables, inline = p3_expect()
    got = dict(formula_groups(lines[i3:]))
    for k, want in enumerate(formulas, 1):
        n = E['eq'] + k
        if n not in got:
            errs.append(f'нет формулы ({n})')
        elif toks(got[n]) != want:
            have = toks(got[n])
            j = next((i for i, (a, b) in enumerate(zip(have, want)) if a != b), min(len(have), len(want)))
            errs.append(f'формула ({n}): числа {have[j:j + 3]} вместо {want[j:j + 3]} (позиция {j + 1}; всего '
                        f'{len(have)} при {len(want)} ожидаемых)')
    for k, want in tables.items():
        n = E['tab'] + k
        rows = table_after(lines, n)
        if rows is None:
            errs.append(f'нет таблицы {n}')
        elif rows != want:
            j = next((i for i, (a, b) in enumerate(zip(rows, want)) if a != b), min(len(rows), len(want)))
            errs.append(f'таблица {n}, строка данных {j + 1}: {rows[j] if j < len(rows) else "нет"} вместо '
                        f'{want[j] if j < len(want) else "нет"} (строк {len(rows)} при {len(want)} ожидаемых)')
    iz = next((i for i, l in enumerate(lines) if l.startswith('<1> Список')), len(lines))
    body = [l for l in lines[i3:iz] if not l.startswith(('    ФОРМУЛА:', '  | ', '[ТАБЛИЦА:'))]
    text = '\n'.join(re.sub(r'\[уч\.[^\]]*\]', '', l) for l in body)
    for s in inline:
        if s not in text:
            errs.append(f'в тексте пункта 3 или заключения нет «{s[1:-1]}»')
    ok = allowed_numbers()
    for t in toks(text):
        if ',' in t and t not in ok:
            errs.append(f'число {t} в тексте пункта 3 или заключения не из results.json')
    return errs


def check(path, draft, noai=False, need_render=False):
    errs, warns = [], []
    lines = dump(path)
    text = '\n'.join(lines)
    # подписи: у автора - длинное тире, в пункте 3 - дефис (правило дефиса)
    caps = {'Fig': [], 'Tab': []}
    pos = {}
    for i, l in enumerate(lines):
        m = re.match(CAP, l)
        if m:
            caps[m.group(1)].append(int(m.group(2)))
            pos[(m.group(1), int(m.group(2)))] = i
    eqs = eq_numbers(lines)
    want = {k: v + P3_COUNT[k] for k, v in base_last().items()}
    for name, key, seq in (('рисунков', 'fig', caps['Fig']), ('таблиц', 'tab', caps['Tab']), ('формул', 'eq', eqs)):
        if seq != list(range(1, want[key] + 1)):
            errs.append(f'нумерация {name}: {seq[:3]}…{seq[-3:]} ({len(seq)} шт.), ожидались 1-{want[key]} подряд')
    npic, perr = pictures(path)
    errs += perr
    ntab = sum(l.startswith('[ТАБЛИЦА:') for l in lines) - 1          # без таблицы титульного листа
    if npic != len(caps['Fig']):
        errs.append(f'рисунков {npic}, подписей рисунков {len(caps["Fig"])}')
    if ntab != len(caps['Tab']):
        errs.append(f'таблиц {ntab} (без титульной), подписей таблиц {len(caps["Tab"])}')
    # ссылка в тексте на каждый рисунок и таблицу - до самого объекта (рисунок - абзац над подписью, таблица - подпись)
    i3 = next(i for i, l in enumerate(lines) if l.startswith('<1> 3 '))
    import build_docx
    a3 = set()                    # объекты, ссылки на которые добавила правка аудита А3: порядок - ошибка сборки
    for kind, fid, old, new in build_docx.AUDIT_FIXES:
        if fid == 'А3':
            for w_, n_ in re.findall(r'(рисун|таблиц)\w*\s+(\d+)', new):
                a3.add(('Fig' if w_ == 'рисун' else 'Tab', int(n_)))
    skip = ('<FigCaption>', '<TabCaption>', '<10>', '<20>')
    for kind, word, seq in (('Fig', 'рисун', caps['Fig']), ('Tab', 'таблиц', caps['Tab'])):
        for n in seq:
            r = re.compile(rf'{word}\w*\s+(?:\d+\s*(?:,|и)\s*)*{n}\b', re.I)
            first = next((i for i, l in enumerate(lines) if not l.startswith(skip) and r.search(l)), None)
            obj = pos[(kind, n)] - (1 if kind == 'Fig' and lines[pos[(kind, n)] - 1].startswith('<Picture>') else 0)
            what = f'{"рисунок" if kind == "Fig" else "таблицу"} {n}'
            if first is None:
                errs.append(f'нет ссылки в тексте на {what}')
            elif first > obj:
                fixed = (kind, n) in a3
                (errs if obj > i3 or fixed else warns).append(
                    f'первая ссылка на {what} - после самого объекта' + (
                        '' if obj > i3 else ' (ссылку ставит правка А3 - сверить место с базой автора)' if fixed
                        else ' (пункты 1-2 автора - в аудит)'))
    # пункт 3 и заключение: числа каждой формулы и строки таблиц 7-9 целиком, итоги в тексте, прочие числа текста
    s3 = '\n'.join(lines[i3:]).replace('−', '-')
    errs += p3_numbers(lines, i3)
    # пометки
    nmarks = s3.count('[уч.')
    if draft and nmarks == 0:
        errs.append('в черновике нет пометок [уч. …]')
    if not draft and '[уч.' in text:
        errs.append('в чистовике остались пометки [уч. …]')
    # правки аудита пунктов 1-2 (build_docx.AUDIT_FIXES): в черновике у каждой пометка «[аудит Аn]», в чистовике - ни одной
    naudit = text.count('[аудит ')
    if draft and naudit != len(build_docx.AUDIT_FIXES):
        errs.append(f'в черновике пометок [аудит …] {naudit}, правок аудита {len(build_docx.AUDIT_FIXES)}')
    if not draft and naudit:
        errs.append('в чистовике остались пометки [аудит …]')
    clean = text.replace(' [аудит ', '\x01').split('\x01')
    clean = clean[0] + ''.join(c.split(']', 1)[1] if ']' in c else c for c in clean[1:])
    # в варианте «без ИИ» часть текстов правок аудита переписана (NOAI_EDITS): там проверяются правки варианта
    plain = str.maketrans({**build_docx.SUB_MAP, **build_docx.SUP_MAP})   # дамп не различает подстрочный формат
    for kind, fid, old, new in (build_docx.NOAI_EDITS if noai else build_docx.AUDIT_FIXES):
        what = 'правка «без ИИ»' if noai else 'правка аудита'
        tr = (lambda x: x.translate(plain)) if noai else (lambda x: x)
        if kind in ('replace', 'append', 'before', 'before_pic') and new.strip() and tr(new.strip()) not in clean:
            errs.append(f'{what} {fid} не видна в документе: «{new.strip()[:60]}»')
        if kind == 'replace' and not new.strip() and tr(old.strip()) in clean:
            errs.append(f'{what} {fid}: удалённый текст остался: «{old.strip()[:60]}»')
        if kind == 'formula_end':
            key = old.split('|')[0]
            fl = [l for l in lines if l.startswith('    ФОРМУЛА:') and l.rstrip().endswith(key)]
            if len(fl) != 1 or not fl[0].rsplit('»', 1)[0].endswith(new):
                errs.append(f'{what} {fid}: формула {key} не кончается знаком «{new}»')
        if kind != 'split' and ('\N{EM DASH}' in new or '\N{EN DASH}' in new):
            errs.append(f'{what} {fid}: в добавленном тексте тире вместо дефиса')
    if noai:
        left = [ch for ch in text if ch in build_docx.SUB_MAP or ch in build_docx.SUP_MAP]
        if left:
            errs.append(f'в варианте «без ИИ» остались индексы Unicode: {len(left)} ({"".join(sorted(set(left)))})')
    # правило дефиса: во всём документе нет длинного и короткого тире (в тексте автора их заменяет сборка)
    for ch, name in (('\N{EM DASH}', 'длинное тире'), ('\N{EN DASH}', 'короткое тире')):
        k = text.find(ch)
        if k >= 0:
            errs.append(f'{name} в документе ({text.count(ch)} раз), первое: …{text[max(0, k - 30):k + 10]}…')
    # десятичная точка в числах пункта 3 (номера формул и разделов учебника вида 2.12, 5.1 допускаются)
    for m in re.finditer(r'\d\.\d{3,}', s3):
        errs.append(f'десятичная точка: …{s3[max(0, m.start() - 20):m.end() + 10]}…')
    # содержание
    heads = re.findall(r'^<[12]> (.+)$', '\n'.join(lines[i3:]), re.M)
    toc = re.findall(r'^<(?:10|20)> (.+?)\t', text, re.M)
    for h in heads:
        if h not in toc:
            errs.append(f'нет строки содержания: {h}')
    # текстовый дамп для рецензентов - от этого документа
    if path in DUMPS:
        dp = DUMPS[path]
        if not os.path.exists(dp) or open(dp, encoding='utf-8').read() != '\n'.join(masked(lines)) + '\n':
            errs.append(f'дамп {os.path.relpath(dp, ROOT)} не соответствует документу - python calc/build_docx.py --all')
    # рендер
    miss = errs if need_render else warns
    pdf = os.path.join(ROOT, 'output', 'render', os.path.splitext(os.path.basename(path))[0] + '.pdf')
    if os.path.exists(pdf):
        import pymupdf
        doc = pymupdf.open(pdf)
        bad = [i + 1 for i, pg in enumerate(doc) if '¿' in pg.get_text()]
        if bad:
            errs.append(f'в PDF-рендере «¿» (ошибка формулы) на страницах {bad}')
        if os.path.getmtime(pdf) < os.path.getmtime(path):
            miss.append('PDF-рендер старше документа')
    else:
        miss.append(f'нет рендера {os.path.relpath(pdf, ROOT)}')
    if not draft:
        odt = os.path.splitext(pdf)[0] + '.odt'
        if not os.path.exists(odt) or os.path.getmtime(odt) < os.path.getmtime(path):
            miss.append(f'нет свежего ODT-рендера {os.path.relpath(odt, ROOT)}: ширина формул не проверена')
        else:
            e2, w2 = formula_widths(odt)
            errs += e2
            warns += w2
    info = (f'{os.path.relpath(path, ROOT)}: рисунков {len(caps["Fig"])}, таблиц {len(caps["Tab"])}, формул {len(eqs)}, '
            f'пометок в п. 3: {nmarks}')
    return errs, warns, info


def pictures(path):
    """Рисунки: абзацы стиля Picture, в которых есть картинка со связью на непустой файл внутри docx."""
    import zipfile
    from lxml import etree
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    V = '{urn:schemas-microsoft-com:vml}'
    RN = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    doc = etree.fromstring(z.read('word/document.xml'))
    target = {r.get('Id'): r.get('Target') for r in etree.fromstring(z.read('word/_rels/document.xml.rels'))}
    good, errs = 0, []
    for k, p in enumerate(x for x in doc.iter(W + 'p')
                          if (x.find(f'{W}pPr/{W}pStyle') is not None
                              and x.find(f'{W}pPr/{W}pStyle').get(W + 'val') == 'Picture')):
        ids = [b.get(RN + 'embed') for b in p.iter(A + 'blip')] + [v.get(RN + 'id') for v in p.iter(V + 'imagedata')]
        files = ['word/' + target[i] if i in target and not target[i].startswith('/') else
                 (target[i].lstrip('/') if i in target else None) for i in ids]
        if ids and all(f in names and z.getinfo(f).file_size > 0 for f in files):
            good += 1
        else:
            errs.append(f'абзац рисунка № {k + 1}: нет картинки или её файла в docx ({ids or "связей нет"})')
    return good, errs


def math_objects(path):
    """Все формулы Word документа по порядку (линейная запись), включая формулы внутри абзацев текста."""
    import zipfile
    from lxml import etree
    from dump_docx import math_text, q
    doc = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    return [math_text(el) for el in doc.iter(q('m:oMath'))
            if not any(a.tag == q('m:oMath') for a in el.iterancestors())]


def same_formulas(final, noai):
    """Формулы и таблицы варианта «без ИИ» = чистовик; допускаются только знаки в конце формул из NOAI_EDITS."""
    import build_docx
    plain = str.maketrans({**build_docx.SUB_MAP, **build_docx.SUP_MAP})
    ends = {old.split('|')[0]: new for kind, _, old, new in build_docx.NOAI_EDITS if kind == 'formula_end'}

    def objs(path):
        out = []
        for l in dump(path):
            if not l.startswith(('    ФОРМУЛА:', '<Formula>', '  | ')):
                continue
            l = l.translate(plain)
            for key, sign in ends.items():
                if l.startswith('    ФОРМУЛА:') and l.rstrip().endswith(key):
                    head, tail = l.rsplit('»', 1)
                    if head.endswith(sign):
                        l = head[:-len(sign)] + '»' + tail
            out.append(l)
        return out
    errs = []
    a, b = objs(final), objs(noai)
    if a != b:
        k = next((i for i, (x, y) in enumerate(zip(a, b)) if x != y), min(len(a), len(b)))
        errs.append(f'формулы и таблицы варианта «без ИИ» отличаются от чистовика ({len(a)} и {len(b)} строк), первое '
                    f'отличие: «{(a[k] if k < len(a) else "")[:80]}» / «{(b[k] if k < len(b) else "")[:80]}»')
    # все объекты формул по порядку, в том числе формулы в абзацах текста
    starts = {old.split('|')[1]: new for kind, _, old, new in build_docx.NOAI_EDITS if kind == 'formula_end'}
    ma, mb = math_objects(final), math_objects(noai)
    if len(ma) != len(mb):
        errs.append(f'формул Word в чистовике {len(ma)}, в варианте «без ИИ» {len(mb)}')
    for x, y in zip(ma, mb):
        if x != y and not any(x.startswith(st) and y == x + sign for st, sign in starts.items()):
            errs.append(f'формула Word варианта «без ИИ» отличается от чистовика: «{x[:60]}» / «{y[:60]}»')
            break
    return errs


def main():
    args = sys.argv[1:]
    need = '--require-render' in args
    args = [a for a in args if a != '--require-render']
    final = args[0] if args and not args[0].startswith('--') else FINAL
    draft = args[args.index('--draft') + 1] if '--draft' in args else DRAFT
    total = 0
    files = [(final, False, False), (draft, True, False)]
    noai = None
    if not args or '--noai' in args:
        noai = args[args.index('--noai') + 1] if '--noai' in args else NOAI
        files.append((noai, False, True))
    for path, is_draft, is_noai in files:
        if not os.path.exists(path):
            print(f'нет файла {path}')
            total += 1
            continue
        errs, warns, info = check(path, is_draft, is_noai, need)
        print(info)
        for e in errs:
            print('  ОШИБКА:', e)
        for wn in warns:
            print('  предупреждение:', wn)
        total += len(errs)
    if noai and os.path.exists(final) and os.path.exists(noai):
        for e in same_formulas(final, noai):
            print('  ОШИБКА:', e)
            total += 1
    # дамп базы автора (его получают рецензенты аудита) - от текущей базы
    bd = DUMPS[BASE]
    if not os.path.exists(bd) or open(bd, encoding='utf-8').read() != '\n'.join(masked(dump(BASE))) + '\n':
        print(f'  ОШИБКА: дамп {os.path.relpath(bd, ROOT)} не соответствует базе автора - python calc/build_docx.py --all')
        total += 1
    print('итог: ошибок', total)
    return 1 if total else 0


if __name__ == '__main__':
    raise SystemExit(main())
