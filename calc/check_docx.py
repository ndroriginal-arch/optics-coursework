# -*- coding: utf-8 -*-
"""Проверка собранной курсовой (правила - .claude/rules/docx.md).

python calc/check_docx.py [чистовик.docx] [--draft черновик.docx] [--noai вариант_без_ИИ.docx] [--require-render]
(без аргументов - чистовик, черновик и вариант «без ИИ»)
Проверяет (точный перечень правил и пределы - docs/status.md, «Что сверяет calc/check_docx.py»):
- нумерацию рисунков, таблиц и формул (сквозная, против базы автора и P3_COUNT); пару «стиль подписи - слово»;
- ссылки на рисунки и таблицы: есть, первая - строго до объекта (разбор номера - REF_LIST, REF_WHOLE); положение
  подписей (caption_order);
- картинки (pictures, p3_pictures); матрицы (matrix_delims); то, что дамп показал бы не так, как видит читатель
  (body_kinds: скрытие, регистрация изменений, оболочки, сноски, поля, уровень структуры, формульные таблицы);
- пункт 3 и заключение (p3_numbers, p3_quotes, p3_table_grid): формулы (27)-(49), таблицы 7-9, заголовки, подписи,
  числовые формулы текста, десятичные числа;
- пометки «[уч.» и «[аудит» - только в черновике; правки аудита и «без ИИ» видны в тексте; правило дефиса;
  содержание - строки на все заголовки;
- рендер: PDF без «¿» и не старше документа; ширина формул по ODT (formula_widths, полоса набора - text_width_cm); с
  --require-render нет рендера или он старше документа - ошибка, без ключа - предупреждение;
- текстовые дампы output/*_дамп.txt - от текущих документов;
- вариант «без ИИ» против чистовика (same_formulas): формулы Word, строки таблиц, десятичные числа обычного текста.
Проверки регрессионные: они рассчитаны на документы, которые собирает calc/build_docx.py, и ловят ошибки сборки и
правки текста; намеренная маскировка на уровне XML вне перечня - предел (её ищут рецензенты).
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
# ссылка на рисунок или таблицу: слово «рисун…» или «таблиц…» с начала слова и номер целиком - один или последний в
# перечне через «, » или « и » («рисунки 7, 8 и 9»); «5.1», «4,5» (дробная запись, перечень без пробела) и «5А» (номер
# с буквой) - не номера
REF_LIST = r'(?:\d+(?:,\s+|\s+и\s+))*'
REF_WHOLE = r'(?!\w)(?![.,]\d)'


def sv(x, n):
    """Число со знаком, как в документе после замены «−» на «-»: десятичная запятая, n знаков."""
    return f'{x:.{n}f}'.replace('.', ',')


def formula_widths(odt, expected=None, text_cm=None):
    """Ширина формул по раскладке LibreOffice: размер объекта формулы (svg:width) в content.xml ODT-рендера.
    Встроенные объекты: каждый draw:object стоит в draw:frame и это формула (по манифесту - вложение типа формулы,
    корень его content.xml - непустой элемент MathML math); объектов OLE (draw:object-ole) нет; формул - expected
    (столько, сколько формул Word в docx; поштучное соответствие не сверяется), у каждой распознана ширина. Формула в
    тексте - не шире полосы набора text_cm (по параметрам раздела docx; без него - TEXT_CM); формула в ячейке любой
    таблицы - не шире ячейки в каждом её повторе (сумма ширин её столбцов минус внутренние поля из автоматического
    стиля ячейки в content.xml: у каждой стороны своё, иначе общее; наследование стилей не учитывается); в формульной
    таблице (ровно два столбца, 8555 и 800 twip) - и не шире CELL_CM. Иначе - ошибка (LibreOffice обрезает формулу,
    Word переносит или выводит за поле). Запас меньше 0,6 см до полосы набора или до CELL_CM - предупреждение."""
    import zipfile
    from lxml import etree
    D = '{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}'
    S = '{urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0}'
    T = '{urn:oasis:names:tc:opendocument:xmlns:table:1.0}'
    ST = '{urn:oasis:names:tc:opendocument:xmlns:style:1.0}'
    FO = '{urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0}'
    MF = '{urn:oasis:names:tc:opendocument:xmlns:manifest:1.0}'
    XL = '{http://www.w3.org/1999/xlink}'
    FORMULA = 'application/vnd.oasis.opendocument.formula'
    text_cm = TEXT_CM if text_cm is None else text_cm
    z = zipfile.ZipFile(odt)
    root = etree.fromstring(z.read('content.xml'))
    styles = {st.get(ST + 'name'): st for st in root.iter(ST + 'style')}
    man = {e.get(MF + 'full-path'): e.get(MF + 'media-type')
           for e in etree.fromstring(z.read('META-INF/manifest.xml')).iter(MF + 'file-entry')}

    def kind(obj):
        """Тип встроенного объекта: FORMULA, если по манифесту это вложение типа формулы и корень его content.xml -
        непустой элемент MathML math."""
        h = (obj.get(XL + 'href') or '').removeprefix('./').rstrip('/')
        t = man.get(h + '/') if h else None
        if t != FORMULA:
            return t or 'без ссылки на вложение'
        try:
            m_ = etree.fromstring(z.read(h + '/content.xml'))
            ok = m_.tag == '{http://www.w3.org/1998/Math/MathML}math' and len(m_) > 0
        except (KeyError, etree.XMLSyntaxError):
            ok = False
        return FORMULA if ok else 'формула без MathML'

    def length(v):
        m_ = re.fullmatch(r'([\d.]+)(cm|mm|in|pt)', v or '')
        return float(m_.group(1)) * CM[m_.group(2)] if m_ else None

    def prop(name, kind_, attr):
        st = styles.get(name)
        pr = st.find(ST + kind_) if st is not None else None
        return pr.get(attr) if pr is not None else None

    def columns(tbl):
        cols = []
        for c in tbl.iter(T + 'table-column'):
            if next(a for a in c.iterancestors() if a.tag == T + 'table') is tbl:
                w = length(prop(c.get(T + 'style-name'), 'table-column-properties', ST + 'column-width'))
                cols += [w] * int(c.get(T + 'number-columns-repeated') or 1)
        return cols

    def formula_table(tbl):
        """Формульная таблица сборки: ровно два столбца, 8555 и 800 twip (с точностью 0,01 см)."""
        cols = columns(tbl)
        return (len(cols) == 2 and None not in cols and abs(cols[0] - CELL_CM) < 0.01
                and abs(cols[1] - 800 / 566.93) < 0.01)

    def cell_width(cell):
        """Ширина содержимого ячейки - наименьшая по её повторам (number-columns-repeated): сумма ширин её столбцов
        минус внутренние поля; None - если не определить."""
        tbl = next(a for a in cell.iterancestors() if a.tag == T + 'table')
        cols = columns(tbl)
        idx = 0
        for c in cell.getparent():
            if c is cell:
                break
            if c.tag in (T + 'table-cell', T + 'covered-table-cell'):
                idx += int(c.get(T + 'number-columns-repeated') or 1)
        span = int(cell.get(T + 'number-columns-spanned') or 1)
        reps = int(cell.get(T + 'number-columns-repeated') or 1)
        spans = [cols[idx + r * span:idx + (r + 1) * span] for r in range(reps)]
        if any(len(s) != span or None in s for s in spans):
            return None
        name = cell.get(T + 'style-name')
        raw = {k: prop(name, 'table-cell-properties', FO + k) for k in ('padding', 'padding-left', 'padding-right')}
        val = {k: length(v) for k, v in raw.items()}
        if any(raw[k] is not None and val[k] is None for k in raw):
            return None                               # поле задано, но не распознано
        common = val['padding'] or 0.0                # каждая сторона - своё поле, иначе общее fo:padding, иначе 0
        pad = sum(common if val[k] is None else val[k] for k in ('padding-left', 'padding-right'))
        return min(sum(s) for s in spans) - pad

    errs, warns = [], []
    ole = sum(1 for _ in root.iter(D + 'object-ole'))
    if ole:
        errs.append(f'в ODT-рендере объекты OLE (draw:object-ole): {ole} - встроенные объекты должны быть формулами')
    framed = sum(len(fr.findall(D + 'object')) for fr in root.iter(D + 'frame'))
    if framed != sum(1 for _ in root.iter(D + 'object')):
        errs.append('в ODT-рендере встроенный объект вне draw:frame - ширина не проверена')
    total = measured = 0
    for fr in root.iter(D + 'frame'):
        objs = fr.findall(D + 'object')
        if not objs:
            continue
        kinds = [kind(o) for o in objs]
        if kinds != [FORMULA]:
            errs.append(f'встроенный объект ODT - не одна формула: {kinds}')
            continue
        total += 1
        wcm = length(fr.get(S + 'width'))
        if wcm is None:
            errs.append(f'объект формулы без распознанной ширины в ODT: «{fr.get(S + "width")}» - ширина не проверена')
            continue
        measured += 1
        cell = next((a for a in fr.iterancestors() if a.tag == T + 'table-cell'), None)
        formula_cell = False
        if cell is None:
            limit, where = text_cm, 'формула в тексте'
        else:
            tbl = next(a for a in cell.iterancestors() if a.tag == T + 'table')
            formula_cell = formula_table(tbl) and cell.getprevious() is None
            last = ''.join(list(tbl.iter(T + 'table-cell'))[-1].itertext()).strip()
            where = f'формула {last or "без номера"}' if formula_cell else f'формула в таблице {tbl.get(T + "name")}'
            avail = cell_width(cell)
            if avail is None:
                errs.append(f'{where}: ширина ячейки в ODT не определена - формула ({wcm:.2f} см) не проверена')
                continue
            if wcm > avail:
                errs.append(f'{where}: ширина {wcm:.2f} см больше ячейки {avail:.2f} см (столбцы минус поля) - '
                            f'обрезается')
                continue
            if not formula_cell:
                continue                                  # ячейка обычной таблицы: только ширина ячейки
            limit = CELL_CM
        if wcm > limit:
            errs.append(f'{where}: ширина {wcm:.2f} см больше {limit:.2f} см - обрезается, разбить на строки')
        elif wcm > limit - 0.6:
            warns.append(f'{where}: ширина {wcm:.2f} см при пределе {limit:.2f} см - впритык')
    if not measured:
        errs.append('в ODT-рендере не измерено ни одной формулы - ширина не проверена')
    if expected is not None and total != expected:
        errs.append(f'формул (вложений типа формулы с MathML) в ODT-рендере {total}, формул Word в документе '
                    f'{expected} - перенесены не все')
    return errs, warns


def text_width_cm(path):
    """Полоса набора docx, см - наименьшая по разделам: ширина листа минус левое и правое поле и переплёт; None, если
    у раздела нет размеров листа и полей или текст в несколько колонок."""
    import zipfile
    from lxml import etree
    from dump_docx import q
    doc = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    out = []
    for s in doc.iter(q('w:sectPr')):
        sz, mar, cols = s.find(q('w:pgSz')), s.find(q('w:pgMar')), s.find(q('w:cols'))
        try:
            if cols is not None and int(cols.get(q('w:num')) or 1) > 1:
                return None
            out.append((int(sz.get(q('w:w'))) - sum(int(mar.get(q('w:' + k)) or 0)
                                                    for k in ('left', 'right', 'gutter'))) / 566.93)
        except (AttributeError, TypeError, ValueError):
            return None
    return min(out) if out else None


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
    перед ним нет буквы, цифры, штриха или закрывающей скобки (иначе это знак действия); пробелы между операндом и
    минусом разбор не меняют («0,924943 -0,033220» = «0,924943-0,033220»)."""
    s = s.replace('−', '-')
    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"[_^]\{[^{}]*\}", '', s)
    s = re.sub(r"(?<=[\w)\]'])\s+(?=-)", '', s)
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
    # таблицы - с шапкой: подмена обозначения в шапке (L₁₁ -> L₁₂) - тоже ошибка
    t7 = [['Оправа', '«D_{i}», мм', '«L_{11}^{(i)}»', '«L_{12}^{(i)}», мм', '«L_{11}^{(i)}R+L_{12}^{(i)}», мм',
           '«(α_{1max})_{i}», рад']]
    t7 += [[f'{i + 1}-й поверхности', sv(d['D'], 1), s6(d['L'][0][0]), s6(d['L'][0][1]), s6(d['LR']),
            s6(d['alpha_max'])] for i, d in enumerate(dia)]
    t8 = [['«r»', '«n»', '«δn»', '«(δn)/(r)»', '«δ(βn)»', '«βn»', '«β»', '«d»', '«βd»', '«H»'],
          [str(k) for k in range(1, 11)], ['', s6(1.0), '', '', '', s6(sec['beta1']), s6(sec['beta1']), '', '', '']]
    t8 += [[sv(r_['r'], 1), s6(r_['n']), s6(r_['dn']), s6(r_['dn_r']), s6(r_['d_an']), s6(r_['an']), s6(r_['a']),
            sv(r_['d'], 1) if 'd' in r_ else '', s6(r_['ad']) if 'ad' in r_ else '', s6(r_['h'])]
           for r_ in sec['ray']['rows']]
    t9 = [['Величина', 'Матричный метод', 'Второй параксиальный луч']]
    t9 += [[a, s3(x), s3(y)] for a, x, y in (
        ('«S_{P}», мм', en['S_P'], sec['S_P']), ('«D», мм', en['D'], sec['D']),
        ("«S_{P'}^{'}», мм", ex['S_P_prime'], sec['S_P_prime']), ('«β_{ОР}»', ex['beta_op'], sec['beta_op']),
        ("«D'», мм", ex['D_prime'], sec['D_prime']))]
    ray, mtx = p1['ray'], p1['matrix']
    # формулы в тексте, в которых есть числа (вне индексов), - полный перечень по порядку в каждом подразделе:
    # подмена числа или знака в одном абзаце не прикрывается верной записью в другом
    inline = {
        '<1> 3 ': [f'D_{{св}}={Dsv} мм', f'D_{{1}}=D_{{2}}=D_{{3}}=D_{{св}}={Dsv} мм'],
        '<2> 3.1': [f'R=-S_{{1}}={R} мм', 'n_{1}=1', 'D_{i}/2', f"(α_{{1max}})_{{1}}={s6(dia[0]['alpha_max'])} рад",
                    f"S_{{АД}}={z3(p3['S_AD'])} мм", f"D_{{АД}}={s3(p3['D_AD'])} мм"],
        '<2> 3.2': ['n_{1}=1', f"S_{{P}}=-P={z3(en['S_P'])} мм", f"D={s3(en['D'])} мм", 'n_{4}=1',
                    f"β_{{ОР}}=β_{{ОР1}}β_{{ОР2}}={s3(en['beta_op1'])}·{s6(ex['beta_op2'])}={s3(ex['beta_op'])}",
                    f"S_{{P'}}^{{'}}={s3(ex['S_P_prime'])} мм", 'β_{ОР2}>0'],
        '<2> 3.3': [f"S_{{P}}={z3(sec['S_P'])} мм", f"D=D_{{АД}}={s3(sec['D'])} мм", 'H_{1}=0', 'β_{1}=0',
                    f'y_{{1}}={y1} мм', f'S_{{1}}={S1} мм'],
        '<2> 3.4': [],
        '<1> Заключение': [
            f"f'={s3(mtx['f_prime'])} мм", f"f={s3(mtx['f'])} мм", f"S_{{F'}}^{{'}}={s3(mtx['SF_prime'])} мм",
            f"S_{{F}}={s3(mtx['SF'])} мм", f"S_{{H'}}^{{'}}={s3(mtx['SH_prime'])} мм", f"S_{{H}}={s3(mtx['SH'])} мм",
            f'y_{{1}}={y1} мм', f'S_{{1}}={S1} мм', f"β_{{0}}={sv(p2['beta'], 4)}", f"y'={s3(p2['y_prime'])} мм",
            f"S'={s3(p2['S_prime'])} мм", f"D_{{АД}}={s3(p3['D_AD'])} мм", f"S_{{P}}={z3(en['S_P'])} мм",
            f"D={s3(en['D'])} мм", f"S_{{P'}}^{{'}}={s3(ex['S_P_prime'])} мм", f"D'={s3(ex['D_prime'])} мм",
            f"β_{{ОР}}={s3(ex['beta_op'])}"],
    }
    # заголовки пункта 3 и заключения - полный перечень по порядку; подписи рисунков и таблиц - целиком, по порядку в
    # своём подразделе: (вид, k, текст после номера), номер = последний номер базы + k (индексы в подписи - символы
    # Unicode, в варианте «без ИИ» - формат Word, дамп их не различает)
    heads = ['<1> 3 Положение и размеры апертурной диафрагмы, входного и выходного зрачков',
             '<2> 3.1 Определение апертурной диафрагмы матричным методом',
             '<2> 3.2 Положение и размеры входного и выходного зрачков матричным методом',
             '<2> 3.3 Расчёт с помощью второго параксиального луча', '<2> 3.4 Сравнение результатов', '<1> Заключение']
    captions = {
        '<2> 3.1': [('Fig', 1, 'Схема определения апертурной диафрагмы матричным методом (масштаб условный)'),
                    ('Tab', 1, f'Определение апертурной диафрагмы матричным методом (R = {R} мм)')],
        '<2> 3.2': [('Fig', 2, 'Схема определения положения входного и выходного зрачков матричным методом')],
        '<2> 3.3': [('Tab', 2, f"Второй параксиальный луч через центр апертурной диафрагмы (H₁ = 0 мм, "
                               f"β₁ = {s6(sec['beta1'])} рад)"),
                    ('Fig', 3, 'Ход второго параксиального луча через дуплет и положение выходного зрачка')],
        '<2> 3.4': [('Tab', 3, 'Положение и размеры входного и выходного зрачков')],
    }
    assert abs(ray['f_prime'] - mtx['f_prime']) < 5e-4
    return formulas, {1: t7, 2: t8, 3: t9}, inline, (heads, captions)


def formula_groups(lines, orphans=None):
    """Формулы дампа: [(номер, текст)]; строки многострочной формулы (без номера) склеиваются со строкой номера.
    orphans - список для строк формульных таблиц, которые не вошли ни в одну нумерованную формулу (после строки с
    номером до конца таблицы): [(номер предыдущей формулы или None, текст)]."""
    out, acc = [], []
    for l in list(lines) + ['']:
        if not l.startswith('    ФОРМУЛА:'):
            if acc and orphans is not None:
                orphans.append((out[-1][0] if out else None, ' '.join(acc)))
            acc = []
            continue
        m = re.match(r'^    ФОРМУЛА: (.*?)\s*(?:\((\d+)\))?\s*$', l)
        acc.append(m.group(1))
        if m.group(2):
            out.append((int(m.group(2)), ' '.join(acc)))
            acc = []
    return out


def table_after(lines, n):
    """Строки таблицы n с шапкой (ячейки, «−» -> «-») или None, если подписи нет."""
    i = next((k for k, l in enumerate(lines) if re.match(rf'^<TabCaption> Таблица {n} [-\N{{EM DASH}}]', l)), None)
    if i is None or not lines[i + 1].startswith('[ТАБЛИЦА:'):
        return None
    rows = []
    for l in lines[i + 2:]:
        if not l.startswith('  | '):
            break
        rows.append([c.strip() for c in l.replace('−', '-').strip()[1:-1].split('|')])
    return rows


def unindex(s):
    """Выражение без индексов и показателей (_{…}, ^{…}, в том числе вложенных)."""
    prev = None
    while prev != s:
        prev = s
        s = re.sub(r"[_^]\{[^{}]*\}", '', s)
    return s


def skeleton(t):
    """Запись формулы без чисел: числа вне индексов и показателей -> «#»; индексы, буквы, знаки действий, скобки и
    знаки «=», «≈» остаются. Вместе с числами по порядку (p3_expect) задаёт формулу целиком."""
    saved = []

    def keep(m):
        saved.append(m.group(0))
        return chr(0xE000 + len(saved) - 1)
    prev = None
    while prev != t:
        prev = t
        t = re.sub(r"[_^]\{[^{}]*\}", keep, t)
    t = re.sub(r'\d+(?:,\d+)?', '#', t.replace('−', '-'))
    while any(0xE000 <= ord(c) < 0xE000 + len(saved) for c in t):
        t = ''.join(saved[ord(c) - 0xE000] if 0xE000 <= ord(c) < 0xE000 + len(saved) else c for c in t)
    return t


SKELETON = os.path.join(ROOT, 'calc', 'p3_formulas.txt')


def p3_skeletons():
    """Утверждённые записи формул пункта 3 без чисел (calc/p3_formulas.txt): {k: запись}, формула k = последний номер
    базы + k. Файл меняется только вместе с намеренной правкой формулы, прошедшей ревью."""
    out = {}
    for l in open(SKELETON, encoding='utf-8'):
        m = re.match(r'^\+(\d+)\t(.*)$', l.rstrip('\n'))
        if m:
            out[int(m.group(1))] = m.group(2)
    return out


BAD = 'не вычисляется'          # числовое звено, которое не разбирается или не вычисляется (в отличие от звена с буквами)


def _value(seg):
    """Числовое выражение линейной записи: (значение, знаки после запятой) - знаки для одного числа или матрицы чисел,
    None для выражения. None вместо пары - звено с буквами (символическое); BAD - в звене без букв знак вне грамматики
    (числа, скобки, «+», «-», «·», «/», матрицы 2x2) или вычисление не удалось. Матрица - массив numpy из 4 чисел."""
    import numpy as np
    s = re.sub(r'[\s.,;]*$', '', seg.replace('−', '-'))
    s = re.sub(r'[\s.,;]*$', '', re.sub(r'\s*(?:рад|мм)$', '', s)).strip()
    if not s or re.search(r"[^\W\d]|['_]", s):
        return None
    if re.search(r'[^\d,\s()\[\]+\-·/]', s):
        return BAD
    if re.fullmatch(r'-?\d+(?:,\d+)?', s):
        v = np.array([float(s.replace(',', '.'))])
        return (v, np.array([len(s.split(',')[1]) if ',' in s else 0])) if np.all(np.isfinite(v)) else BAD
    m = re.fullmatch(r'\[\[([^\[\]]*)\], \[([^\[\]]*)\]\]', s)
    if m:
        rows = [[c.strip() for c in row.split(', ')] for row in m.groups()]
        cells = [c for row in rows for c in row]
        if all(re.fullmatch(r'-?\d+(?:,\d+)?', c) for c in cells):
            if [len(r) for r in rows] != [2, 2]:
                return BAD
            v = np.array([float(c.replace(',', '.')) for c in cells])
            return (v, np.array([len(c.split(',')[1]) if ',' in c else 0 for c in cells])) \
                if np.all(np.isfinite(v)) else BAD
    e = re.sub(r'(\d),(\d)', r'\1.\2', s).replace('·', '*').replace(']][[', ']]@[[')
    e = re.sub(r'\[\[[^\[\]]*\], \[[^\[\]]*\]\]', lambda x: 'A(' + x.group(0) + ')', e)
    if re.search(r'[^\d.\s()\[\]+\-*/@A,]', e) or re.search(r'\*\*|//|\*\s*\*|/\s*/', e):
        return BAD
    try:
        v = eval(e, {'__builtins__': {}}, {'A': np.array})       # только числа, скобки и действия (проверено выше)
        v = np.ravel(np.array(v, dtype=float))
    except (SyntaxError, ZeroDivisionError, ValueError, TypeError, OverflowError):
        return BAD
    if v.size not in (1, 4) or not np.all(np.isfinite(v)):
        return BAD
    return v, None


def arith(t):
    """Арифметика цепочек равенств формулы по показанным в ней числам (соглашение п. 3.1): «=» - результат по показанным
    числам совпадает с записанным в его знаках; «≈» - близок, но расходится в знаках записи, или это округление
    записанного числа до меньшего числа знаков. Звенья с буквами пропускаются. -> (ошибки, проверено пар)."""
    import numpy as np
    errs, n = [], 0
    t = re.sub(r'≈\s*≈', '≈', t.replace('«', '').replace('»', '').replace('−', '-'))
    for part in re.split(r'\s*⇒\s*|,\s{3,}', t):
        bits = re.split(r'(=|≈)', part)
        segs, ops = bits[0::2], bits[1::2]
        vals = [_value(s) for s in segs]
        for s, v in zip(segs, vals):
            if v is BAD:
                errs.append(f'«{s.strip()}»: числовое звено не вычисляется')
        for k, op in enumerate(ops):
            a, b = vals[k], vals[k + 1]
            if a is None or b is None or a is BAD or b is BAD:
                continue
            (va, da), (vb, db) = a, b
            if db is None and da is not None:                # записанное число - слева: сверяется с ним
                (va, da), (vb, db) = (vb, db), (va, da)
            if va.shape != vb.shape:
                errs.append(f'«{segs[k].strip()}{op}{segs[k + 1].strip()}»: разная форма (число и матрица)')
                continue
            n += 1
            d = np.abs(va - vb)
            if db is not None:
                same = bool(np.all(d <= 0.5 * 10.0 ** -db + 1e-12))
                near = bool(np.all(d <= np.maximum(10 * 10.0 ** -db, 1e-4 * np.maximum(1, np.abs(vb)))))
                rounding = da is not None and bool(np.all(da > db))
            else:
                same = bool(np.all(d <= 1e-9 * np.maximum(1, np.abs(vb))))
                near = bool(np.all(d <= 1e-3 * np.maximum(1, np.abs(vb))))
                rounding = False
            what = f'«{segs[k].strip()} {op} {segs[k + 1].strip()}»: по показанным числам {np.round(va, 7).tolist()}'
            if op == '=' and not same:
                errs.append(f'{what} - не равно записанному')
            elif op == '≈' and not near:
                errs.append(f'{what} - слишком далеко для «≈»')
            elif op == '≈' and same and not rounding:
                errs.append(f'{what} - совпадает в знаках записи: по соглашению п. 3.1 нужен «=»')
    return errs, n


def section_lines(lines, i3):
    """Строки пункта 3 и заключения по подразделам: [(заголовок, [строки без формульных и обычных таблиц])] - все
    вхождения по порядку, повтор заголовка - отдельный элемент; заголовок - до следующего заголовка любого уровня.
    Пометки «[уч. …]» убраны."""
    iz = next((i for i, l in enumerate(lines) if l.startswith('<1> Список')), len(lines))
    out = []
    for l in lines[i3:iz]:
        if l.startswith(('<1> ', '<2> ')):
            out.append((l, []))
        elif out and not l.startswith(('    ФОРМУЛА:', '  | ', '[ТАБЛИЦА:')):
            out[-1][1].append(re.sub(r'\s*\[уч\.[^\]]*\]', '', l))
    return out


def p3_numbers(lines, i3, plain=None, ends=None):
    """Пункт 3 и заключение против results.json и утверждённой записи: каждая формула - числа по порядку со знаком,
    запись без чисел (calc/p3_formulas.txt) и арифметика цепочки; таблицы 7-9 - целиком с шапкой; числовые формулы
    в тексте - полный перечень по порядку в своём подразделе, с арифметикой; десятичная точка в формулах - ошибка;
    прочие десятичные числа текста - только значения results.json. Вариант «без ИИ»: plain - перевод индексов Unicode,
    ends - знаки, которые правки formula_end дописали в конец формул ({«(N)»: знак})."""
    errs = []
    E = base_last()
    formulas, tables, inline, (heads, captions) = p3_expect()
    orphans = []
    got = dict(formula_groups(lines[i3:], orphans))
    for after, t in orphans:
        errs.append(f'строки формульной таблицы без номера{f" после ({after})" if after else ""} не входят ни в одну '
                    f'нумерованную формулу и не сверяются: «{t[:60]}»')
    sk = p3_skeletons()
    if len(sk) != len(formulas):
        errs.append(f'{os.path.relpath(SKELETON, ROOT)}: записей {len(sk)}, формул пункта 3 {len(formulas)}')
    for k, want in enumerate(formulas, 1):
        n = E['eq'] + k
        if n not in got:
            errs.append(f'нет формулы ({n})')
            continue
        have = toks(got[n])
        if have != want:
            j = next((i for i, (a, b) in enumerate(zip(have, want)) if a != b), min(len(have), len(want)))
            errs.append(f'формула ({n}): числа {have[j:j + 3]} вместо {want[j:j + 3]} (позиция {j + 1}; всего '
                        f'{len(have)} при {len(want)} ожидаемых)')
        sign = (ends or {}).get(f'({n})')
        bare = got[n][:-len(sign) - 1] + '»' if sign and got[n].endswith(sign + '»') else got[n]
        if k in sk and skeleton(bare) != sk[k]:
            errs.append(f'формула ({n}): запись без чисел «{skeleton(bare)[:90]}» вместо утверждённой «{sk[k][:90]}» '
                        f'(намеренная правка - после ревью обновить {os.path.relpath(SKELETON, ROOT)})')
        e2, _ = arith(got[n])
        errs += [f'формула ({n}): {e}' for e in e2]
        if re.search(r'\d\.\d', got[n]):
            errs.append(f'формула ({n}): десятичная точка')
    for k, want in tables.items():
        n = E['tab'] + k
        rows = table_after(lines, n)
        if rows is None:
            errs.append(f'нет таблицы {n}')
        elif rows != want:
            j = next((i for i, (a, b) in enumerate(zip(rows, want)) if a != b), min(len(rows), len(want)))
            errs.append(f'таблица {n}, строка {j + 1} (с шапкой): {rows[j] if j < len(rows) else "нет"} вместо '
                        f'{want[j] if j < len(want) else "нет"} (строк {len(rows)} при {len(want)} ожидаемых)')
    secs = section_lines(lines, i3)
    have_h = [h for h, _ in secs]
    if have_h != heads:
        j = next((i for i, (a, b) in enumerate(zip(have_h, heads)) if a != b), min(len(have_h), len(heads)))
        errs.append(f'заголовки пункта 3 и заключения: № {j + 1} - «{have_h[j] if j < len(have_h) else "нет"}» вместо '
                    f'«{heads[j] if j < len(heads) else "нет"}» ({len(have_h)} при {len(heads)} ожидаемых)')
    for head, want in inline.items():
        found = [b for h, b in secs if h.startswith(head)]
        if len(found) != 1:
            errs.append(f'подраздел «{head.strip()}»: найдено {len(found)}')
            continue
        body = found[0]
        # числовые формулы - во всех строках подраздела, включая подписи
        have = [f for l in body for f in re.findall(r'«([^»]*)»', l) if re.search(r'\d', unindex(f))]
        if have != want:
            j = next((i for i, (a, b) in enumerate(zip(have, want)) if a != b), min(len(have), len(want)))
            errs.append(f'{head.strip()[4:]}: числовая формула в тексте № {j + 1} - '
                        f'«{have[j] if j < len(have) else "нет"}» вместо «{want[j] if j < len(want) else "нет"}» '
                        f'(в подразделе {len(have)} при {len(want)} ожидаемых)')
        for f in have:
            e2, _ = arith(f)
            errs += [f'{head.strip()[4:]}: {e}' for e in e2]
            if re.search(r'\d\.\d', f):
                errs.append(f'{head.strip()[4:]}: десятичная точка в «{f}»')
        caps = [l for l in body if l.startswith(('<FigCaption>', '<TabCaption>'))]
        want_c = [f'<{kind}Caption> {"Рисунок" if kind == "Fig" else "Таблица"} {E[kind.lower()] + k} - {t}'
                  for kind, k, t in captions.get(head, [])]
        want_c = [c.translate(plain) for c in want_c] if plain else want_c
        if caps != want_c:
            j = next((i for i, (a, b) in enumerate(zip(caps, want_c)) if a != b), min(len(caps), len(want_c)))
            errs.append(f'{head.strip()[4:]}: подпись № {j + 1} - «{caps[j] if j < len(caps) else "нет"}» вместо '
                        f'«{want_c[j] if j < len(want_c) else "нет"}»')
    # обычный текст (вне формул, подписей и пометок черновика «[уч. …]» - их содержание не сверяется): десятичных
    # чисел нет - все величины записаны формулами и сверены выше
    plain_text = '\n'.join(re.sub(r'«[^»]*»|\[уч\.[^\]]*\]', ' ', l) for _, b in secs for l in b
                            if not l.startswith(('<FigCaption>', '<TabCaption>')))
    for t in re.findall(r'\d+,\d+', plain_text):         # и «Ø7,2»: число, приклеенное к букве, тоже число
        errs.append(f'десятичное число {t} в обычном тексте пункта 3 или заключения (величина - только формулой)')
    # десятичная точка в тексте: «7.9», «(7.2 мм)» - ошибка; ссылки «п. 3.2», «§ 5.2», «рис. 5.6» (сокращение - с
    # начала слова: «мс. 7.25» - не ссылка) и номер формулы в скобках целиком «(5.1)» - нет. Формулы, подписи,
    # заголовки и таблицы 7-9 сверены выше целиком; десятичная точка в формулах - ошибка там же
    for m in re.finditer(r'(?<![\d,])\d+(?:\.\d+)+(?!\d)(?!,\d)', plain_text):   # «7.25», «5.2.1» - целиком
        before = plain_text[max(0, m.start() - 30):m.start()]
        after = plain_text[m.end():m.end() + 1]
        ref = re.search(r'(?:§|(?<!\w)(?:пп?|с|рис|табл|разд|гл)\.|(?<!\w)формул\w*)\s*$', before)
        if not ref and not (before.endswith('(') and after == ')'):
            errs.append(f'десятичная точка в тексте: …{plain_text[max(0, m.start() - 20):m.end() + 10]}…')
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
        w_ = re.match(r'^<(Fig|Tab)Caption> (\S*)', l)         # стиль подписи и её первое слово - в паре
        if w_ and w_.group(2) != {'Fig': 'Рисунок', 'Tab': 'Таблица'}[w_.group(1)]:
            errs.append(f'подпись стиля {w_.group(1)}Caption начинается со слова «{w_.group(2)}»: «{l[:50]}»')
    eqs = eq_numbers(lines)
    want = {k: v + P3_COUNT[k] for k, v in base_last().items()}
    for name, key, seq in (('рисунков', 'fig', caps['Fig']), ('таблиц', 'tab', caps['Tab']), ('формул', 'eq', eqs)):
        if seq != list(range(1, want[key] + 1)):
            errs.append(f'нумерация {name}: {seq[:3]}…{seq[-3:]} ({len(seq)} шт.), ожидались 1-{want[key]} подряд')
    npic, perr = pictures(path)
    errs += (perr + matrix_delims(path) + body_kinds(path) + p3_pictures(path) + p3_quotes(path) + caption_order(path)
             + p3_table_grid(path))
    ntab = sum(l.startswith('[ТАБЛИЦА:') for l in lines) - 1          # без таблицы титульного листа
    if npic != len(caps['Fig']):
        errs.append(f'рисунков {npic}, подписей рисунков {len(caps["Fig"])}')
    if ntab != len(caps['Tab']):
        errs.append(f'таблиц {ntab} (без титульной), подписей таблиц {len(caps["Tab"])}')
    # ссылка в тексте на каждый рисунок и таблицу - до самого объекта (рисунок - абзац над подписью, таблица - подпись)
    i3 = next(i for i, l in enumerate(lines) if l.startswith('<1> 3 '))
    import build_docx
    # объекты, ссылки на которые добавляют правки аудита (таблица А3 аудита - 8 объектов, ссылку на рисунок 4 ставит
    # правка А4): место ссылки задаёт сборка, поэтому ссылка после объекта - ошибка, а не замечание автору
    a3 = set()
    for kind, fid, old, new in build_docx.AUDIT_FIXES:
        for w_, nums in re.findall(rf'(?<!\w)(рисун|таблиц)\w*\s+({REF_LIST}\d+){REF_WHOLE}', new, re.I):
            for n_ in re.findall(r'\d+', nums):
                a3.add(('Fig' if w_.lower() == 'рисун' else 'Tab', int(n_)))
    skip = ('<FigCaption>', '<TabCaption>', '<10>', '<20>')
    for kind, word, seq in (('Fig', 'рисун', caps['Fig']), ('Tab', 'таблиц', caps['Tab'])):
        for n in seq:
            r = re.compile(rf'(?<!\w){word}\w*\s+{REF_LIST}{n}{REF_WHOLE}', re.I)
            first = next((i for i, l in enumerate(lines) if not l.startswith(skip) and r.search(l)), None)
            obj = pos[(kind, n)]
            if kind == 'Fig':          # рисунок - абзац с картинкой, подпись - сразу под ним
                if lines[obj - 1].startswith('<Picture>'):
                    obj -= 1
                else:
                    errs.append(f'рисунок {n}: подпись не сразу под абзацем с картинкой')
                    obj = next((i for i in range(obj - 1, -1, -1) if lines[i].startswith('<Picture>')), obj)
            what = f'{"рисунок" if kind == "Fig" else "таблицу"} {n}'
            if first is None:
                errs.append(f'нет ссылки в тексте на {what}')
            elif first >= obj:                  # ссылка в самом абзаце с картинкой - уже не до объекта
                fixed = (kind, n) in a3
                (errs if obj > i3 or fixed else warns).append(
                    f'первая ссылка на {what} - после самого объекта' + (
                        '' if obj > i3 else ' (ссылку ставит правка А3 - сверить место с базой автора)' if fixed
                        else ' (пункты 1-2 автора - в аудит)'))
    # пункт 3 и заключение: числа каждой формулы и строки таблиц 7-9 целиком, итоги в тексте, прочие числа текста
    s3 = '\n'.join(lines[i3:]).replace('−', '-')
    errs += p3_numbers(lines, i3, str.maketrans({**build_docx.SUB_MAP, **build_docx.SUP_MAP}) if noai else None,
                       {o.split('|')[0]: s for k_, _, o, s in build_docx.NOAI_EDITS if k_ == 'formula_end'} if noai else None)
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
            tw = text_width_cm(path)
            if tw is None:
                errs.append('полоса набора docx не определена (раздел без размеров листа и полей или колонки) - '
                            'формулы в тексте сверены с 16,50 см')
            e2, w2 = formula_widths(odt, len(math_elements(path)), tw)
            errs += e2
            warns += w2
    info = (f'{os.path.relpath(path, ROOT)}: рисунков {len(caps["Fig"])}, таблиц {len(caps["Tab"])}, формул {len(eqs)}, '
            f'пометок в п. 3: {nmarks}')
    return errs, warns, info


def pictures(path):
    """Рисунки: абзацы стиля Picture, в каждом ровно одна картинка (a:blip или v:imagedata): связь вида image на файл
    внутри docx, тип содержимого файла - image/*, сам файл - PNG или JPEG, который Pillow открывает (verify) и
    загружает; у PNG, кроме того, CRC каждого блока верна, IEND - последний блок, после него ничего нет. Картинки вне
    абзацев рисунков (в любом месте тела документа) - те же требования к файлу."""
    import io
    import zipfile
    import zlib
    from PIL import Image
    from lxml import etree
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    V = '{urn:schemas-microsoft-com:vml}'
    RN = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    CT = '{http://schemas.openxmlformats.org/package/2006/content-types}'
    IMG = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    doc = etree.fromstring(z.read('word/document.xml'))
    rels = {r.get('Id'): r for r in etree.fromstring(z.read('word/_rels/document.xml.rels'))}
    types = etree.fromstring(z.read('[Content_Types].xml'))
    over = {o.get('PartName').lstrip('/'): o.get('ContentType') for o in types.iter(CT + 'Override')}
    dflt = {d.get('Extension').lower(): d.get('ContentType') for d in types.iter(CT + 'Default')}

    def png_ok(data):
        """PNG по спецификации: подпись, блоки «длина, тип, данные, CRC» с верной CRC, IEND - последний."""
        if data[:8] != b'\x89PNG\r\n\x1a\n':
            return False
        k = 8
        while k + 12 <= len(data):
            n = int.from_bytes(data[k:k + 4], 'big')
            end = k + 12 + n
            if end > len(data) or zlib.crc32(data[k + 4:k + 8 + n]) != int.from_bytes(data[k + 8 + n:end], 'big'):
                return False
            if data[k + 4:k + 8] == b'IEND':
                return end == len(data)
            k = end
        return False

    def image_ok(rid, _cache={}):
        if rid in _cache:
            return _cache[rid]
        _cache[rid] = ok = _image_ok(rid)
        return ok

    def _image_ok(rid):
        r = rels.get(rid)
        if r is None or r.get('Type') != IMG or r.get('TargetMode') == 'External':
            return False
        t = r.get('Target')
        f = t.lstrip('/') if t.startswith('/') else 'word/' + t
        if f not in names:
            return False
        ctype = over.get(f) or dflt.get(f.rsplit('.', 1)[-1].lower(), '')
        if not ctype.startswith('image/'):
            return False
        data = z.read(f)
        try:
            with Image.open(io.BytesIO(data)) as im:          # структура (у PNG - и CRC блоков, которые читает verify)
                fmt = im.format
                im.verify()
            with Image.open(io.BytesIO(data)) as im:          # после verify() файл открывается заново: пиксели
                im.load()
        except (OSError, ValueError, SyntaxError, EOFError):
            return False
        return fmt == 'JPEG' or (fmt == 'PNG' and png_ok(data))
    good, errs = 0, []
    for k, p in enumerate(x for x in doc.iter(W + 'p')
                          if (x.find(f'{W}pPr/{W}pStyle') is not None
                              and x.find(f'{W}pPr/{W}pStyle').get(W + 'val') == 'Picture')):
        ids = [b.get(RN + 'embed') for b in p.iter(A + 'blip')] + [v.get(RN + 'id') for v in p.iter(V + 'imagedata')]
        if len(ids) == 1 and image_ok(ids[0]):          # ровно одна картинка в абзаце рисунка
            good += 1
        else:
            errs.append(f'абзац рисунка № {k + 1}: не ровно одна целая картинка PNG или JPEG со связью вида image '
                        f'({ids or "связей нет"})')
    # картинки вне абзацев рисунков (в любом абзаце и таблице тела документа) - те же требования
    body = doc.find(W + 'body')
    other = [i for el in body.iter(A + 'blip', V + 'imagedata')
             for i in [el.get(RN + 'embed') if el.tag == A + 'blip' else el.get(RN + 'id')]
             if not any(a.tag == W + 'p' and a.find(f'{W}pPr/{W}pStyle') is not None
                        and a.find(f'{W}pPr/{W}pStyle').get(W + 'val') == 'Picture' for a in el.iterancestors())]
    bad = [i for i in other if not image_ok(i)]
    if bad:
        errs.append(f'картинки вне абзацев рисунков без целого файла PNG или JPEG со связью вида image: {bad}')
    links = sum(1 for b in body.iter(A + 'blip') if b.get(RN + 'link') is not None)
    if links:
        errs.append(f'картинки с внешней ссылкой r:link: {links} - проверяется только вложенный файл')
    return good, errs


def p3_pictures(path):
    """Рисунки пункта 3 в docx - по порядку файлы figures/fig*.png (их сверяет с построенными заново figures.py --check):
    последние P3_COUNT['fig'] абзацев Picture ссылаются ровно на одну картинку, побайтно равную своему файлу."""
    import glob
    import zipfile
    from lxml import etree
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    RN = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
    z = zipfile.ZipFile(path)
    doc = etree.fromstring(z.read('word/document.xml'))
    rels = {r.get('Id'): r.get('Target') for r in etree.fromstring(z.read('word/_rels/document.xml.rels'))}
    pics = [x for x in doc.iter(W + 'p') if x.find(f'{W}pPr/{W}pStyle') is not None
            and x.find(f'{W}pPr/{W}pStyle').get(W + 'val') == 'Picture']
    files = sorted(glob.glob(os.path.join(ROOT, 'figures', 'fig*.png')))
    n = P3_COUNT['fig']
    if len(files) != n or len(pics) < n:
        return [f'рисунков пункта 3: файлов в figures/ {len(files)}, абзацев рисунков {len(pics)}, нужно {n}']
    errs = []
    V = '{urn:schemas-microsoft-com:vml}'
    for k, (p, f) in enumerate(zip(pics[-n:], files), 1):         # обе формы картинки: a:blip и v:imagedata
        ids = [b.get(RN + 'embed') for b in p.iter(A + 'blip')] + [v.get(RN + 'id') for v in p.iter(V + 'imagedata')]
        t = rels.get(ids[0], '') if len(ids) == 1 else ''
        part = t.lstrip('/') if t.startswith('/') else 'word/' + t
        if len(ids) != 1 or part not in z.namelist() or z.read(part) != open(f, 'rb').read():
            errs.append(f'рисунок пункта 3 № {k}: картинка в docx не равна {os.path.relpath(f, ROOT)}')
    return errs


def p3_quotes(path):
    """Пункт 3 и заключение (от заголовка 1-го уровня «3 …» до «Список…»): в обычном тексте (узлы w:t, в том числе в
    таблицах) нет кавычек «…» с цифрами. Дамп пишет формулу Word в «…», и числовая формула, замененная обычным текстом,
    выглядела бы в дампе так же; кавычки без цифр («≈» в соглашении п. 3.1) - допустимы. -> список ошибок."""
    import zipfile
    from lxml import etree
    from dump_docx import q, style_of
    body = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml')).find(q('w:body'))
    on, seen, errs = False, False, []
    for el in body:
        if el.tag == q('w:p') and style_of(el) == '1':
            t = ''.join(x.text or '' for x in el.iter(q('w:t')))
            on = t.startswith('3 ') or (on and not t.startswith('Список'))
            seen |= on
        if not on:
            continue
        for p in ([el] if el.tag == q('w:p') else el.iter(q('w:p'))):
            t = re.sub(r'\[уч\.[^\]]*\]', '', ''.join(x.text or '' for x in p.iter(q('w:t'))))
            errs += [f'обычный текст «{m}» с цифрами в пункте 3 или заключении: формула должна быть объектом Word'
                     for m in re.findall(r'«([^»]*\d[^»]*)»', t)]
    return errs if seen else ['не найден заголовок 1-го уровня «3 …»: кавычки пункта 3 не проверены']


def caption_order(path):
    """Подпись рисунка - следующий элемент тела документа после абзаца с картинкой; подпись таблицы - элемент тела
    прямо перед таблицей данных (не формульной: сетка не 8555 + 800). По XML: дамп не показывает пустые абзацы Spacer,
    и пустой абзац между объектом и подписью в нём не виден. -> список ошибок."""
    import zipfile
    from lxml import etree
    from dump_docx import q, style_of
    els = list(etree.fromstring(zipfile.ZipFile(path).read('word/document.xml')).find(q('w:body')))
    errs = []
    for i, el in enumerate(els):
        if el.tag == q('w:p') and style_of(el) == 'FigCaption':
            prev = els[i - 1] if i else None
            if prev is None or prev.tag != q('w:p') or style_of(prev) != 'Picture':
                t = ''.join(x.text or '' for x in el.iter(q('w:t')))[:30]
                errs.append(f'подпись «{t}» - не следующий элемент после абзаца с картинкой')
        if el.tag == q('w:p') and style_of(el) == 'TabCaption':
            nxt = els[i + 1] if i + 1 < len(els) else None
            grid = ([g.get(q('w:w')) for g in nxt.iterfind(f"{q('w:tblGrid')}/{q('w:gridCol')}")]
                    if nxt is not None and nxt.tag == q('w:tbl') else None)
            if grid is None or grid == ['8555', '800']:          # 8555 + 800 - формульная таблица (как в дампе)
                t = ''.join(x.text or '' for x in el.iter(q('w:t')))[:30]
                errs.append(f'подпись «{t}» - не прямо над таблицей данных')
    return errs


def p3_table_grid(path):
    """Таблицы пункта 3 (последние P3_COUNT['tab'] подписей таблиц, таблица - сразу под подписью): нет объединённых
    ячеек (w:gridSpan, w:vMerge, w:hMerge) и пропусков сетки (w:gridBefore, w:gridAfter), в каждой строке столько
    ячеек, сколько столбцов сетки. Дамп объединения не показывает. -> список ошибок."""
    import zipfile
    from lxml import etree
    from dump_docx import q, style_of
    els = list(etree.fromstring(zipfile.ZipFile(path).read('word/document.xml')).find(q('w:body')))
    caps = [i for i, el in enumerate(els) if el.tag == q('w:p') and style_of(el) == 'TabCaption']
    n = P3_COUNT['tab']
    if len(caps) < n:
        return [f'подписей таблиц {len(caps)}, а таблиц пункта 3 - {n}']
    errs = []
    for i in caps[-n:]:
        name = ' '.join(''.join(x.text or '' for x in els[i].iter(q('w:t'))).split()[:2])     # «Таблица N»
        tbl = els[i + 1] if i + 1 < len(els) else None
        if tbl is None or tbl.tag != q('w:tbl'):
            errs.append(f'{name}: под подписью нет таблицы - сетка не проверена')
            continue
        grid = len(tbl.findall(f"{q('w:tblGrid')}/{q('w:gridCol')}"))
        for k, tr in enumerate(tbl.findall(q('w:tr')), 1):
            tcs = tr.findall(q('w:tc'))
            merged = sorted({t for tc in tcs for t in ('gridSpan', 'vMerge', 'hMerge')
                             if tc.find(f"{q('w:tcPr')}/{q('w:' + t)}") is not None})
            skips = [t for t in ('gridBefore', 'gridAfter') if tr.find(f"{q('w:trPr')}/{q('w:' + t)}") is not None]
            if len(tcs) != grid or merged or skips:
                errs.append(f'{name}: строка {k} - ячеек {len(tcs)} при {grid} столбцах сетки'
                            + (f', объединение {merged}' if merged else '') + (f', пропуск сетки {skips}' if skips else ''))
    return errs


REVISIONS = ('ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart',
             'moveToRangeEnd', 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'trPrChange',
             'tcPrChange', 'tblGridChange', 'numberingChange', 'cellIns', 'cellDel', 'cellMerge',
             'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd',
             'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart',
             'customXmlMoveToRangeEnd')     # все элементы регистрации изменений WordprocessingML


def fields_of(root):
    """Поля Word в части документа по порядку: [(вид - первое слово инструкции, инструкция, внутри поля TOC)].
    Инструкция собирается из всех w:instrText между fldChar begin и separate (или end), вложенные поля - стеком;
    w:fldSimple - по w:instr. Непарные маркеры и незакрытые поля - отдельные виды в скобках."""
    from dump_docx import q
    stack, out = [], []

    def done(instr, inside):
        out.append(((instr.split() or [''])[0].upper(), instr.strip(), inside))
    for e in root.iter(q('w:fldChar'), q('w:instrText'), q('w:fldSimple')):
        if e.tag == q('w:fldSimple'):
            done(e.get(q('w:instr')) or '', any(s['kind'] == 'TOC' for s in stack))
        elif e.tag == q('w:instrText'):
            if stack and stack[-1]['kind'] is None:
                stack[-1]['instr'] += e.text or ''
            else:
                out.append(('(инструкция вне поля)', e.text or '', False))
        else:
            t = e.get(q('w:fldCharType'))
            if t == 'begin':
                stack.append({'instr': '', 'kind': None})
            elif t == 'separate' and stack and stack[-1]['kind'] is None:
                stack[-1]['kind'] = (stack[-1]['instr'].split() or [''])[0].upper()
                done(stack[-1]['instr'], any(s['kind'] == 'TOC' for s in stack[:-1]))
            elif t == 'end' and stack:
                top = stack.pop()
                if top['kind'] is None:
                    done(top['instr'], any(s['kind'] == 'TOC' for s in stack))
            else:
                out.append(('(непарный маркер поля)', t or '', False))
    return out + [('(незакрытое поле)', s['instr'], False) for s in stack]


def body_kinds(path):
    """То, что дамп показал бы не так, как видит читатель. В теле документа (w:body в word/document.xml) - только
    абзацы, таблицы и параметры раздела (w:sectPr). Ни в одной части word/*.xml пакета (тело, стили, нумерация, сноски,
    колонтитулы, настройки) нет: скрытия (w:vanish, w:specVanish, w:hidden у строки таблицы; с явным значением
    «выключено» - не скрытие), регистрации изменений (все элементы REVISIONS), надписей (w:txbxContent), вложенных
    документов (w:altChunk), объектов OLE (w:object), элементов управления содержимым (w:sdt), оболочек w:customXml. В
    тексте нет ссылок на сноски и комментариев. Уровень структуры (w:outlineLvl) - только у абзацев стилей 1 и 2: у
    других абзацев тела его нет ни прямо, ни через стиль (с наследованием w:basedOn). В формульных таблицах (сетка
    8555 + 800) в каждой строке ровно две ячейки. Поля (вид - первое слово собранной инструкции): в document.xml - не
    больше одного поля TOC и поля PAGEREF только внутри него, на существующие закладки; в колонтитулах (части по связям
    header и footer) - только PAGE; в других частях полей нет; непарных маркеров и незакрытых полей нет. Место и
    результат полей не сверяются. -> список ошибок."""
    import zipfile
    from collections import Counter
    from lxml import etree
    from dump_docx import q
    z = zipfile.ZipFile(path)
    doc = etree.fromstring(z.read('word/document.xml'))
    body = doc.find(q('w:body'))
    other = Counter(etree.QName(e).localname for e in body if e.tag not in (q('w:p'), q('w:tbl'), q('w:sectPr')))
    errs = [f'в теле документа блоки, которых не видит дамп: {dict(other)}'] if other else []
    toggles = [q('w:vanish'), q('w:specVanish'), q('w:hidden')]
    special = toggles + [q('w:' + t) for t in REVISIONS + ('txbxContent', 'altChunk', 'object', 'sdt', 'customXml')]
    notes = [q('w:' + t) for t in ('footnoteReference', 'endnoteReference', 'commentReference', 'commentRangeStart')]

    def counts(e):
        if e.tag == q('w:hidden') and e.getparent().tag != q('w:trPr'):
            return False                              # w:hidden стиля - скрытие из списка стилей, не текста
        return not (e.tag in toggles and (e.get(q('w:val')) or '').lower() in ('0', 'false', 'off'))
    rels = etree.fromstring(z.read('word/_rels/document.xml.rels'))
    hf = {'word/' + (r.get('Target') or '').lstrip('/').removeprefix('word/') for r in rels
          if (r.get('Type') or '').endswith(('/header', '/footer'))}
    for n in sorted(n for n in z.namelist() if n.startswith('word/') and n.endswith('.xml') and '/_rels/' not in n):
        root = doc if n == 'word/document.xml' else etree.fromstring(z.read(n))
        found = Counter(etree.QName(e).localname for e in root.iter(*special) if counts(e))
        if found:
            errs.append(f'{n}: скрытие, исправления или оболочки, которые дамп показывает не так, как видит '
                        f'читатель: {dict(found)}')
        fields = fields_of(root)
        if n == 'word/document.xml':
            refs = Counter(etree.QName(e).localname for e in root.iter(*notes))
            if refs:
                errs.append(f'в тексте ссылки на сноски или комментарии (их текст дамп не показывает): {dict(refs)}')
            marks = {b.get(q('w:name')) for b in root.iter(q('w:bookmarkStart'))}
            bad = [f for f in fields if not ((f[0] == 'TOC' and not f[2]) or (
                f[0] == 'PAGEREF' and f[2] and len(f[1].split()) > 1 and f[1].split()[1] in marks))]
            ntoc = sum(f[0] == 'TOC' for f in fields)
            if ntoc != 1:
                errs.append(f'{n}: полей TOC {ntoc}, нужно ровно одно (содержание обновляется по F9 перед сдачей)')
        elif n in hf:
            bad = [f for f in fields if f[0] != 'PAGE']
        else:
            bad = fields
        if bad:
            errs.append(f'{n}: поля вне правила (в тексте - одно поле TOC и PAGEREF внутри него на существующие '
                        f'закладки, в колонтитулах - PAGE): {[(f[0], f[1][:40]) for f in bad[:3]]}, всего {len(bad)} - '
                        f'дамп показывает сохранённый результат поля, а Word его пересчитает')
    # уровень структуры: заголовок для дампа и проверок - абзац стиля 1 или 2
    sty = etree.fromstring(z.read('word/styles.xml'))
    st = {s.get(q('w:styleId')): s for s in sty.iter(q('w:style'))}

    def outline(sid, seen=()):
        s = st.get(sid)
        if s is None or sid in seen:
            return None
        o = s.find(f"{q('w:pPr')}/{q('w:outlineLvl')}")
        if o is not None:
            return o.get(q('w:val'))
        b = s.find(q('w:basedOn'))
        return outline(b.get(q('w:val')), seen + (sid,)) if b is not None else None
    default = next((s.get(q('w:styleId')) for s in sty.iter(q('w:style'))
                    if s.get(q('w:type')) == 'paragraph' and s.get(q('w:default')) in ('1', 'true')), None)
    lvl = Counter()
    for p in body.iter(q('w:p')):
        ps = p.find(f"{q('w:pPr')}/{q('w:pStyle')}")
        sid = ps.get(q('w:val')) if ps is not None else default
        o = p.find(f"{q('w:pPr')}/{q('w:outlineLvl')}")
        v = o.get(q('w:val')) if o is not None else outline(sid)
        if v not in (None, '9') and sid not in ('1', '2'):
            lvl[sid or '(без стиля)'] += 1
    if lvl:
        errs.append(f'абзацы с уровнем структуры вне стилей 1 и 2 (дамп не считает их заголовками): {dict(lvl)}')
    rows = sum(1 for tb in body.iter(q('w:tbl'))
               if [g.get(q('w:w')) for g in tb.iterfind(f"{q('w:tblGrid')}/{q('w:gridCol')}")] == ['8555', '800']
               for tr in tb.findall(q('w:tr')) if len(tr.findall(q('w:tc'))) != 2)
    if rows:
        errs.append(f'строк формульных таблиц не из двух ячеек: {rows} (дамп читает первые две)')
    return errs


def matrix_delims(path):
    """Матрицы формул Word - в круглых скобках по умолчанию, как у автора (m:d без m:begChr/m:endChr вокруг m:m);
    дамп пишет любую матрицу как [[…]], поэтому скобки проверяются по XML. -> список ошибок."""
    import zipfile
    from lxml import etree
    from dump_docx import q, NS
    doc = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    bad = 0
    for mm in doc.iter(q('m:m')):
        e, d = mm.getparent(), mm.getparent().getparent()
        if e.tag != q('m:e') or d is None or d.tag != q('m:d') or len(d.findall('m:e', NS)) != 1:
            bad += 1
            continue
        chars = [(d.find(f'm:dPr/m:{ch}', NS), want) for ch, want in (('begChr', '('), ('endChr', ')'))]
        bad += any(x is not None and x.get(q('m:val')) != want for x, want in chars)
    return [f'матриц не в круглых скобках: {bad}'] if bad else []


def math_elements(path):
    """Все формулы Word документа по порядку (m:oMath верхнего уровня), включая формулы внутри абзацев текста."""
    import zipfile
    from lxml import etree
    from dump_docx import q
    doc = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    return [el for el in doc.iter(q('m:oMath')) if not any(a.tag == q('m:oMath') for a in el.iterancestors())]


def math_objects(path):
    """Линейная запись всех формул Word документа по порядку."""
    from dump_docx import math_text
    return [math_text(el) for el in math_elements(path)]


def canon(el, tail=None):
    """Канонический XML формулы без служебных атрибутов rsid: разделители, свойства и текст - все. tail - знак, который
    правка formula_end дописала в конец формулы: последний m:r с этим текстом перед сравнением убирается."""
    import copy
    from lxml import etree
    from dump_docx import q
    el = copy.deepcopy(el)
    if tail is not None and len(el) and el[-1].tag == q('m:r') and ''.join(el[-1].itertext()) == tail:
        el.remove(el[-1])
    for x in el.iter():
        for a in [a for a in x.attrib if 'rsid' in a.lower()]:
            del x.attrib[a]
    return etree.tostring(el, method='c14n', exclusive=True)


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
    # все объекты формул по порядку, в том числе формулы в абзацах текста, - канонический XML (разделители матриц и
    # свойства формул тоже); допускается только знак правки formula_end в конце формулы с её началом выражения
    from dump_docx import math_text
    starts = {old.split('|')[1]: new for kind, _, old, new in build_docx.NOAI_EDITS if kind == 'formula_end'}
    ea, eb = math_elements(final), math_elements(noai)
    if len(ea) != len(eb):
        errs.append(f'формул Word в чистовике {len(ea)}, в варианте «без ИИ» {len(eb)}')
    for x, y in zip(ea, eb):
        tx, ty = math_text(x), math_text(y)
        sign = next((s for st, s in starts.items() if tx.startswith(st) and ty == tx + s), None)
        if canon(x) != canon(y, sign):
            errs.append(f'формула Word варианта «без ИИ» отличается от чистовика: «{tx[:60]}» / «{ty[:60]}»')
            break
    # десятичные числа обычного текста (вне формул и таблиц) по порядку, со знаком: правки «без ИИ» их не меняют.
    # Текст берётся по структуре Word (узлы w:t абзацев вне таблиц; формулы - m:t, в него не входят), а не по дампу:
    # в дампе «…» - и формула, и обычные кавычки
    def text_numbers(path):
        import zipfile
        from lxml import etree
        from dump_docx import q
        doc = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
        out = []
        for p in doc.iter(q('w:p')):
            if any(a.tag == q('w:tbl') for a in p.iterancestors()):
                continue
            t = ''.join(x.text or '' if x.tag == q('w:t') else ' ' for x in p.iter(
                q('w:t'), q('w:tab'), q('w:br'), q('w:cr'), q('w:ptab'), q('w:sym'), q('m:oMath'), q('w:drawing'),
                q('w:pict'))).translate(plain).replace('−', '-')
            out += re.findall(r'(?<![\d,])-?\d+,\d+', t)      # проза: «-0,125» - отрицательное и после слова
        return out
    na, nb = text_numbers(final), text_numbers(noai)
    if na != nb:
        k = next((i for i, (x, y) in enumerate(zip(na, nb)) if x != y), min(len(na), len(nb)))
        errs.append(f'десятичные числа текста варианта «без ИИ» отличаются от чистовика ({len(na)} и {len(nb)}), '
                    f'первое отличие № {k + 1}: {na[k] if k < len(na) else "нет"} / {nb[k] if k < len(nb) else "нет"}')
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
