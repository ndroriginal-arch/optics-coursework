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
         NOAI: os.path.join(ROOT, 'output', 'без_ИИ_дамп.txt')}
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


def p3_keys():
    """Ключевые числа пункта 3: (что, начало выражения или строки, число со знаком, продолжение после числа). Число
    ищется в той же строке дампа после начала выражения; перед ним не должно быть цифры, запятой или минуса."""
    p3 = RES['p3']
    dia, ex, en, sec = p3['diaphragms'], p3['exit'], p3['entrance'], p3['second_ray']
    rl = sec['ray']['rows'][-1]
    L3 = dia[2]['L']
    k = [(f'(α1max){i + 1}', f'(α_{{1max}})_{{{i + 1}}}=', sv(dia[i]['alpha_max'], 6), ' рад') for i in range(3)]
    k += [
        ('L3 в (33)', 'L_{3}≈', '[[%s, %s], [%s, %s]]' % tuple(sv(x, 6) for row in L3 for x in row), ''),
        ("S'P' матричным методом", "S_{P'}^{'}=P'=", sv(ex['S_P_prime'], 3), ' мм'),
        ('βОР2', 'β_{ОР2}=(1)/(', sv(ex['beta_op2'], 6), ''),
        ("D' матричным методом", "D'=β_{ОР2}D_{АД}=", sv(ex['D_prime'], 3), ' мм'),
        ('β1 второго луча', 'β_{1}=-(y_{1})/(S_{1})=', sv(sec['beta1'], 6), ' рад'),
        ('H3 второго луча', "S_{P'}^{'}=(H_{3})/(β_{3}^{'})=(", sv(rl['h'], 6), ')/('),
        ("β'3 второго луча", "S_{P'}^{'}=(H_{3})/(β_{3}^{'})=(", sv(rl['a'], 6), ')='),
        ("S'P' вторым лучом", "S_{P'}^{'}=(H_{3})/(β_{3}^{'})=(", sv(sec['S_P_prime'], 3), ' мм'),
        ('βОР вторым лучом', 'β_{ОР}=(n_{1}β_{1})/(', sv(sec['beta_op'], 6), ''),
        ("D' вторым лучом", "D'=β_{ОР}D=", sv(sec['D_prime'], 3), ' мм'),
        ('D входного зрачка', 'D=(D_{АД})/(β_{ОР1})=', sv(en['D'], 3), ' мм'),
        ("y' в заключении", "y'=", sv(RES['p2']['y_prime'], 3), ' мм'),
    ]
    # строки таблицы 9: оба метода
    for name, a, b, n in (("«S_{P}», мм", en['S_P'], sec['S_P'], 3), ('«D», мм', en['D'], sec['D'], 3),
                          ("«S_{P'}^{'}», мм", ex['S_P_prime'], sec['S_P_prime'], 3),
                          ('«β_{ОР}»', ex['beta_op'], sec['beta_op'], 3), ("«D'», мм", ex['D_prime'], sec['D_prime'], 3)):
        k.append((f'таблица 9: {name}', f'  | {name} | ', f'{sv(a, n)} | {sv(b, n)}', ' |'))
    # строки таблицы 7: матричный метод для трёх оправ
    for i in range(3):
        L, d = dia[i]['L'], dia[i]
        k.append((f'таблица 7: оправа {i + 1}', f'  | {i + 1}-й поверхности | ',
                  ' | '.join([sv(L[0][0], 6), sv(L[0][1], 6), sv(d['LR'], 6), sv(d['alpha_max'], 6)]), ' |'))
    return k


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
    npic = sum(l.startswith('<Picture>') for l in lines)
    ntab = sum(l.startswith('[ТАБЛИЦА:') for l in lines) - 1          # без таблицы титульного листа
    if npic != len(caps['Fig']):
        errs.append(f'рисунков {npic}, подписей рисунков {len(caps["Fig"])}')
    if ntab != len(caps['Tab']):
        errs.append(f'таблиц {ntab} (без титульной), подписей таблиц {len(caps["Tab"])}')
    # ссылка в тексте на каждый рисунок и таблицу - до самого объекта (рисунок - абзац над подписью, таблица - подпись)
    i3 = next(i for i, l in enumerate(lines) if l.startswith('<1> 3 '))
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
                (errs if obj > i3 else warns).append(f'первая ссылка на {what} - после самого объекта'
                                                     + ('' if obj > i3 else ' (пункты 1-2 автора - в аудит)'))
    # пункт 3: ключевые числа со знаком в своём выражении
    s3 = '\n'.join(lines[i3:]).replace('−', '-')
    for what, start, val, end in p3_keys():
        rx = re.escape(start) + r'[^\n]*?(?<![\d,\-])' + re.escape(val) + re.escape(end)
        if not re.search(rx, s3):
            errs.append(f'в пункте 3 нет числа {what} = {val} после «{start.strip()}»')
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
    a, b = objs(final), objs(noai)
    if a == b:
        return []
    k = next((i for i, (x, y) in enumerate(zip(a, b)) if x != y), min(len(a), len(b)))
    return [f'формулы и таблицы варианта «без ИИ» отличаются от чистовика ({len(a)} и {len(b)} строк), первое отличие: '
            f'«{(a[k] if k < len(a) else "")[:80]}» / «{(b[k] if k < len(b) else "")[:80]}»']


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
    print('итог: ошибок', total)
    return 1 if total else 0


if __name__ == '__main__':
    raise SystemExit(main())
