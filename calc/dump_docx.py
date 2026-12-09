# -*- coding: utf-8 -*-
"""Текстовый дамп docx по порядку тела документа: абзацы (стиль, текст с формулами в линейной записи), таблицы, рисунки.

python calc/dump_docx.py <файл.docx> [выход.txt]
Строки титульного листа с фамилией и группой студента выводятся со значением «[скрыто]» (дампы получают рецензенты).
Формулы Word выводятся в «ёлочках» линейной записью: дробь (a)/(b), индекс x_{i}, степень x^{'}, матрица [[a, b], [c, d]].
Строка обычной таблицы - ячейки через « | », абзацы ячейки через « / »; знак «|» в тексте ячейки выводится как «¦»
(граница ячеек однозначна).
Нужен ревьюерам (Codex, Antigravity) и проверке calc/check_docx.py.
"""
import sys
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
NS = {'w': W, 'm': M}


def q(tag):
    p, t = tag.split(':')
    return '{%s}%s' % (NS[p], t)


def math_text(el):
    tag = etree.QName(el).localname

    def sub(name):
        x = el.find('m:' + name, NS)
        return ''.join(math_text(c) for c in x) if x is not None else ''

    if tag == 't':
        return el.text or ''
    if tag == 'f':
        return '(' + sub('num') + ')/(' + sub('den') + ')'
    if tag == 'sSub':
        return sub('e') + '_{' + sub('sub') + '}'
    if tag == 'sSup':
        return sub('e') + '^{' + sub('sup') + '}'
    if tag == 'sSubSup':
        return sub('e') + '_{' + sub('sub') + '}^{' + sub('sup') + '}'
    if tag == 'rad':
        return 'sqrt(' + sub('e') + ')'
    if tag == 'm':
        rows = []
        for mr in el.findall('m:mr', NS):
            rows.append('[' + ', '.join(''.join(math_text(c) for c in e) for e in mr.findall('m:e', NS)) + ']')
        return '[' + ', '.join(rows) + ']'
    if tag == 'd':
        inner = ', '.join(''.join(math_text(c) for c in e) for e in el.findall('m:e', NS))
        if len(el.findall('m:e', NS)) == 1 and el.find('m:e/m:m', NS) is not None:
            return inner
        return '(' + inner + ')'
    if tag.endswith('Pr'):
        return ''
    if tag == 'nary':
        pr = el.find('m:naryPr/m:chr', NS)
        c = pr.get(q('m:val')) if pr is not None else '∫'
        return c + '_{' + sub('sub') + '}^{' + sub('sup') + '}' + sub('e')
    if tag in ('groupChr', 'acc'):
        # знак над (под) выражением: стрелка обратного хода в п. 1.2 автора - groupChr «←»
        pr = el.find('m:%sPr/m:chr' % tag, NS)
        c = pr.get(q('m:val')) if pr is not None else ('⏟' if tag == 'groupChr' else '^')
        return 'над{' + c + '}(' + sub('e') + ')'
    return ''.join(math_text(c) for c in el)


def para_text(p):
    out = []
    for el in p.iter():
        tag = el.tag
        if tag == q('w:t'):
            out.append(el.text or '')
        elif tag == q('w:tab'):
            out.append('\t')
        elif tag == q('w:br') and el.get(q('w:type')) == 'page':
            out.append('[РАЗРЫВ СТРАНИЦЫ]')
        elif tag in (q('w:br'), q('w:cr')):
            out.append(' ')
        elif tag == q('m:oMath'):
            par, nested = el.getparent(), False
            while par is not None and par is not p:
                if par.tag == q('m:oMath'):
                    nested = True
                    break
                par = par.getparent()
            if not nested:
                out.append('«' + math_text(el) + '»')
        elif tag in (q('w:drawing'), q('w:pict'), q('w:object')):
            out.append('[РИСУНОК]')
    return ''.join(out)


def style_of(p):
    s = p.find('w:pPr/w:pStyle', NS)
    return s.get(q('w:val')) if s is not None else ''


def dump(path):
    z = zipfile.ZipFile(path)
    doc = etree.fromstring(z.read('word/document.xml'))
    body = doc.find('w:body', NS)
    lines = []
    for el in body:
        tag = etree.QName(el).localname
        if tag == 'p':
            st = style_of(el)
            t = para_text(el)
            if st in ('Spacer',) and not t.strip():
                continue
            lines.append((f'<{st}> ' if st else '') + t)
        elif tag == 'tbl':
            rows = el.findall('w:tr', NS)
            grid = [g.get(q('w:w')) for g in el.find('w:tblGrid', NS)]
            if grid == ['8555', '800']:
                for r in rows:
                    cells = r.findall('w:tc', NS)
                    lines.append('    ФОРМУЛА: ' + ' '.join(para_text(p) for p in cells[0].findall('.//w:p', NS)) +
                                 '   ' + ''.join(para_text(p) for p in cells[1].findall('.//w:p', NS)))
            else:
                lines.append(f'[ТАБЛИЦА: {len(rows)} строк]')
                for r in rows:
                    cells = r.findall('w:tc', NS)
                    lines.append('  | ' + ' | '.join(' / '.join(para_text(p).replace('|', '¦')
                                                                for p in c.findall('.//w:p', NS))
                                                     for c in cells) + ' |')
    return lines


# строки титульного листа с личными данными студента: в файлах дампов, которые получают рецензенты и git, значения скрыты
PERSONAL = ('  | Выполнил студент |', '  | Группа |')


def masked(lines):
    """Дамп для файла: значения строк PERSONAL (фамилия, группа) заменены на «[скрыто]»."""
    return [l.rsplit(' | ', 1)[0] + ' | [скрыто] |' if l.startswith(PERSONAL) else l for l in lines]


def write(path, out):
    """Дамп документа path в файл out (личные данные скрыты)."""
    open(out, 'w', encoding='utf-8', newline='\n').write('\n'.join(masked(dump(path))) + '\n')


def main():
    lines = masked(dump(sys.argv[1]))
    text = '\n'.join(lines) + '\n'
    if len(sys.argv) > 2:
        open(sys.argv[2], 'w', encoding='utf-8').write(text)
    else:
        sys.stdout.write(text)


if __name__ == '__main__':
    main()
