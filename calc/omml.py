# -*- coding: utf-8 -*-
"""Формулы Word (OMML) из краткой записи в стиле LaTeX - как в формулах пунктов 1-2 (шрифт Cambria Math).

Запись:
  a_{..}  a^{..}  a_{..}^{..}    индексы (основа - предыдущий символ или группа)
  \\f{числ}{знам}                  дробь
  \\m{a & b \\\\ c & d}             матрица в круглых скобках
  \\p{...}                        группа в круглых скобках (может быть основой индекса)
  \\t{...}                        прямой (обычный) текст: единицы, пояснения, пробелы
  {...}                          группировка без скобок
Кириллица в формуле выводится прямым шрифтом (индексы «АД», «ор», «св», единицы), латиница и греческие - курсивом.
"""
import re
from lxml import etree

M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
CYR = re.compile(r'[А-Яа-яЁё]')


def m(tag):
    return '{%s}%s' % (M_NS, tag)


def w(tag):
    return '{%s}%s' % (W_NS, tag)


def _wrpr():
    rp = etree.Element(w('rPr'))
    f = etree.SubElement(rp, w('rFonts'))
    f.set(w('ascii'), 'Cambria Math')
    f.set(w('hAnsi'), 'Cambria Math')
    return rp


def _ctrl():
    c = etree.Element(m('ctrlPr'))
    c.append(_wrpr())
    return c


def run(text, plain=False):
    r = etree.Element(m('r'))
    if plain:
        mrp = etree.SubElement(r, m('rPr'))
        etree.SubElement(mrp, m('sty')).set(m('val'), 'p')
    r.append(_wrpr())
    t = etree.SubElement(r, m('t'))
    t.text = text
    if text != text.strip() or '  ' in text:
        t.set('{%s}space' % XML_NS, 'preserve')
    return r


def _wrap(tag, items):
    e = etree.Element(m(tag))
    for it in items:
        e.append(it)
    return e


def _pr(tag, extra=None):
    p = etree.Element(m(tag))
    for x in extra or []:
        p.append(x)
    p.append(_ctrl())
    return p


def frac(num, den):
    f = etree.Element(m('f'))
    f.append(_pr('fPr'))
    f.append(_wrap('num', num))
    f.append(_wrap('den', den))
    return f


def ssub(base, sub):
    e = etree.Element(m('sSub'))
    e.append(_pr('sSubPr'))
    e.append(_wrap('e', base))
    e.append(_wrap('sub', sub))
    return e


def ssup(base, sup):
    e = etree.Element(m('sSup'))
    e.append(_pr('sSupPr'))
    e.append(_wrap('e', base))
    e.append(_wrap('sup', sup))
    return e


def ssubsup(base, sub, sup):
    e = etree.Element(m('sSubSup'))
    e.append(_pr('sSubSupPr'))
    e.append(_wrap('e', base))
    e.append(_wrap('sub', sub))
    e.append(_wrap('sup', sup))
    return e


def delim(inner, beg='(', end=')'):
    d = etree.Element(m('d'))
    extra = []
    if beg != '(':
        b = etree.Element(m('begChr'))
        b.set(m('val'), beg)
        extra.append(b)
    if end != ')':
        b = etree.Element(m('endChr'))
        b.set(m('val'), end)
        extra.append(b)
    d.append(_pr('dPr', extra))
    d.append(_wrap('e', inner))
    return d


def matrix(rows):
    mm = etree.Element(m('m'))
    mpr = etree.SubElement(mm, m('mPr'))
    etree.SubElement(mpr, m('rSpRule')).set(m('val'), '2')
    mcs = etree.SubElement(mpr, m('mcs'))
    mc = etree.SubElement(mcs, m('mc'))
    mcpr = etree.SubElement(mc, m('mcPr'))
    etree.SubElement(mcpr, m('count')).set(m('val'), str(len(rows[0])))
    etree.SubElement(mcpr, m('mcJc')).set(m('val'), 'center')
    mpr.append(_ctrl())
    for row in rows:
        mr = etree.SubElement(mm, m('mr'))
        for cell in row:
            mr.append(_wrap('e', cell))
    return delim([mm])


# ---------------------------------------------------------------- разбор записи
class _P:
    def __init__(self, s):
        self.s, self.i = s, 0

    def peek(self):
        return self.s[self.i] if self.i < len(self.s) else ''

    def group(self):
        """Содержимое {...} (с учётом вложенности) - строка."""
        assert self.peek() == '{', f'ожидалась {{ в позиции {self.i}: {self.s}'
        depth, j = 0, self.i
        while j < len(self.s):
            c = self.s[j]
            if c == '\\' and j + 1 < len(self.s):
                j += 2
                continue
            if c == '{':
                depth += 1
            elif c == '}':
                depth -= 1
                if depth == 0:
                    g = self.s[self.i + 1:j]
                    self.i = j + 1
                    return g
            j += 1
        raise ValueError('нет закрывающей } : ' + self.s)

    def script_arg(self):
        if self.peek() == '{':
            return parse(self.group())
        c = self.peek()
        self.i += 1
        return parse(c)


def _flush(buf, out):
    if not buf:
        return
    text = ''.join(buf)
    buf.clear()
    # кириллица - прямым шрифтом, остальное - курсивом (как пишет Word)
    for part in re.split(r'([А-Яа-яЁё]+)', text):
        if part:
            out.append(run(part, plain=bool(CYR.search(part))))


def _split_base(out):
    """Отделить основу индекса: последний элемент или последний символ последнего текстового фрагмента."""
    last = out.pop()
    if last.tag == m('r'):
        t = last.find(m('t'))
        txt = t.text
        if len(txt) > 1:
            t.text = txt[:-1]
            out.append(last)
            plain = last.find(m('rPr')) is not None
            return [run(txt[-1], plain=plain)]
    return [last]


def parse(s):
    """Строка записи -> список элементов OMML."""
    p = _P(s)
    out, buf = [], []
    while p.i < len(p.s):
        c = p.peek()
        if c == '\\':
            cmd = p.s[p.i + 1]
            p.i += 2
            _flush(buf, out)
            if cmd == 'f':
                num = parse(p.group())
                den = parse(p.group())
                out.append(frac(num, den))
            elif cmd == 'm':
                body = p.group()
                rows = [[parse(cell.strip()) for cell in row.split('&')] for row in re.split(r'\\\\', body)]
                out.append(matrix(rows))
            elif cmd == 'p':
                out.append(delim(parse(p.group())))
            elif cmd == 't':
                out.append(run(p.group(), plain=True))
            else:
                raise ValueError(f'неизвестная команда \\{cmd} в {s}')
        elif c in '_^':
            _flush(buf, out)
            base = _split_base(out)
            p.i += 1
            a = p.script_arg()
            if c == '_' and p.peek() == '^':
                p.i += 1
                b = p.script_arg()
                out.append(ssubsup(base, a, b))
            elif c == '^' and p.peek() == '_':
                p.i += 1
                b = p.script_arg()
                out.append(ssubsup(base, b, a))
            elif c == '_':
                out.append(ssub(base, a))
            else:
                out.append(ssup(base, a))
        elif c == '{':
            _flush(buf, out)
            out.extend(parse(p.group()))
        else:
            buf.append(c)
            p.i += 1
    _flush(buf, out)
    return out


def omath(s):
    """Встроенная формула m:oMath."""
    return _wrap('oMath', parse(s))


def omath_para(s, jc='center'):
    """Выключная формула m:oMathPara с выравниванием (как в ячейке формулы пунктов 1-2)."""
    op = etree.Element(m('oMathPara'))
    pr = etree.SubElement(op, m('oMathParaPr'))
    etree.SubElement(pr, m('jc')).set(m('val'), jc)
    op.append(omath(s))
    return op


def linear(s):
    """Плоский текст формулы - для проверок и дампа."""
    return ''.join(t.text or '' for t in omath(s).iter(m('t')))
