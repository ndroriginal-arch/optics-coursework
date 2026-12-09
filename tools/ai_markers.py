# -*- coding: utf-8 -*-
"""Признаки ИИ-текста в курсовой: поиск по тексту docx (формулы и таблицы не проверяются).

python tools/ai_markers.py [файл.docx ...]           отчёт по признакам (по умолчанию - чистовик и вариант «без ИИ»)
python tools/ai_markers.py --strict файл.docx        код 1, если остались сильные признаки (проверка варианта «без ИИ»)

Признаки и источники - docs/ai_markers.md: Wikipedia «Signs of AI writing», навык blader/humanizer (GitHub),
русскоязычные обзоры (Habr, vc.ru, Вестник РУДН). Признак - повод проверить место, а не доказательство: часть оборотов
нормальна для научного текста (безличные конструкции, «следовательно», термины), их сканер не ищет.
Раздел «Задание» (дословная копия задания) и титульный лист не проверяются.
"""
import os
import re
import sys
import zipfile
from collections import Counter

from lxml import etree

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FINAL = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр.docx')
NOAI = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр_без_ИИ.docx')
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'


def w(t):
    return '{%s}%s' % (W, t)


# код, название, сильный (одно появление - повод править), регулярное выражение
MARKERS = [
    ('И1', '«не X, а Y», «не только..., но и», «X, а не Y»', True,
     r'\bне\s+(?:только|просто|сам[а-яё]*|столько)\b|\bне\s+[а-яё]+[^.;:!?«»]{0,60}?,\s+а\s+(?!не\b)|,\s+а\s+не\s'),
    ('И2', 'заключение-штамп после результата («что подтверждает…», «как и должно быть»)', True,
     r'подтвержда[а-яё]*\s+правильност|как и должно быть|что и требовалось|наглядно|свидетельству[а-яё]*\s+о\b'),
    ('И3', 'ритуальные связки и выводы («Таким образом», «В целом», «Итак»)', True,
     r'(?:^|[.!?]\s+)(?:Таким образом|В целом|Итак|В итоге|Подводя итог)\b|\bВ заключение\b'),
    ('И4', 'подготовка вместо утверждения («Важно отметить», «Стоит отметить», «Рассмотрим подробнее»)', True,
     r'\b(?:[Вв]ажно|[Сс]тоит|[Сс]ледует|[Нн]еобходимо|[Нн]ужно)\s+(?:отметить|подчеркнуть|понимать|помнить|учитывать)|'
     r'\b[Оо]братите внимание|\b[Дд]авайте\b|\b[Рр]ассмотрим подробнее|\b[Нн]етрудно видеть|\b[Оо]чевидно,'),
    ('И5', 'спор с несуществующим возражением («Это не означает», «казалось бы»)', True,
     r'\bне означает\b|\b[Кк]азалось бы\b|\b[Мм]ожно было бы\b|\b[Нн]ельзя сказать'),
    ('И6', 'слова-маркеры ИИ («ключевой», «играет роль», «способствует», «демонстрирует»…)', True,
     r'\bключев[а-яё]*|игра[а-яё]*\s+(?:важную|ключевую|решающую|значительную)?\s*роль|\bспособству[а-яё]*|'
     r'\bдемонстриру[а-яё]*|\bподч[её]ркива[а-яё]*|\bуникальн[а-яё]*|\bнюанс[а-яё]*|\bкомплексн[а-яё]*|'
     r'\bмногогранн[а-яё]*|\bнеотъемлем[а-яё]*|\bфундаментальн[а-яё]*|\bвсесторонн[а-яё]*|\bинтуитивн[а-яё]*'),
    ('И7', 'смысловое «обрамление» мелкого факта («Физически это объясняется», «это и есть»)', True,
     r'\b[Фф]изически это\b|\bэто и есть\b|\b[Сс]уть в том\b|\bпо сути\b|\bна самом деле\b|\bв действительности\b'),
    ('И8', 'описание самого документа («для единообразия», «далее называется», «приведены округлённые»)', True,
     r'для единообразия|далее называ[а-яё]*|в данном (?:разделе|пункте|документе|отч[её]те)|как уже (?:отмечалось|говорилось)'),
    ('И9', 'остатки диалога с чат-ботом («Надеюсь», «Конечно», «Ниже приведён»)', True,
     r'\b(?:Надеюсь|Конечно|Разумеется|Обращайтесь|Если нужно)\b|\bНиже приведен'),
    ('И10', 'разговорные слова (недопустимы в научном отчёте)', True,
     r'\b(?:вообще|просто|как бы|ведь|кстати|штук[а-яё]*|довольно|ну|вот)\b|\bсрезают\b|\bстоит оправа|\bАД стоит\b'),
    ('И11', 'шаблонная ссылка-концовка («Результаты расчёта сведены в таблицу N»)', False,
     r'\b[Рр]езультаты(?:\s+[а-яё]+){0,5}\s+(?:сведены в таблиц|приведены в таблиц)'),
    ('И12', 'смягчения и оговорки («примерно», «немного», «как правило»)', False,
     r'\b(?:примерно|приблизительно|немного|как правило|по-видимому|вероятно|практически|весьма)\b'),
    ('И13', 'тире как универсальная связка (пробел-дефис-пробел вне подписей)', False, r'\s-\s'),
    ('И14', '«является/являются»', False, r'\bявля[ею]тся\b'),
    ('И15', '«т. е.» и «поэтому» (цепочки пояснений)', False, r'\bт\.\s?е\.|\bпоэтому\b'),
]
SUBS = '₀-ₜᵢ-ᵪ⁰ⁱ⁴-ⁿ²³¹'   # индексы и степени Unicode
ASIDE = re.compile(r'\([^()]*[;:][^()]*\)|\([^()]{60,}\)')                       # пояснение-вставка в скобках


def paragraphs(path):
    """(раздел, стиль, текст) абзацев вне таблиц; формула в тексте -> «…»."""
    doc = etree.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    body = doc.find(w('body'))
    sec, out = 'титул', []
    for p in body.iter(w('p')):
        if any(a.tag == w('tbl') for a in p.iterancestors()):
            continue
        st = p.find(w('pPr') + '/' + w('pStyle'))
        style = st.get(w('val')) if st is not None else ''
        parts = []
        for e in p.iter(w('t'), '{%s}oMath' % M):
            if e.tag == w('t'):
                if not any(a.tag == '{%s}oMath' % M for a in e.iterancestors()):
                    parts.append(e.text or '')
            else:
                parts.append('«…»')
        text = re.sub(r'(«…»)+', '«…»', ''.join(parts)).strip()
        if style in ('1', '2'):
            sec = text.split(' ')[0] if text[:1].isdigit() else text
        if text and style not in ('10', '20', 'TitleNoNum', 'TaskText', 'TaskList', 'Plain') and sec not in ('титул', 'Задание'):
            out.append((sec, style, text))
    return out


def scan(path):
    paras = paragraphs(path)
    hits = {code: [] for code, *_ in MARKERS}
    for sec, style, text in paras:
        if style in ('1', '2'):
            continue
        for code, name, strong, rx in MARKERS:
            src = text
            if code == 'И13' and style in ('FigCaption', 'TabCaption'):
                continue
            for m in re.finditer(rx, src):
                a, b = max(0, m.start() - 45), min(len(src), m.end() + 45)
                hits[code].append((sec, '…' + src[a:b].replace('\n', ' ') + '…'))
    subs = [(sec, t) for sec, _, t in paras if re.search('[%s]' % SUBS, t)]
    asides = [(sec, m.group(0)) for sec, _, t in paras for m in ASIDE.finditer(t)]
    words = [len(re.findall(r'[А-Яа-яЁёA-Za-z]+', s)) for _, st, t in paras if st not in ('1', '2', 'FigCaption', 'TabCaption')
             for s in re.split(r'(?<=[.!?])\s+(?=[А-ЯЁ«(])', t) if s.strip()]
    return paras, hits, subs, asides, words


def report(path, strict=False):
    paras, hits, subs, asides, words = scan(path)
    print(f'== {os.path.relpath(path, ROOT)}: абзацев {len(paras)}, предложений {len(words)}, '
          f'слов в предложении: среднее {sum(words) / max(1, len(words)):.1f}, '
          f'больше 40 - {sum(1 for x in words if x > 40)}')
    bad = 0
    for code, name, strong, rx in MARKERS:
        hs = hits[code]
        by = Counter(s for s, _ in hs)
        print(f'{code:4} {"сильный" if strong else "слабый ":7} {len(hs):3}  {name}' +
              (f'  [{", ".join(f"{k}: {v}" for k, v in sorted(by.items()))}]' if hs else ''))
        if strong:
            bad += len(hs)
        for sec, ctx in hs[:12 if not strict else 50]:
            print(f'        {sec}: {ctx}')
    print(f'И16  сильный {len(subs):3}  индексы и степени символами Unicode (₁, ᵢ) вместо формата Word')
    for sec, t in subs[:8]:
        print(f'        {sec}: {t[:110]}')
    print(f'И17  сильный {len(asides):3}  длинные пояснения в скобках (с «;» или «:», от 60 знаков)')
    for sec, t in asides[:12]:
        print(f'        {sec}: {t[:140]}')
    bad += len(subs) + len(asides)
    return bad


def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    strict = '--strict' in sys.argv
    files = args or [p for p in (FINAL, NOAI) if os.path.exists(p)]
    total = 0
    for p in files:
        total += report(p, strict)
    if strict:
        print(f'сильных признаков: {total}')
        return 1 if total else 0
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
