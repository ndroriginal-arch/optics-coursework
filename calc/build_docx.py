# -*- coding: utf-8 -*-
"""Сборка курсовой: пункты 1-2 - из последней версии автора (source/КР_база_автора.docx, tools/sync_base.py),
пункт 3, заключение и список источников - из этого скрипта и calc/results.json, рисунки - figures/.

python calc/build_docx.py --all      черновик с пометками (output/), чистовик и вариант «без ИИ» (корень), PDF-рендеры,
                                     номера страниц
python calc/build_docx.py --final    только чистовик (номера страниц - из прошлого рендера, если есть)
python calc/build_docx.py --draft    только черновик
python calc/build_docx.py --noai     только вариант «без ИИ» (корень, *_без_ИИ.docx; docs/ai_markers.md): правки стиля
                                     NOAI_EDITS по всему документу, индексы Unicode -> формат Word

Из основы удаляются: всё от заголовка «3 …» до конца документа (пункт 3, заключение, источники автора) и строки содержания
после «2.3 …»; неиспользуемые после этого рисунки удаляются из пакета. В пунктах 1-2 меняются только места из списка
AUDIT_FIXES (ошибки аудита, docs/audit_p1_p2.md); если текста «Было» в базе нет (автор его изменил), сборка
останавливается. Номера страниц в содержании - по рендеру LibreOffice для всех строк, включая пункты 1-2.
Пометки для ревьюеров «[уч. …]» и «[аудит Аn]» (синим) - только в черновике.
"""
import copy
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

from lxml import etree

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import omml  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE = os.path.join(ROOT, 'source', 'КР_база_автора.docx')
FINAL = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр.docx')
NOAI = os.path.join(ROOT, 'Никитин_Д.Р._КР_вариант10_испр_без_ИИ.docx')
DRAFT = os.path.join(ROOT, 'output', 'КР_черновик_с_пометками.docx')
RENDER = os.path.join(ROOT, 'output', 'render')
PAGES = os.path.join(ROOT, 'output', 'toc_pages.json')
SOFFICE = r'C:\Program Files\LibreOffice\program\soffice.com'
RES = json.load(open(os.path.join(ROOT, 'calc', 'results.json'), encoding='utf-8'))

W_NS = omml.W_NS
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
w = omml.w
EMU_CM = 360000
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'


# ------------------------------------------------------------------------------------------------ числа
def f(x, n=6, minus='-'):
    s = f'{x:.{n}f}'.replace('.', ',')
    if s.startswith('-'):
        s = s[1:] if float(s.replace(',', '.')) == 0 else minus + s[1:]
    return s


def ft(x, n=6):
    """Число для таблицы: минус U+2212, как в таблицах пунктов 1-2."""
    return f(x, n, '−')


# ------------------------------------------------------------------------------------------------ правки аудита п. 1-2
# Ошибки пунктов 1-2 из docs/audit_p1_p2.md (раздел «Ошибки - исправлены в сборке»). Вид правки:
#   ('replace', id, было, стало) - замена внутри абзаца, только в тексте вне формул; «было» встречается в документе 1 раз;
#   ('append', id, начало абзаца, добавка) - дописать текст в конец абзаца;
#   ('before', id, начало абзаца-ориентира, текст) - вставить перед ориентиром новый абзац основного текста;
#   ('before_pic', id, начало подписи рисунка, текст) - вставить новый абзац перед абзацем с самим рисунком;
#   ('split', id, номер формулы, левая часть) - цепочку A = B = C разбить по знакам «=» верхнего уровня на строки той
#       же таблицы: «левая часть = B», «левая часть = C»; пустая левая часть - ею служит первое звено цепочки;
#   ('formula_end', id, номер формулы, знак) - дописать знак препинания в конец формулы с этим номером.
# В текстах автора есть длинное тире; в коде оно записывается как "\N{EM DASH}" (правило дефиса, CLAUDE.md).
_ND = RES['p1']['nodal']
NODAL = (' Дуплет находится в воздухе, поэтому его узловые точки совпадают с главными [1]: передняя узловая точка '
         'расположена на %s мм правее вершины первой поверхности, задняя - на %s мм левее вершины последней '
         'поверхности.' % (('%.3f' % _ND['SN']).replace('.', ','), ('%.3f' % -_ND['SN_prime']).replace('.', ',')))
AUDIT_FIXES = [
    ('replace', 'А1', 'Определитель равен единице (n₁ = n₄), следовательно, матрица составлена верно.',
     'Определитель равен единице, как и должно быть: матрицы преломления и перемещения унимодулярны, поэтому '
     'унимодулярно и их произведение [1]. Это необходимое условие правильности расчёта; правильность элементов '
     'матрицы подтверждается совпадением найденных по ней кардинальных элементов с результатами расчёта первого '
     'параксиального луча (таблица 4).'),
    ('replace', 'А1', ', т. е. матрица составлена верно.',
     ', как и должно быть для произведения унимодулярных матриц; положение изображения и поперечное увеличение '
     'подтверждены расчётом первого параксиального луча (таблица 6).'),
    ('replace', 'А2', 'матрицы перехода T между поверхностями', 'матрицы перемещения T между поверхностями'),
    ('replace', 'А2', 'произведению матрицы перехода от последней поверхности',
     'произведению матрицы перемещения от последней поверхности'),
    ('replace', 'А2', 'и матрицы перехода от ОП₁ до первой поверхности', 'и матрицы перемещения от ОП₁ до первой поверхности'),
    ('replace', 'А2', 'умножаем результат слева на матрицу перехода ', 'умножаем результат слева на матрицу перемещения '),
    ('before_pic', 'А3', 'Рисунок 1 \N{EM DASH} ', 'Схема оптической системы приведена на рисунке 1.'),
    ('replace', 'А3', 'номер последней поверхности):',
     'номер последней поверхности; их положение показано на рисунке 2):'),
    ('replace', 'А3', 'обозначим стрелкой сверху.', 'обозначим стрелкой сверху; результаты расчёта сведены в таблицу 2.'),
    ('append', 'А3', 'Равенство фокусных расстояний', ' Положение кардинальных элементов дуплета показано на рисунке 3.'),
    ('append', 'А3', 'Для контроля луч пускается на высоте', ' Расчёт приведён в таблице 3.'),
    ('replace', 'А4', 'совпадают с первой и последней поверхностями.',
     'проходят через вершины первой и последней поверхностей (рисунок 4).'),
    ('before', 'А3', 'Таблица 4 \N{EM DASH} ', 'Кардинальные элементы, найденные двумя методами, сведены в таблицу 4.'),
    ('append', 'А6', 'Значения, полученные двумя независимыми методами, совпадают', NODAL),
    ('append', 'А3', 'Угол отрицателен:', ' Результаты расчёта хода луча сведены в таблицу 5.'),
    ('split', 'А5', '(22)', 'MT_{0}'),
    ('split', 'А5', '(23)', ''),
]

# ------------------------------------------------------------------------------------------------ вариант «без ИИ»
# Правки стиля по признакам ИИ-текста (docs/ai_markers.md; решение пользователя 2026-12-09: «Сделай второй вариант отчета
# (пометка "без ИИ") без признаков ИИ»). Идут по всему собранному документу - пункты 1-2 автора, правки аудита и пункт 3 -
# после замены тире; виды правок и проверка «ровно одно вхождение» - как у AUDIT_FIXES. Числа, формулы, таблицы и рисунки
# не меняются; язык - научный, без разговорных оборотов. Код правки - код признака в docs/ai_markers.md.
NOAI_EDITS = [
    # п. 1-2: текст автора и правки аудита
    ('replace', 'И11', '. Расчёт ведётся по рекуррентным формулам преломления и перехода:',
     '. Расчёт прямого хода луча (таблица 1) ведётся по рекуррентным формулам преломления и перехода:'),
    ('replace', 'И11', '. Результаты расчёта сведены в таблицу 1.', '.'),
    ('replace', 'И17', '; их положение показано на рисунке 2):', '):'),
    ('before_pic', 'И17', 'Рисунок 2 - ', 'Положение кардинальных элементов в пространстве изображений показано на рисунке 2.'),
    ('replace', 'И11', 'обозначим стрелкой сверху; результаты расчёта сведены в таблицу 2.', 'обозначим стрелкой сверху.'),
    ('before', 'И11', 'Таблица 2 - ', 'Расчёт обратного хода представлен в таблице 2.'),
    ('replace', 'И2', 'Равенство фокусных расстояний ', 'Полученные фокусные расстояния удовлетворяют соотношению '),
    ('replace', 'И2', ' подтверждает правильность вычислений, так как система находится в воздухе (',
     ', которое выполняется для системы в воздухе ('),
    ('replace', 'И2', 'Получено ', 'Получены значения '),
    ('replace', 'И2', ', что подтверждает правильность расчёта.', ', соответствующие выбранной нормировке.'),
    ('replace', 'И2', AUDIT_FIXES[0][3],
     'Вычисленный определитель равен единице, что соответствует унимодулярности матриц преломления и перемещения и их '
     'произведения [1]. Равенство определителя единице является необходимым, но не достаточным условием правильности '
     'расчёта. Элементы матрицы проверены сравнением найденных по ней кардинальных элементов с результатами расчёта '
     'первого параксиального луча: они совпадают (таблица 4).'),
    ('replace', 'И17', 'может выбираться произвольно (вне зависимости от светового диаметра ',
     'может выбираться произвольно, вне зависимости от светового диаметра '),
    ('replace', 'И17', '). Задаётся высота ', '. Задаётся высота '),
    ('replace', 'И11', '. Результаты расчёта хода луча сведены в таблицу 5.',
     '. Высоты луча на поверхностях и его углы с осью приведены в таблице 5.'),
    ('replace', 'И17', 'Плоскость ОП₂ является изображением плоскости ОП₁, если правый верхний элемент матрицы равен нулю '
     '(тогда высота луча в ОП₂ не зависит от угла, под которым луч вышел из точки предмета):',
     'Плоскость ОП₂ является изображением плоскости ОП₁, если высота луча в ОП₂ не зависит от угла, под которым луч '
     'вышел из точки предмета; для этого правый верхний элемент матрицы должен быть равен нулю:'),
    ('replace', 'И2', AUDIT_FIXES[1][3],
     ', что согласуется с унимодулярностью матриц преломления и перемещения [1]; положение изображения и поперечное '
     'увеличение совпадают с найденными по ходу первого параксиального луча (таблица 6).'),
    ('replace', 'И11', 'Результаты, полученные двумя методами, сведены в таблицу 6 и совпадают. ', ''),
    ('replace', 'И11', 'оно расположено на расстоянии 88,241 мм за последней поверхностью дуплета.',
     'оно расположено на расстоянии 88,241 мм за последней поверхностью дуплета (таблица 6).'),
    # п. 3, заключение
    ('replace', 'И10', 'Если АД стоит перед всеми элементами системы', 'Если АД расположена перед всеми элементами системы'),
    ('replace', 'И8', 'В склеенном дуплете специальных диафрагм нет: ограничивать пучки лучей могут только края трёх '
     'преломляющих поверхностей, т. е. их световые диаметры. У поверхности склейки отдельной оправы нет - пучок на ней '
     'ограничивает край склеенных линз; для единообразия ограничение на каждой поверхности далее называется оправой этой '
     'поверхности. В задании',
     'Специальных диафрагм в склеенном дуплете нет: ограничивать пучки лучей могут только оправы трёх преломляющих '
     'поверхностей; у поверхности склейки оправой служит край склеенных линз. В задании'),
    ('replace', 'И17', ' (так дуплет изображён на рисунке 1). В параксиальном приближении',
     '; так дуплет изображён и на рисунке 1. В параксиальном приближении'),
    ('replace', 'И13', ' правее осевой точки предмета A - в вершине первой преломляющей поверхности, так что ',
     ' правее осевой точки предмета A, в вершине первой преломляющей поверхности, так что '),
    ('replace', 'И13', ', - а вторую опорную плоскость ОП₍ᵢ₎ - в плоскости ',
     '. Вторую опорную плоскость ОП₍ᵢ₎ совместим с плоскостью '),
    ('replace', 'И17', 'Угол в формуле (28) отсчитывается по правилу знаков матричной оптики (он положителен, если ось '
     'совмещается с лучом поворотом против часовой стрелки) [1].',
     'Угол в формуле (28) отсчитывается по правилу знаков матричной оптики [1]: он положителен, если ось совмещается с '
     'лучом поворотом против часовой стрелки.'),
    ('replace', 'И10', 'на которой стоит оправа, в ', 'на которой расположена оправа, в '),
    ('replace', 'И8', 'Расчёт выполняется по неокруглённым значениям, а в подстановках приведены округлённые числа '
     '(промежуточные величины - с шестью знаками после запятой); если результат, вычисленный по показанным числам, '
     'расходится с точным в последнем знаке, ставится знак «≈». Для оправы первой поверхности элементов системы перед ней '
     'нет:',
     'Расчёт выполнен по неокруглённым значениям. В подстановках промежуточные величины округлены до шести знаков после '
     'запятой; если результат, вычисленный по округлённым числам, отличается от точного в последнем знаке, перед '
     'точным значением ставится знак «≈». Перед оправой первой поверхности элементов системы нет:'),
    ('replace', 'И17', 'Для оправы второй поверхности (перед ней - первая преломляющая поверхность и первая линза):',
     'Перед оправой второй поверхности расположены первая преломляющая поверхность и первая линза:'),
    ('replace', 'И17', 'Для оправы третьей поверхности (перед ней - первая и вторая преломляющие поверхности и обе линзы):',
     'Перед оправой третьей поверхности расположены первая и вторая преломляющие поверхности и обе линзы:'),
    ('replace', 'И11', 'Результаты расчёта сведены в таблицу 7.',
     'Наибольшие углы лучей, пропускаемых оправами, приведены в таблице 7.'),
    ('replace', 'И7', 'Физически это объясняется тем, что после первой поверхности лучи из точки A идут к оси: на второй и '
     'третьей поверхностях они проходят ближе к оси, чем на первой (таблица 5: ',
     'Это объясняется тем, что диаметры всех оправ одинаковы, а лучи осевого пучка после первой поверхности '
     'приближаются к оси, поэтому расстояние каждого луча от оси наибольшее на первой поверхности (таблица 5): '),
    ('replace', 'И7', '), а диаметры всех оправ одинаковы.', '.'),
    ('replace', 'И17', ', поэтому для луча таблицы 5 (',
     '. В таблице 5 угол записан по правилу знаков геометрической оптики и отрицателен, поэтому в соотношения для этого '
     'луча входит его модуль '),
    ('replace', 'И17', '; в таблице 5 угол записан по правилу знаков геометрической оптики и отрицателен, поэтому берётся '
     'его модуль) справедливо', ':'),
    ('replace', 'И11', 'Результаты проверки приведены в таблице 8. Значения ', 'Значения '),
    ('replace', 'И11', ' и углы совпадают с найденными матричным методом (таблица 7), наименьший угол - у оправы первой '
     'поверхности.',
     ' и углы, полученные по ходу луча (таблица 8), совпадают с найденными матричным методом (таблица 7); наименьший угол '
     'соответствует оправе первой поверхности.'),
    ('formula_end', 'И17', '(41)', '.'),
    ('replace', 'И17', '(определитель ', 'Здесь учтено, что определитель '),
    ('replace', 'И17', ' матрицы преломления и перемещения унимодулярны [1]). Апертурная диафрагма лежит',
     ' матрицы преломления и перемещения унимодулярны [1]. Апертурная диафрагма лежит'),
    ('replace', 'И13', ' - плоскости АД и выходного зрачка сопряжены - и определитель ',
     ', следовательно, плоскости АД и выходного зрачка сопряжены; определитель матрицы равен '),
    ('replace', 'И2', ', как у произведения унимодулярных матриц. Линейное увеличение', '. Линейное увеличение'),
    ('replace', 'И13', ' лежит левее последней поверхности - на расстоянии ',
     ' лежит левее последней поверхности, на расстоянии '),
    ('replace', 'И1', 'Лучи в пространстве изображений через него не проходят - через него проходят их продолжения, '
     'поэтому выходной зрачок мнимый.',
     'Выходной зрачок мнимый, так как через него проходят обратные продолжения лучей в пространстве изображений.'),
    ('replace', 'И17', ' в параксиальном расчёте можно взять любой, кроме нулевого (при ',
     ' в параксиальном расчёте можно взять любой, кроме нулевого: при '),
    ('replace', 'И17', ' луч шёл бы вдоль оси, и положение зрачка не определялось бы). Выберем его так',
     ' луч шёл бы вдоль оси и положение зрачка не определялось бы. Выберем его так'),
    ('replace', 'И13', 'Луч идёт сверху вниз, для совмещения оси с лучом её нужно повернуть по часовой стрелке, угол '
     'положителен (рисунок 9):',
     'Так как луч идёт сверху вниз, ось совмещается с ним поворотом по часовой стрелке и угол положителен (рисунок 9):'),
    ('replace', 'И11', 'Результаты расчёта хода второго параксиального луча сведены в таблицу 9.',
     'Расчёт хода второго параксиального луча через систему представлен в таблице 9.'),
    ('replace', 'И11', ' приведены в миллиметрах, ', ' выражены в миллиметрах, '),
    ('replace', 'И1', ': ось пересекает не сам вышедший из системы луч, а его обратное продолжение, т. е. выходной зрачок '
     'мнимый (рисунок 9).',
     ': ось пересекает обратное продолжение вышедшего из системы луча, следовательно, выходной зрачок мнимый (рисунок 9).'),
    ('replace', 'И17', 'Результаты, полученные матричным методом и с помощью параксиальных лучей (выбор АД проверен первым '
     'параксиальным лучом, зрачки найдены вторым), сведены в таблицу 10 и совпадают.',
     'В таблице 10 сопоставлены результаты матричного метода и расчёта параксиальных лучей: выбор АД проверен первым '
     'параксиальным лучом, положение и размеры зрачков найдены вторым. Результаты двух методов совпадают.'),
    ('replace', 'И1', 'Выходной зрачок здесь мнимый, поэтому через его край проходит не сам этот луч, а его обратное '
     'продолжение [1]:',
     'Выходной зрачок мнимый, поэтому через его край проходит обратное продолжение этого луча [1]:'),
    ('replace', 'И10', 'Нижнюю часть наклонного пучка из точки B срезают оправы второй и третьей поверхностей.',
     'Нижнюю часть наклонного пучка из точки B ограничивают оправы второй и третьей поверхностей.'),
    ('replace', 'И2', ' Это виньетирование [1]; его расчёт заданием не предусмотрен, поэтому на рисунке 10 для точки B '
     'показан только главный луч.',
     ' Такое ограничение наклонного пучка называется виньетированием [1]; расчёт виньетирования заданием не предусмотрен, '
     'поэтому на рисунке 10 для точки B показан только главный луч.'),
    ('replace', 'И13', 'двумя независимыми методами - расчётом параксиальных лучей и матричным методом. Результаты, '
     'полученные обоими методами, совпали.',
     'двумя независимыми методами: расчётом параксиальных лучей и матричным методом. Результаты двух методов совпадают '
     'в пределах принятого округления.'),
    ('replace', 'И2', ' Правильность расчёта подтверждена совпадением результатов двух независимых методов (таблица 4).', ''),
    ('replace', 'И2', 'Входной зрачок совпадает с апертурной диафрагмой (',
     'Положение и размеры зрачков найдены матричным методом и расчётом второго параксиального луча. Входной зрачок '
     'совпадает с апертурной диафрагмой ('),
    ('replace', 'И13', 'Выходной зрачок - мнимый, прямой, расположен', 'Выходной зрачок мнимый, прямой, расположен'),
    ('replace', 'И13', ' внутри первой линзы на расстоянии ', ' внутри первой линзы, левее последней поверхности ('),
    ('replace', 'И13', ' от последней поверхности, его диаметр ', '), его диаметр '),
    ('replace', 'И2', ' Матричный метод и расчёт второго параксиального луча дали одинаковые результаты.', ''),
    # однообразные причинные связки «..., поэтому ...» подряд в п. 3 (ровный ритм - признак из русскоязычных обзоров)
    ('replace', 'И15', 'Входной зрачок и АД сопряжены, поэтому коэффициент ', 'Так как входной зрачок и АД сопряжены, коэффициент '),
    ('replace', 'И15', 'АД и выходной зрачок сопряжены, поэтому', 'Поскольку АД и выходной зрачок сопряжены,'),
    ('replace', 'И15', 'Части системы перед АД нет, поэтому входной зрачок совпадает',
     'Так как части системы перед АД нет, входной зрачок совпадает'),
]
# индексы и степени, набранные символами Unicode -> обычный символ с форматом Word «подстрочный» / «надстрочный»
SUB_MAP = {chr(0x2080 + i): str(i) for i in range(10)}
SUB_MAP.update({chr(0x208A): '+', chr(0x208B): '-', chr(0x208C): '=', chr(0x208D): '(', chr(0x208E): ')',
                chr(0x2090): 'a', chr(0x2091): 'e', chr(0x2092): 'o', chr(0x2093): 'x', chr(0x2095): 'h',
                chr(0x2096): 'k', chr(0x2097): 'l', chr(0x2098): 'm', chr(0x2099): 'n', chr(0x209A): 'p',
                chr(0x209B): 's', chr(0x209C): 't', chr(0x1D62): 'i', chr(0x1D63): 'r', chr(0x1D64): 'u',
                chr(0x1D65): 'v', chr(0x2C7C): 'j'})
SUP_MAP = {chr(0x2070): '0', chr(0x00B9): '1', chr(0x00B2): '2', chr(0x00B3): '3'}
SUP_MAP.update({chr(0x2070 + i): str(i) for i in range(4, 10)})
SUP_MAP.update({chr(0x207A): '+', chr(0x207B): '-', chr(0x207C): '=', chr(0x207D): '(', chr(0x207E): ')',
                chr(0x2071): 'i', chr(0x207F): 'n'})
RPR_AFTER_VERTALIGN = ('rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath')   # порядок схемы w:rPr


class AuditFixError(SystemExit):
    pass


def pnum_text(p):
    return ''.join(p.itertext()).strip()


# ------------------------------------------------------------------------------------------------ сборщик
class Doc:
    def __init__(self, draft):
        self.draft = draft
        z = zipfile.ZipFile(BASE)
        self.files = {n: z.read(n) for n in z.namelist()}
        self.order = z.namelist()
        self.doc = etree.fromstring(self.files['word/document.xml'])
        self.body = self.doc.find(w('body'))
        self.rels = etree.fromstring(self.files['word/_rels/document.xml.rels'])
        self.bm = 900
        self.pic = 900
        self.out = []
        self.toc = []            # (уровень, текст, закладка)
        self.counters = {'fig': 0, 'tab': 0, 'eq': 0}
        self._templates()
        self._strip_old()
        self._audit_fixes()
        self._hyphens()

    # ---- шаблоны из пунктов 1-2
    def _templates(self):
        paras = list(self.body)
        self.t_formula = next(t for t in self.body.iter(w('tbl'))
                              if [g.get(w('w')) for g in t.find(w('tblGrid'))] == ['8555', '800'])
        self.t_compare = None
        self.t_ray = None
        for i, el in enumerate(paras):
            if el.tag == w('p') and self._style(el) == 'TabCaption':
                txt = self._text(el)
                if txt.startswith('Таблица 5'):
                    self.t_ray = paras[i + 1]
                if txt.startswith('Таблица 6'):
                    self.t_compare = paras[i + 1]
        self.t_pic = next(p for p in paras if p.tag == w('p') and self._style(p) == 'Picture')
        self.t_h1 = next(p for p in paras if p.tag == w('p') and self._style(p) == '1' and self._text(p).startswith('2 '))
        self.t_h2 = next(p for p in paras if p.tag == w('p') and self._style(p) == '2' and self._text(p).startswith('2.1'))
        assert self.t_ray is not None and self.t_compare is not None
        self.base_last = {}

    @staticmethod
    def _style(p):
        s = p.find(w('pPr') + '/' + w('pStyle'))
        return s.get(w('val')) if s is not None else ''

    @staticmethod
    def _text(p):
        return ''.join(t.text or '' for t in p.iter(w('t'), omml.m('t')))

    def _strip_old(self):
        """Убрать пункт 3 и всё после него (кроме sectPr), строки содержания после «2.3»."""
        els = list(self.body)
        start = next(i for i, e in enumerate(els) if e.tag == w('p') and self._style(e) == '1'
                     and self._text(e).startswith('3 '))
        self.sectPr = els[-1]
        assert self.sectPr.tag == w('sectPr')
        removed = els[start:-1]
        for e in removed:
            self.body.remove(e)
        # содержание: строки стилей 10/20 после строки «2.3»
        tocs = [p for p in self.body if p.tag == w('p') and self._style(p) in ('10', '20')]
        i23 = next(i for i, p in enumerate(tocs) if self._text(p).startswith('2.3'))
        for p in tocs[i23 + 1:]:
            self.body.remove(p)
        self.toc_anchor = tocs[i23]
        # строки содержания пунктов 1-2: (строка, текст заголовка, закладка) - номера страниц обновляются по рендеру
        self.toc_base = []
        marks = {b.get(w('name')): b for b in self.body.iter(w('bookmarkStart'))}
        for p in tocs[:i23 + 1]:
            hl = p.find(w('hyperlink'))
            b = marks.get(hl.get(w('anchor'))) if hl is not None else None
            if b is None or b.getparent().tag != w('p'):
                continue
            head = self._text(b.getparent()).strip()
            if re.match(r'\d', head):
                self.toc_base.append((p, head, hl.get(w('anchor'))))
        # последние номера рисунков, таблиц и формул пунктов 1-2 (сквозная нумерация) - после удаления пункта 3
        txt = '\n'.join(self._text(p) for p in self.body if p.tag == w('p'))
        self.base_last['fig'] = max(int(x) for x in re.findall(r'^Рисунок (\d+)', txt, re.M))
        self.base_last['tab'] = max(int(x) for x in re.findall(r'^Таблица (\d+)', txt, re.M))
        nums = [int(x) for x in re.findall(r'^\((\d+)\)$', '\n'.join(
            self._text(p) for p in self.body.iter(w('p'))), re.M)]
        self.base_last['eq'] = max(nums)
        self.counters = dict(self.base_last)

    # ---- правки аудита пунктов 1-2 (AUDIT_FIXES)
    def _paras_text(self):
        """(абзац, узлы текста, текст): текст формул заменён на «\\x00», чтобы правка не задевала формулы."""
        for p in self.body.iter(w('p')):
            nodes = list(p.iter(w('t'), omml.m('t')))
            yield p, nodes, ''.join((n.text or '') if n.tag == w('t') else '\x00' for n in nodes)

    def _audit_fixes(self):
        self.fixed = self._apply_fixes(AUDIT_FIXES, 'правка аудита',
                                       'автор изменил текст? Сверьте место с docs/audit_p1_p2.md и обновите AUDIT_FIXES.')

    def _apply_fixes(self, fixes, what, hint):
        """Правки списка AUDIT_FIXES или NOAI_EDITS; «было» должно встретиться в документе ровно один раз."""
        done = []
        for kind, fid, old, new in fixes:
            if kind == 'replace':
                hits = [h for h in self._paras_text() if old in h[2]]
                count = sum(h[2].count(old) for h in hits)
            else:
                hits = [h for h in self._paras_text() if h[2].startswith(old)]
                count = len(hits)
            if count != 1:
                raise AuditFixError(f'{what} {fid}: «{old}» найдено в документе {count} раз вместо 1 - {hint}')
            p, nodes, text = hits[0]
            if kind == 'replace':
                self._fix_replace(nodes, text, old, new, fid)
            elif kind == 'split':
                self._fix_split(p, new, fid)
            elif kind == 'formula_end':
                tr = next((a_ for a_ in p.iterancestors() if a_.tag == w('tr')), None)
                om = tr.findall('.//' + omml.m('oMath'))[-1] if tr is not None else None
                if om is None:
                    raise AuditFixError(f'{what} {fid}: у номера {old} нет формулы')
                for e in list(omml.omath(new)):
                    om.append(e)
            elif kind == 'before_pic':
                pic = p.getprevious()
                if pic is None or pic.tag != w('p') or next(pic.iter(w('drawing'), w('pict')), None) is None:
                    raise AuditFixError(f'{what} {fid}: перед подписью «{old}» нет абзаца с рисунком')
                np_ = self.P(new, add=False)
                if self.draft:
                    np_.append(self.mark(fid, 'аудит'))
                pic.addprevious(np_)
            elif kind == 'append':
                runs = [r for r in p if r.tag == w('r') and r.find(w('t')) is not None]
                r = copy.deepcopy(runs[-1]) if runs else self._run('')
                for e in list(r):
                    if e.tag != w('rPr'):
                        r.remove(e)
                t = etree.SubElement(r, w('t'))
                t.text = new
                t.set(XML_SPACE, 'preserve')
                p.append(r)
                if self.draft:
                    p.append(self.mark(fid, 'аудит'))
            else:
                np_ = self.P(new, add=False)
                if self.draft:
                    np_.append(self.mark(fid, 'аудит'))
                p.addprevious(np_)
            done.append(fid)
        return done

    def noai(self):
        """Вариант «без ИИ» (docs/ai_markers.md): пункт 3 - в тело документа, правки NOAI_EDITS по всему тексту,
        индексы Unicode -> формат Word, устаревшая статистика docProps/app.xml - долой (Word пересчитает при сохранении)."""
        for e in self.out:
            self.sectPr.addprevious(e)
        self.out = []
        self.noai_fixed = self._apply_fixes(NOAI_EDITS, 'правка «без ИИ»', 'сверьте место с docs/ai_markers.md и '
                                            'обновите NOAI_EDITS.')
        self.subs = self._unicode_subs()

    def _unicode_subs(self):
        """Индексы и степени, набранные символами Unicode (h₁, ОП₍ᵢ₎), -> обычные символы с форматом «подстрочный» или
        «надстрочный», как при наборе в Word. Формулы (OMML) не затрагиваются."""
        n = 0
        for t in list(self.body.iter(w('t'))):
            if not t.text or not any(ch in SUB_MAP or ch in SUP_MAP for ch in t.text):
                continue
            r = t.getparent()
            if r.tag != w('r') or any(e.tag not in (w('rPr'), w('t')) for e in r):
                raise AuditFixError(f'индексы Unicode в сложном прогоне: «{t.text}» - доработать _unicode_subs')
            segs = []
            for ch in t.text:
                kind = 'subscript' if ch in SUB_MAP else 'superscript' if ch in SUP_MAP else ''
                c = SUB_MAP.get(ch) or SUP_MAP.get(ch) or ch
                if segs and segs[-1][0] == kind:
                    segs[-1][1] += c
                else:
                    segs.append([kind, c])
            prev = r
            for kind, text in segs:
                r2 = copy.deepcopy(r)
                t2 = r2.find(w('t'))
                t2.text = text
                t2.set(XML_SPACE, 'preserve')
                if kind:
                    rp = r2.find(w('rPr'))
                    if rp is None:
                        rp = etree.Element(w('rPr'))
                        r2.insert(0, rp)
                    va = rp.find(w('vertAlign'))
                    if va is None:
                        va = etree.Element(w('vertAlign'))
                        later = [e for e in rp if etree.QName(e).localname in RPR_AFTER_VERTALIGN]
                        if later:
                            later[0].addprevious(va)
                        else:
                            rp.append(va)
                    va.set(w('val'), kind)
                    n += len(text)
                prev.addnext(r2)
                prev = r2
            r.getparent().remove(r)
        return n

    def _hyphens(self):
        """Правило дефиса (CLAUDE.md; решение пользователя 2026-12-09 - и в тексте автора): длинное и короткое тире в
        пунктах 1-2 автора заменяются дефисом. Шаг идёт после правок аудита: их ориентиры - по исходному тексту."""
        self.hyphens = 0
        for t in self.body.iter(w('t'), omml.m('t')):
            if t.text and ('\N{EM DASH}' in t.text or '\N{EN DASH}' in t.text):
                self.hyphens += t.text.count('\N{EM DASH}') + t.text.count('\N{EN DASH}')
                t.text = t.text.replace('\N{EM DASH}', '-').replace('\N{EN DASH}', '-')

    def _fix_split(self, pnum, label, fid):
        """Формулу-цепочку разбить по «=» верхнего уровня на строки той же таблицы; номер - в последней строке."""
        tr = next(a_ for a_ in pnum.iterancestors() if a_.tag == w('tr'))
        tbl = tr.getparent()
        om = tr.find('.//' + omml.m('oMath'))
        if len(tbl.findall(w('tr'))) != 1 or om is None:
            raise AuditFixError(f'правка аудита {fid}: формула {pnum_text(pnum)} не однострочная - сверьте с аудитом')
        parts, cur, eq = [], [], None
        for e in list(om):
            if e.tag == omml.m('r') and ''.join(e.itertext()).strip() == '=':
                parts.append(cur)
                cur, eq = [], e
            else:
                cur.append(e)
        parts.append(cur)
        lab, segs = (list(omml.omath(label)), parts) if label else (parts[0], parts[1:])
        if len(segs) < 2 or eq is None:
            raise AuditFixError(f'правка аудита {fid}: в формуле {pnum_text(pnum)} нет цепочки равенств')
        for k, seg in enumerate(segs):
            row = copy.deepcopy(tr)
            om2 = row.find('.//' + omml.m('oMath'))
            for e in list(om2):
                om2.remove(e)
            for e in lab + [eq] + seg:
                om2.append(copy.deepcopy(e))
            pn = row.findall(w('tc'))[1].find(w('p'))
            if k < len(segs) - 1:
                for e in list(pn):
                    if e.tag != w('pPr'):
                        pn.remove(e)
                if k == 0 and self.draft:
                    pn.append(self.mark(fid, 'аудит'))
            tr.addprevious(row)
        tbl.remove(tr)

    def _fix_replace(self, nodes, text, old, new, fid):
        start = text.index(old)
        end = start + len(old)
        pos, first, cut = 0, None, 0
        for n in nodes:
            ln = len(n.text or '') if n.tag == w('t') else 1
            ns, ne = pos, pos + ln
            pos = ne
            if ne <= start or ns >= end:
                continue
            t = n.text
            s0, e0 = max(start, ns) - ns, min(end, ne) - ns
            if first is None:
                n.text = t[:s0] + new + t[e0:]
                first, cut = n, s0 + len(new)
            else:
                n.text = t[:s0] + t[e0:]
            n.set(XML_SPACE, 'preserve')
        if self.draft:
            # пометка сразу после исправленного текста: прогон делится надвое, если в нём только rPr и t
            r = first.getparent()
            rest = first.text[cut:]
            if rest and all(e.tag in (w('rPr'), w('t')) for e in r) and len(r.findall(w('t'))) == 1:
                first.text = first.text[:cut]
                r2 = copy.deepcopy(r)
                r2.find(w('t')).text = rest
                r.addnext(r2)
            r.addnext(self.mark(fid, 'аудит'))

    # ---- элементы
    def mark(self, text, kind='уч.'):
        """Пометка для ревьюеров (только черновик): «[уч. …]» - источник, «[аудит Аn]» - правка пунктов 1-2."""
        if not self.draft:
            return None
        r = etree.Element(w('r'))
        rp = etree.SubElement(r, w('rPr'))
        etree.SubElement(rp, w('color')).set(w('val'), '1F4E9F')
        etree.SubElement(rp, w('sz')).set(w('val'), '22')
        t = etree.SubElement(r, w('t'))
        t.text = f' [{kind} {text}]'
        t.set(XML_SPACE, 'preserve')
        return r

    def _run(self, text, bold=False, italic=False, sz=None):
        r = etree.Element(w('r'))
        if bold or italic or sz:
            rp = etree.SubElement(r, w('rPr'))
            if bold:
                etree.SubElement(rp, w('b'))
            if italic:
                etree.SubElement(rp, w('i'))
            if sz:
                etree.SubElement(rp, w('sz')).set(w('val'), str(sz))
                etree.SubElement(rp, w('szCs')).set(w('val'), str(sz))
        t = etree.SubElement(r, w('t'))
        t.text = text
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        return r

    def P(self, *segs, style=None, keep_next=False, add=True):
        """Абзац: строки - текст, ('$', запись) - встроенная формула, ('mk', текст) - пометка."""
        p = etree.Element(w('p'))
        if style or keep_next:
            ppr = etree.SubElement(p, w('pPr'))
            if style:
                etree.SubElement(ppr, w('pStyle')).set(w('val'), style)
            if keep_next:
                etree.SubElement(ppr, w('keepNext'))
        for s in segs:
            if s is None:
                continue
            if isinstance(s, str):
                p.append(self._run(s))
            elif s[0] == '$':
                p.append(omml.omath(s[1]))
            elif s[0] == 'mk':
                mk = self.mark(s[1])
                if mk is not None:
                    p.append(mk)
            elif s[0] == 'b':
                p.append(self._run(s[1], bold=True))
        if add:
            self.out.append(p)
        return p

    def heading(self, level, text):
        tpl = self.t_h1 if level == 1 else self.t_h2
        p = copy.deepcopy(tpl)
        for e in list(p):
            if e.tag != w('pPr'):
                p.remove(e)
        self.bm += 1
        name = f'_Toc9{self.bm:05d}'
        bs = etree.SubElement(p, w('bookmarkStart'))
        bs.set(w('id'), str(self.bm))
        bs.set(w('name'), name)
        p.append(self._run(text))
        be = etree.SubElement(p, w('bookmarkEnd'))
        be.set(w('id'), str(self.bm))
        self.out.append(p)
        self.toc.append((level, text, name))

    def formula(self, lines, number=True, mark=None):
        """Формула в таблице без рамок, номер справа (как в пунктах 1-2). lines - строка или список строк записи;
        номер ставится в последней строке. Возвращает номер."""
        if isinstance(lines, str):
            lines = [lines]
        tbl = copy.deepcopy(self.t_formula)
        rows = tbl.findall(w('tr'))
        tpl_row = rows[0]
        for r_ in rows:
            tbl.remove(r_)
        num = None
        if number:
            self.counters['eq'] += 1
            num = self.counters['eq']
        for k, ln in enumerate(lines):
            row = copy.deepcopy(tpl_row)
            tcs = row.findall(w('tc'))
            pf = tcs[0].find(w('p'))
            for e in list(pf):
                if e.tag != w('pPr'):
                    pf.remove(e)
            pf.append(omml.omath_para(ln))
            pn = tcs[1].find(w('p'))
            for e in list(pn):
                if e.tag != w('pPr'):
                    pn.remove(e)
            if num is not None and k == len(lines) - 1:
                pn.append(self._run(f'({num})'))
            tbl.append(row)
        self.out.append(tbl)
        return num

    def eq_next(self, k=1):
        return self.counters['eq'] + k

    def table(self, caption, header, rows, widths, math_header=True, fs=None, mark=None):
        """Таблица по образцу таблиц 4, 6: подпись над таблицей, рамки, стиль TableText."""
        self.counters['tab'] += 1
        n = self.counters['tab']
        self.P(f'Таблица {n} - {caption}', ('mk', mark) if mark else None, style='TabCaption')
        tbl = etree.Element(w('tbl'))
        tblPr = copy.deepcopy(self.t_compare.find(w('tblPr')))
        tblPr.find(w('tblW')).set(w('w'), str(sum(widths)))
        tbl.append(tblPr)
        grid = etree.SubElement(tbl, w('tblGrid'))
        for wd in widths:
            etree.SubElement(grid, w('gridCol')).set(w('w'), str(wd))
        for ri, row in enumerate([header] + rows):
            tr = etree.SubElement(tbl, w('tr'))
            trPr = etree.SubElement(tr, w('trPr'))
            etree.SubElement(trPr, w('cantSplit'))
            if ri == 0:
                etree.SubElement(trPr, w('tblHeader'))
            etree.SubElement(trPr, w('jc')).set(w('val'), 'center')
            for ci, cell in enumerate(row):
                tc = etree.SubElement(tr, w('tc'))
                tcPr = etree.SubElement(tc, w('tcPr'))
                tw = etree.SubElement(tcPr, w('tcW'))
                tw.set(w('w'), str(widths[ci]))
                tw.set(w('type'), 'dxa')
                etree.SubElement(tcPr, w('vAlign')).set(w('val'), 'center')
                p = etree.SubElement(tc, w('p'))
                ppr = etree.SubElement(p, w('pPr'))
                etree.SubElement(ppr, w('pStyle')).set(w('val'), 'TableText')
                if fs:
                    rpr = etree.SubElement(ppr, w('rPr'))
                    etree.SubElement(rpr, w('sz')).set(w('val'), str(fs))
                for seg in (cell if isinstance(cell, list) else [cell]):
                    if isinstance(seg, tuple) and seg[0] == '$':
                        p.append(omml.omath(seg[1]))
                    else:
                        p.append(self._run(str(seg), sz=fs))
        self.out.append(tbl)
        self.P(style='Spacer')
        return n

    def ray_table(self, caption, rows, mark=None):
        """Таблица хода второго луча - копия таблицы 5 (10 столбцов) с заменой α->β, h->H и данных."""
        self.counters['tab'] += 1
        n = self.counters['tab']
        self.P(f'Таблица {n} - {caption}', ('mk', mark) if mark else None, style='TabCaption')
        tbl = copy.deepcopy(self.t_ray)
        trs = tbl.findall(w('tr'))
        head = trs[0]
        heads = [r'r', r'n', r'δn', r'\f{δn}{r}', r'δ\p{βn}', r'βn', r'β', r'd', r'βd', r'H']
        for tc, hs in zip(head.findall(w('tc')), heads):
            p = tc.find(w('p'))
            for e in list(p):
                if e.tag != w('pPr'):
                    p.remove(e)
            op = etree.SubElement(p, omml.m('oMathPara'))
            op.append(omml.omath(hs))
        data = trs[2:]
        assert len(data) == len(rows), (len(data), len(rows))
        for tr, vals in zip(data, rows):
            for tc, v in zip(tr.findall(w('tc')), vals):
                p = tc.find(w('p'))
                for e in list(p):
                    if e.tag != w('pPr'):
                        p.remove(e)
                if v != '':
                    p.append(self._run(v))
        self.out.append(tbl)
        self.P(style='Spacer')
        return n

    def figure(self, png, caption, width_cm=16.0):
        self.counters['fig'] += 1
        n = self.counters['fig']
        self.pic += 1
        name = f'media/image_p3_{n:02d}.png'
        self.files['word/' + name] = open(png, 'rb').read()
        rid = f'rIdP3fig{n}'
        rel = etree.SubElement(self.rels, '{%s}Relationship' % PKG_REL)
        rel.set('Id', rid)
        rel.set('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image')
        rel.set('Target', name)
        import struct
        data = self.files['word/' + name]
        wpx, hpx = struct.unpack('>II', data[16:24])
        cx = int(width_cm * EMU_CM)
        cy = int(cx * hpx / wpx)
        p = copy.deepcopy(self.t_pic)
        for e in p.iter():
            if e.tag.endswith('}extent') or e.tag.endswith('}ext'):
                if e.get('cx') is not None:
                    e.set('cx', str(cx))
                    e.set('cy', str(cy))
            if e.tag.endswith('}docPr') or e.tag.endswith('}cNvPr'):
                e.set('id', str(self.pic))
                e.set('name', f'Рисунок {n}' if e.tag.endswith('}docPr') else os.path.basename(png))
            if e.tag.endswith('}blip'):
                e.set('{%s}embed' % R_NS, rid)
        for e in p.iter(w('lastRenderedPageBreak')):
            e.getparent().remove(e)
        self.out.append(p)
        self.P(f'Рисунок {n} - {caption}', style='FigCaption')
        return n

    # ---- содержание
    def _toc_lines(self, pages):
        res = []
        tpl1 = next(p for p in self.body if p.tag == w('p') and self._style(p) == '10'
                    and self._text(p).startswith('2 '))
        tpl2 = self.toc_anchor
        for level, text, name in self.toc:
            p = copy.deepcopy(tpl1 if level == 1 else tpl2)
            hl = p.find(w('hyperlink'))
            hl.set(w('anchor'), name)
            ts = list(hl.iter(w('t')))
            ts[0].text = text
            ts[-1].text = str(pages.get(name, pages.get(text, '')))
            for it in hl.iter(w('instrText')):
                it.text = f' PAGEREF {name} \\h '
            res.append(p)
        return res

    @property
    def toc_all(self):
        """Все заголовки содержания по порядку: пункты 1-2 автора, затем пункт 3, заключение, источники."""
        return [(0, head, name) for _, head, name in self.toc_base] + self.toc

    def finish(self, path, pages=None):
        pages = pages or {}
        for e in self.out:
            self.sectPr.addprevious(e)
        seen = set()
        for el in self.doc.iter():
            pid = el.get(f'{{{W14}}}paraId')
            if pid is None:
                continue
            if pid in seen:
                el.attrib.pop(f'{{{W14}}}paraId')
                el.attrib.pop(f'{{{W14}}}textId', None)
            else:
                seen.add(pid)
        # номера страниц строк пунктов 1-2: правки аудита могут сдвинуть вёрстку
        for p, _, name in self.toc_base:
            if name in pages:
                list(p.find(w('hyperlink')).iter(w('t')))[-1].text = str(pages[name])
        anchor = self.toc_anchor
        for p in self._toc_lines(pages):
            anchor.addnext(p)
            anchor = p
        # удалить рисунки, на которые больше нет ссылок
        used = set(re.findall(rb'r:embed="([^"]+)"', etree.tostring(self.doc)))
        for rel in list(self.rels):
            if rel.get('Type', '').endswith('/image') and rel.get('Id').encode() not in used:
                self.files.pop('word/' + rel.get('Target'), None)
                self.rels.remove(rel)
        self.files['word/document.xml'] = etree.tostring(self.doc, xml_declaration=True, encoding='UTF-8',
                                                         standalone=True)
        self.files['word/_rels/document.xml.rels'] = etree.tostring(self.rels, xml_declaration=True,
                                                                    encoding='UTF-8', standalone=True)
        if getattr(self, 'noai_fixed', None) is not None and 'docProps/app.xml' in self.files:
            # статистика страниц и слов осталась от версии автора (22 страницы); Word пересчитает её при сохранении
            app = etree.fromstring(self.files['docProps/app.xml'])
            for e in list(app):
                if etree.QName(e).localname in ('Pages', 'Words', 'Characters', 'Lines', 'Paragraphs',
                                                'CharactersWithSpaces'):
                    app.remove(e)
            self.files['docProps/app.xml'] = etree.tostring(app, xml_declaration=True, encoding='UTF-8', standalone=True)
        names = [n for n in self.order if n in self.files] + [n for n in self.files if n not in self.order]
        os.makedirs(os.path.dirname(path), exist_ok=True)
        tmp = path + '.tmp'
        with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
            for n in names:   # постоянная дата записей: одинаковая сборка - одинаковые байты (git не видит ложных правок)
                z.writestr(zipfile.ZipInfo(n, date_time=(1980, 1, 1, 0, 0, 0)), self.files[n],
                           compress_type=zipfile.ZIP_DEFLATED)
        os.replace(tmp, path)
        return path


# ------------------------------------------------------------------------------------------------ содержание п. 3
def content(d):
    p1, p2, p3 = RES['p1'], RES['p2'], RES['p3']
    inp = RES['input']
    dia = p3['diaphragms']
    L2, L3 = dia[1]['L'], dia[2]['L']
    T1, R1, T2, R2 = p1['T1'], p1['R1'], p1['T2'], p1['R2']
    M = p1['M']
    ex, en, sec, ang = p3['exit'], p3['entrance'], p3['second_ray'], p3['angles']
    Sp = p2['S_prime']
    beta0 = p2['beta']
    T2R2 = [[T2[0][0] * R2[0][0] + T2[0][1] * R2[1][0], T2[0][1]], [R2[1][0], 1.0]]
    mat = lambda a: r'\m{%s & %s \\ %s & %s}' % (f(a[0][0]), f(a[0][1]), f(a[1][0]), f(a[1][1]))
    E = d.counters  # текущие счётчики
    rnd = lambda x: round(x, 6)                       # число, как оно показано в подстановке
    rndm = lambda a: [[rnd(x) for x in row] for row in a]
    mmul = lambda a, b: [[a[i][0] * b[0][j] + a[i][1] * b[1][j] for j in range(2)] for i in range(2)]

    def nx(x):
        # точные 0 и 1 элементов матриц звеньев - без знаков после запятой
        r_ = round(x)
        return str(int(r_)) if abs(x - r_) < 1e-12 and r_ in (0, 1) else f(x)
    matx = lambda a: r'\m{%s & %s \\ %s & %s}' % tuple(nx(v) for row in a for v in row)

    def meq(a, b, exact):
        # «=», если произведение показанных (округлённых) матриц совпадает с результатом в 6 знаках, иначе «≈»
        s_ = mmul(rndm(a), rndm(b))
        return '=' if all(f(s_[i][j]) == f(exact[i][j]) for i in range(2) for j in range(2)) else '≈'

    def eqs(shown, exact, n=6):
        # «=», если результат по показанным (округлённым) числам совпадает с точным в n знаках, иначе «≈»
        return '=' if f(shown, n) == f(exact, n) else '≈'
    fig7, fig8, fig9, fig10 = (E['fig'] + k for k in (1, 2, 3, 4))
    tab = lambda k: E['tab'] + k

    d.heading(1, '3 Положение и размеры апертурной диафрагмы, входного и выходного зрачков')
    d.P('Все части оптической системы, ограничивающие размеры пучков лучей (оправы линз, специальные преграды), '
        'называются диафрагмами. Диафрагма, которая наиболее ограничивает пучок лучей, выходящий из осевой точки '
        'предмета, называется апертурной диафрагмой (АД) [1].', ('mk', '§ 5.1, с. 36'))
    d.P('Параксиальное изображение апертурной диафрагмы в пространстве предметов, образованное частью оптической '
        'системы, расположенной перед АД, называется входным зрачком, а её параксиальное изображение в пространстве '
        'изображений, образованное частью системы после АД, - выходным зрачком. Если АД стоит перед всеми '
        'элементами системы, она сама является входным зрачком. Линейные увеличения в зрачках выражаются через '
        'диаметры апертурной диафрагмы ', ('$', 'D_{АД}'), ', входного ', ('$', 'D'), ' и выходного ', ('$', "D'"),
        ' зрачков:', ('mk', '§ 5.1, с. 37-40'))
    n_bop = d.formula(r"β_{ОР1}=\f{D_{АД}}{D},\t{     }β_{ОР2}=\f{D'}{D_{АД}},\t{     }β_{ОР}=β_{ОР1}β_{ОР2}=\f{D'}{D}.")
    d.P('В склеенном дуплете специальных диафрагм нет: ограничивать пучки лучей могут только края трёх '
        'преломляющих поверхностей, т. е. их световые диаметры. У поверхности склейки отдельной оправы нет - пучок '
        'на ней ограничивает край склеенных линз; для единообразия ограничение на каждой поверхности далее '
        'называется оправой этой поверхности. В задании указан один световой диаметр ', ('$', r'D_{св}=7,2\t{ мм}'),
        ', поэтому принимаем, что оправы всех поверхностей имеют одинаковый диаметр ',
        ('$', r'D_{1}=D_{2}=D_{3}=D_{св}=7,2\t{ мм}'),
        ' (так дуплет изображён на рисунке 1). В параксиальном приближении плоскость каждой оправы совмещается '
        'с плоскостью, касательной к соответствующей поверхности в её вершине.',
        ('mk', 'допущение по заданию и рис. 1; преломление в плоскостях вершин - § 3.4, с. 25'))

    # ---------------- 3.1
    d.heading(2, '3.1 Определение апертурной диафрагмы матричным методом')
    d.P('Выберем первую опорную плоскость ОП₁ на расстоянии ', ('$', 'R'), ' правее осевой точки предмета A - в вершине '
        'первой преломляющей поверхности, так что ', ('$', r'R=-S_{1}=45\t{ мм}'), ', - а вторую опорную плоскость '
        'ОП₍ᵢ₎ - в плоскости ', ('$', 'i'), '-й оправы (рисунок %d). Обозначим ' % fig7, ('$', 'L_{i}'),
        ' матрицу части оптической системы от ОП₁ до ', ('$', 'i'), '-й оправы. Луч, вышедший из точки A под углом ',
        ('$', 'α_{1}'), ' к оси (предмет в воздухе, ', ('$', 'n_{1}=1'), '), пересекает ОП₁ на высоте ',
        ('$', 'y_{ОП1}=Rα_{1}'), ', а плоскость ', ('$', 'i'), '-й оправы - на высоте ',
        ('$', r'y_{(i)}=α_{1}\p{L_{11}^{(i)}R+L_{12}^{(i)}}'), '. Наибольшая высота луча, пропускаемого ', ('$', 'i'),
        '-й оправой, равна ', ('$', r'D_{i}/2'), ', поэтому наибольший угол луча из осевой точки предмета, '
        'ограниченный ', ('$', 'i'), '-й оправой, равен', ('mk', '§ 5.2, с. 41-43, рис. 5.6, ф. (5.1)'))
    n_amax = d.formula(r'\p{α_{1max}}_{i}=\f{D_{i}}{2\p{L_{11}^{(i)}R+L_{12}^{(i)}}}.')
    d.P('Угол в формуле (%d) отсчитывается по правилу знаков матричной оптики (он положителен, если ось совмещается '
        'с лучом поворотом против часовой стрелки) [1]. Из всех диафрагм выбирается та, которой соответствует '
        'наименьший угол ' % n_amax, ('$', r'\p{α_{1max}}_{i}'),
        ': она сильнее остальных ограничивает пучок лучей из осевой точки предмета и является апертурной.',
        ('mk', 'правило знаков - § 4.1, с. 29; выбор АД - с. 43'))
    d.figure(os.path.join(ROOT, 'figures', 'fig07.png'),
             'Схема определения апертурной диафрагмы матричным методом (масштаб условный)', 16.0)
    d.P('Матрицы ', ('$', 'L_{i}'), ' составляются из матриц звеньев дуплета, найденных в п. 1.4, в порядке, '
        'обратном ходу луча. Преломление не меняет высоту луча в плоскости преломляющей поверхности, поэтому матрица '
        'преломления той поверхности, на которой стоит оправа, в ', ('$', 'L_{i}'), ' не входит. '
        'Расчёт выполняется по неокруглённым значениям, а в подстановках приведены округлённые числа (промежуточные '
        'величины - с шестью знаками после запятой); если результат, вычисленный по показанным числам, расходится с '
        'точным в последнем знаке, ставится знак «≈». '
        'Для оправы первой поверхности элементов системы перед ней нет:', ('mk', '§ 4.1, с. 31: y₂ = y₁'))
    d.formula(r'L_{1}=E=\m{1 & 0 \\ 0 & 1},\t{     }\p{α_{1max}}_{1}=\f{7,2}{2·\p{1·45+0}}=%s\t{ рад}.'
              % f(dia[0]['alpha_max']))
    d.P('Для оправы второй поверхности (перед ней - первая преломляющая поверхность и первая линза):')
    d.formula(r'L_{2}=T_{1}R_{1}=%s%s%s%s,' % (matx(T1), matx(R1), meq(T1, R1, L2), mat(L2)))
    d.formula(r'\p{α_{1max}}_{2}=\f{7,2}{2·\p{%s·45+%s}}%s\f{7,2}{2·%s}=%s\t{ рад}.'
              % (f(L2[0][0]), f(L2[0][1]), eqs(rnd(L2[0][0]) * 45 + rnd(L2[0][1]), dia[1]['LR']), f(dia[1]['LR']),
                 f(dia[1]['alpha_max'])))
    d.P('Для оправы третьей поверхности (перед ней - первая и вторая преломляющие поверхности и обе линзы):')
    d.formula(r'T_{2}R_{2}=%s%s%s%s,' % (matx(T2), matx(R2), meq(T2, R2, T2R2), mat(T2R2)))
    sgn = meq(T2R2, L2, L3)
    d.formula([r'L_{3}=T_{2}R_{2}T_{1}R_{1}=\p{T_{2}R_{2}}L_{2}=%s%s,' % (mat(T2R2), mat(L2)),
               r'L_{3}%s%s,' % (sgn, mat(L3))])
    d.formula(r'\p{α_{1max}}_{3}=\f{7,2}{2·\p{%s·45+%s}}%s\f{7,2}{2·%s}=%s\t{ рад}.'
              % (f(L3[0][0]), f(L3[0][1]), eqs(rnd(L3[0][0]) * 45 + rnd(L3[0][1]), dia[2]['LR']), f(dia[2]['LR']),
                 f(dia[2]['alpha_max'])))
    d.P('Результаты расчёта сведены в таблицу %d.' % tab(1))
    hdr = ['Оправа', [('$', 'D_{i}'), ', мм'], [('$', 'L_{11}^{(i)}')], [('$', 'L_{12}^{(i)}'), ', мм'],
           [('$', r'L_{11}^{(i)}R+L_{12}^{(i)}'), ', мм'], [('$', r'\p{α_{1max}}_{i}'), ', рад']]
    rows = [[f'{x["i"]}-й поверхности', ft(x['D'], 1), ft(x['L'][0][0]), ft(x['L'][0][1]), ft(x['LR']),
             ft(x['alpha_max'])] for x in dia]
    d.table('Определение апертурной диафрагмы матричным методом (R = 45 мм)', hdr, rows,
            [1905, 1000, 1350, 1500, 1900, 1700], mark='ф. (5.1), с. 43')
    d.P('Наименьший угол ', ('$', r'\p{α_{1max}}_{1}=%s\t{ рад}' % f(dia[0]['alpha_max'])),
        ' соответствует оправе первой поверхности. Следовательно, апертурной диафрагмой является оправа первой '
        'преломляющей поверхности: она расположена в плоскости вершины этой поверхности (', ('$', r'S_{АД}=0\t{ мм}'),
        ') и имеет диаметр ', ('$', r'D_{АД}=7,200\t{ мм}'), '. Физически это объясняется тем, что после первой '
        'поверхности лучи из точки A идут к оси: на второй и третьей поверхностях они проходят ближе к оси, чем на первой '
        '(таблица 5: ', ('$', r'h_{1}>h_{2}>h_{3}'), '), а диаметры всех оправ одинаковы.')
    n_chk = d.eq_next()
    d.P('Выбор апертурной диафрагмы проверим по ходу первого параксиального луча из осевой точки предмета '
        '(таблица 5). Высота луча на ', ('$', 'i'), '-й оправе ', ('$', r'y_{(i)}=α_{1}\p{L_{11}^{(i)}R+L_{12}^{(i)}}'),
        ' пропорциональна углу ', ('$', 'α_{1}'), ', поэтому для луча таблицы 5 (', ('$', r'|α_{1}|=%s' % f(abs(p2['alpha1']))),
        '; в таблице 5 угол записан по правилу знаков геометрической оптики и отрицателен, поэтому берётся его '
        'модуль) справедливо', ('mk', 'с. 42; правило знаков - с. 7 и 29'))
    d.formula(r'L_{11}^{(i)}R+L_{12}^{(i)}=\f{h_{i}}{|α_{1}|},\t{     }\p{α_{1max}}_{i}=|α_{1}|\f{D_{i}}{2h_{i}}.')
    chk = p3['check_first_ray']
    hdr = ['Оправа', [('$', 'h_{i}'), ', мм (табл. 5)'], [('$', r'D_{i}/2'), ', мм'],
           [('$', r'h_{i}/|α_{1}|'), ', мм'], [('$', r'\p{α_{1max}}_{i}'), ', рад']]
    rows = [[f'{c["i"]}-й поверхности', ft(c['h']), ft(inp['D_sv'] / 2, 1), ft(c['LR_from_h']), ft(c['alpha_max'])]
            for c in chk]
    d.P('Результаты проверки приведены в таблице %d. Значения ' % tab(1), ('$', r'L_{11}^{(i)}R+L_{12}^{(i)}'),
        ' и углы совпадают с найденными матричным методом (таблица %d), наименьший угол - у оправы первой '
        'поверхности.' % tab(0))
    d.table('Проверка выбора апертурной диафрагмы по ходу первого параксиального луча', hdr, rows,
            [1955, 2000, 1500, 2000, 1900])

    # ---------------- 3.2
    d.heading(2, '3.2 Положение и размеры входного и выходного зрачков матричным методом')
    d.P('Опорные плоскости ОП₁ и ОП₂ проводим через вершины первой и последней преломляющих поверхностей '
        '(рисунок %d). Обозначим ' % fig8, ('$', 'L_{s}'), ' матрицу части системы от первой поверхности до АД, ',
        ('$', 'Q_{s}'), ' - от АД до последней поверхности, ', ('$', 'P'), ' - расстояние от входного зрачка до ОП₁, ',
        ('$', "P'"), ' - от ОП₂ до выходного зрачка. Матрица преобразования между входным зрачком и АД (пространство '
        'предметов - воздух, ', ('$', 'n_{1}=1'), ') имеет вид',
        ('mk', '§ 5.2, с. 43-44, рис. 5.7'))
    d.formula(r'L_{s}\m{1 & P \\ 0 & 1}=\m{L_{11} & L_{11}P+L_{12} \\ L_{21} & L_{21}P+L_{22}}.')
    d.P('Входной зрачок и АД сопряжены, поэтому коэффициент ', ('$', 'B'), ' этой матрицы равен нулю, а коэффициент ',
        ('$', 'A'), ' равен линейному увеличению между ними:', ('mk', 'с. 44 (в тексте учебника опечатка «B … равен '
                                                                    'единице», по формуле на той же странице B = 0); с. 32'))
    n_in = d.formula(r'B=L_{11}P+L_{12}=0\t{   }⇒\t{   }P=-\f{L_{12}}{L_{11}},\t{     }β_{ОР1}=A=L_{11}.')
    d.P('Апертурная диафрагма - оправа первой поверхности; элементов системы перед ней нет, и ', ('$', 'L_{s}=E'), ':')
    d.formula(r'P=-\f{0}{1}=0\t{ мм},\t{     }β_{ОР1}=1,000,\t{     }D=\f{D_{АД}}{β_{ОР1}}=\f{7,2}{1}=7,200\t{ мм}.')
    d.P('Следовательно, входной зрачок совпадает с апертурной диафрагмой: он расположен в плоскости вершины первой '
        'поверхности (', ('$', r'S_{P}=-P=0\t{ мм}'), ') и имеет диаметр ', ('$', r'D=7,200\t{ мм}'), '.')
    d.P('Матрица преобразования между АД и выходным зрачком (пространство изображений - воздух, ', ('$', 'n_{4}=1'), '):',
        ('mk', 'с. 44-45'))
    d.formula(r"\m{1 & P' \\ 0 & 1}Q_{s}=\m{Q_{11}+P'Q_{21} & Q_{12}+P'Q_{22} \\ Q_{21} & Q_{22}}.")
    d.P('АД и выходной зрачок сопряжены, поэтому')
    d.formula(r"B=Q_{12}+P'Q_{22}=0\t{   }⇒\t{   }P'=-\f{Q_{12}}{Q_{22}},")
    d.formula(r"β_{ОР2}=A=Q_{11}+P'Q_{21}=\f{Q_{11}Q_{22}-Q_{12}Q_{21}}{Q_{22}}=\f{1}{Q_{22}}")
    d.P('(определитель ', ('$', 'Q_{s}'), ' равен единице: при координатах луча ', ('$', 'y'), ' и ', ('$', 'V=nα'),
        ' матрицы преломления и перемещения унимодулярны [1]). Апертурная диафрагма '
        'лежит в плоскости вершины первой поверхности, и преломление на этой поверхности происходит в той же '
        'плоскости, поэтому матрица ', ('$', 'Q_{s}'), ' от АД до последней поверхности совпадает с матрицей всего '
        'дуплета (9). Матрица ', ('$', 'R_{1}'), ' не меняет элементов ', ('$', 'Q_{12}'), ' и ', ('$', 'Q_{22}'),
        ', поэтому положение и размер выходного зрачка не зависят от того, отнесена ли она к ', ('$', 'Q_{s}'), ':',
        ('mk', 'унимодулярность - § 4.1, с. 29; подпись к рис. 5.7, с. 44'))
    d.formula(r'Q_{s}=M=R_{3}T_{2}R_{2}T_{1}R_{1}=%s.' % mat(M))
    d.formula(r"S_{P'}^{'}=P'=-\f{%s}{%s}=%s\t{ мм},"
              % (f(M[0][1]), f(M[1][1]), f(ex['S_P_prime'], 3)))
    d.formula(r'β_{ОР2}=\f{1}{%s}%s%s≈%s,' % (f(M[1][1]), eqs(1 / rnd(M[1][1]), ex['beta_op2']), f(ex['beta_op2']),
                                             f(ex['beta_op2'], 3)))
    d.formula(r"D'=β_{ОР2}D_{АД}=%s·7,2=%s\t{ мм}." % (f(ex['beta_op2']), f(ex['D_prime'], 3)))
    Mz = ex['M_zr']
    n_mzr = d.eq_next()
    d.P('Проверка: матрица преобразования между АД и выходным зрачком')
    d.formula(r"M_{зр}=\m{1 & %s \\ 0 & 1}%s%s%s" % (f(ex['S_P_prime']), mat(M),
                                                    meq([[1.0, ex['S_P_prime']], [0.0, 1.0]], M, Mz), mat(Mz)))
    d.P('имеет коэффициент ', ('$', 'B=0'), ' - плоскости АД и выходного зрачка сопряжены - и определитель ',
        ('$', r'%s·%s-0·\p{%s}%s%s' % (f(Mz[0][0]), f(Mz[1][1]), f(Mz[1][0]),
                                       eqs(rnd(Mz[0][0]) * rnd(Mz[1][1]), ex['det_M_zr']), f(ex['det_M_zr']))),
        ', как у произведения унимодулярных матриц. Линейное увеличение в зрачках по формуле (%d): ' % n_bop,
        ('$', r'β_{ОР}=β_{ОР1}β_{ОР2}=1,000·%s=%s' % (f(ex['beta_op2']), f(ex['beta_op'], 3))), '.')
    d.P('Отрицательный знак отрезка ', ('$', r"S_{P'}^{'}=%s\t{ мм}" % f(ex['S_P_prime'], 3)),
        ' означает, что выходной зрачок лежит левее последней поверхности - на расстоянии ',
        ('$', r"d_{1}+d_{2}+S_{P'}^{'}=4,0-%s%s%s\t{ мм}"
         % (f(-ex['S_P_prime']), eqs(4.0 - rnd(-ex['S_P_prime']), ex['from_first_surface'], 3),
            f(ex['from_first_surface'], 3))),
        ' правее первой поверхности, т. е. внутри первой линзы (', ('$', r'%s\t{ мм}<d_{1}=2,5\t{ мм}'
                                                                     % f(ex['from_first_surface'], 3)),
        '). Лучи в пространстве изображений через него не проходят - через него проходят их продолжения, поэтому '
        'выходной зрачок мнимый. Он прямой, поскольку ', ('$', r'β_{ОР2}>0'), ', и немного больше апертурной '
        'диафрагмы, поскольку ', ('$', r'β_{ОР2}=%s>1' % f(ex['beta_op2'])), '.')
    d.figure(os.path.join(ROOT, 'figures', 'fig08.png'),
             'Схема определения положения входного и выходного зрачков матричным методом', 16.0)

    # ---------------- 3.3
    d.heading(2, '3.3 Расчёт с помощью второго параксиального луча')
    d.P('Если положение апертурной диафрагмы известно, положение зрачков можно определить расчётом второго '
        'параксиального луча, проходящего через центр АД [1]. В рассматриваемой системе апертурная диафрагма '
        'расположена перед всеми преломляющими элементами, т. е. в пространстве предметов. Части системы перед АД '
        'нет, поэтому входной зрачок совпадает с апертурной диафрагмой: ', ('$', r'S_{P}=0\t{ мм}'), ', ',
        ('$', r'D=D_{АД}=7,200\t{ мм}'), '. Для определения выходного зрачка второй параксиальный луч проводится '
        'через центр АД в прямом ходе через всю систему; точка пересечения оси с этим лучом в пространстве '
        'изображений или с его продолжением является центром выходного зрачка ', ('$', "P'"), '.', ('mk', '§ 5.2, с. 45, «Расчётный способ», случай А'))
    d.P('Расчёт ведётся по формуле (3.14) учебника [1], дополненной формулой перехода к следующей поверхности '
        '(аналогично формулам (1) для первого луча):', ('mk', '§ 3.4, с. 25, ф. (3.14)'))
    d.formula(r'β_{k+1}n_{k+1}=β_{k}n_{k}+H_{k}\f{n_{k+1}-n_{k}}{r_{k}},\t{     }H_{k+1}=H_{k}-β_{k+1}d_{k},')
    d.P('где ', ('$', 'H_{k}'), ' - высота второго луча на ', ('$', 'k'), '-й поверхности, ', ('$', 'β_{k}'),
        ' - угол луча с осью (по правилу знаков геометрической оптики [1]). Луч проходит через центр АД, поэтому ',
        ('$', 'H_{1}=0'), '; угол ', ('$', 'β_{1}'), ' в параксиальном расчёте можно взять любой, кроме нулевого (при ',
        ('$', 'β_{1}=0'), ' луч шёл бы вдоль оси, и положение зрачка не определялось бы). Выберем его так, чтобы '
        'луч вышел из верхней точки предмета B (', ('$', r'y_{1}=10\t{ мм}'), ', ', ('$', r'S_{1}=-45\t{ мм}'),
        '): тогда второй параксиальный луч - главный луч пучка, идущего из точки B, и по нему можно дополнительно '
        'проверить размер изображения. Луч идёт сверху вниз, для совмещения оси с лучом её нужно повернуть по часовой '
        'стрелке, угол положителен (рисунок %d):' % fig9, ('mk', 'правило знаков - § 1.3, с. 7; β = H/S_P - с. 25'))
    d.formula(r'H_{1}=0,\t{     }β_{1}=-\f{y_{1}}{S_{1}}=-\f{10}{-45}=%s.' % f(sec['beta1']))
    d.P('Результаты расчёта хода второго параксиального луча сведены в таблицу %d. Величины ' % tab(1), ('$', 'r'),
        ', ', ('$', 'd'), ', ', ('$', 'βd'), ' и ', ('$', 'H'), ' приведены в миллиметрах, ', ('$', r'δn/r'),
        ' в обратных миллиметрах, ', ('$', 'β'), ', ', ('$', 'βn'), ' и ', ('$', r'δ\p{βn}'), ' в радианах; величины ',
        ('$', 'n'), ' и ', ('$', 'δn'), ' безразмерны.')
    rows = [['', ft(1.0), '', '', '', ft(sec['beta1']), ft(sec['beta1']), '', '', '']]
    for r_ in sec['ray']['rows']:
        rows.append([ft(r_['r'], 1), ft(r_['n']), ft(r_['dn']), ft(r_['dn_r']), ft(r_['d_an']), ft(r_['an']),
                     ft(r_['a']), ft(r_['d'], 1) if 'd' in r_ else '', ft(r_['ad']) if 'ad' in r_ else '', ft(r_['h'])])
    d.ray_table('Второй параксиальный луч через центр апертурной диафрагмы (H₁ = 0, β₁ = %s)' % ft(sec['beta1']),
                rows, mark='ф. (3.14), с. 25')
    rl = sec['ray']['rows'][-1]
    d.P('Положение центра выходного зрачка относительно последней поверхности находится из соотношения ',
        ('$', r"β'=H/S_{P'}^{'}"), ', где ', ('$', r"β_{3}^{'}=β_{4}"), ' - угол луча после последней поверхности, ',
        ('$', 'H_{3}'), ' - его высота на ней, а линейное увеличение в зрачках - из инварианта Лагранжа-Гельмгольца '
        '(2.8) [1], '
        'записанного для сопряжённых плоскостей входного и выходного зрачков:', ('mk', 'с. 25; ф. (2.8), с. 17'))
    d.formula(r"S_{P'}^{'}=\f{H_{3}}{β_{3}^{'}}=\f{%s}{%s}=%s\t{ мм},"
              % (f(rl['h']), f(rl['a']), f(sec['S_P_prime'], 3)))
    d.formula(r"β_{ОР}=\f{n_{1}β_{1}}{n_{4}β_{3}^{'}}=\f{%s}{%s}%s%s≈%s,"
              % (f(sec['beta1']), f(rl['a']), eqs(rnd(sec['beta1']) / rnd(rl['a']), sec['beta_op']), f(sec['beta_op']),
                 f(sec['beta_op'], 3)))
    d.formula(r"D'=β_{ОР}D=%s·7,2=%s\t{ мм}." % (f(sec['beta_op']), f(sec['D_prime'], 3)))
    d.P('Отрезок ', ('$', r"S_{P'}^{'}"), ' отрицателен: ось пересекает не сам вышедший из системы луч, а его обратное '
        'продолжение, т. е. выходной зрачок мнимый (рисунок %d).' % fig9)
    d.P('Контроль согласованности с п. 2: в плоскости изображения (', ('$', r"S'=%s\t{ мм}" % f(Sp, 3)),
        ') главный луч должен прийти в точку ', ('$', "B'"), '. Его высота')
    d.formula(r"y'=H_{3}-β_{3}^{'}S'=%s-%s·%s%s%s\t{ мм}"
              % (f(rl['h']), f(rl['a']), f(Sp), eqs(rnd(rl['h']) - rnd(rl['a']) * rnd(Sp), sec['y_image'], 3),
                 f(sec['y_image'], 3)))
    d.P('совпадает с размером изображения, найденным в п. 2 (формулы (19) и (26)).')
    d.figure(os.path.join(ROOT, 'figures', 'fig09.png'),
             'Ход второго параксиального луча через дуплет и положение выходного зрачка', 16.0)

    # ---------------- 3.4
    d.heading(2, '3.4 Сравнение результатов')
    d.P('Результаты, полученные матричным методом и с помощью параксиальных лучей (выбор АД проверен первым '
        'параксиальным лучом, зрачки найдены вторым), сведены в таблицу %d и совпадают.' % tab(1))
    hdr = ['Величина', 'Матричный метод', 'Параксиальные лучи']
    rows = [['Апертурная диафрагма', 'оправа %d-й поверхности' % p3['ad_index'],
             'оправа %d-й поверхности' % sec['ad_index']],
            [[('$', 'S_{АД}'), ', мм'], ft(p3['S_AD'], 3), ft(sec['S_AD'], 3)],
            [[('$', 'D_{АД}'), ', мм'], ft(p3['D_AD'], 3), ft(sec['D_AD'], 3)],
            [[('$', 'S_{P}'), ', мм'], ft(en['S_P'], 3), ft(sec['S_P'], 3)],
            [[('$', 'D'), ', мм'], ft(en['D'], 3), ft(sec['D'], 3)],
            [[('$', "S_{P'}^{'}"), ', мм'], ft(ex['S_P_prime'], 3), ft(sec['S_P_prime'], 3)],
            [[('$', 'β_{ОР}')], ft(ex['beta_op'], 3), ft(sec['beta_op'], 3)],
            [[('$', "D'"), ', мм'], ft(ex['D_prime'], 3), ft(sec['D_prime'], 3)]]
    d.table('Положение и размеры апертурной диафрагмы, входного и выходного зрачков', hdr, rows, [3100, 3127, 3128],
            fs=24)
    d.P('Апертурный угол в пространстве предметов - угол между осью и апертурным лучом, идущим из осевой точки '
        'предмета A через край входного зрачка; в пространстве изображений - угол между осью и апертурным лучом, '
        'приходящим в осевую точку изображения ', ('$', "A'"), '. Выходной зрачок здесь мнимый, поэтому через его край '
        'проходит не сам этот луч, а его обратное продолжение [1]:', ('mk', 'с. 36 (2tgσA = |DАД/a|), с. 40'))
    d.formula(r'\t{tg}σ_{A}=\f{D}{2·\p{S_{P}-S_{1}}}=\f{7,2}{2·45}=%s,\t{     }σ_{A}=%s°,'
              % (f(ang['tg_sigma_A']), f(ang['sigma_A_deg'], 3)))
    d.formula(r"\t{tg}σ_{A}^{'}=\f{D'}{2·\p{S'-S_{P'}^{'}}}=\f{%s}{2·\p{%s+%s}}%s%s,\t{     }σ_{A}^{'}=%s°."
              % (f(ex['D_prime']), f(Sp), f(-ex['S_P_prime']),
                 eqs(rnd(ex['D_prime']) / (2 * (rnd(Sp) + rnd(-ex['S_P_prime']))), ang['tg_sigma_A_prime']),
                 f(ang['tg_sigma_A_prime']),
                 f(ang['sigma_A_prime_deg'], 3)))
    d.P('Значение ', ('$', r'\t{tg}σ_{A}'), ' совпадает с наименьшим углом ', ('$', r'\p{α_{1max}}_{1}'),
        ' из п. 3.1: в параксиальной области угол принимается равным своему тангенсу, а градусная мера апертурных '
        'углов найдена по их тангенсам.')
    d.P('Проверка по соотношению ', ('$', r"γ_{0}\t{tg}σ_{A}=\t{tg}σ_{A}^{'}"), ' [1]: для системы в воздухе угловое '
        'увеличение ', ('$', r'γ_{0}=1/β_{0}'), ' (формула (2.12) учебника), поэтому в абсолютных величинах',
        ('mk', 'с. 40; ф. (2.12), с. 18'))
    d.formula(r"\f{\t{tg}σ_{A}}{|β_{0}|}=\f{%s}{%s}%s%s=\t{tg}σ_{A}^{'}."
              % (f(ang['tg_sigma_A']), f(-beta0), eqs(rnd(ang['tg_sigma_A']) / rnd(-beta0), ang['gamma0_tgA']),
                 f(ang['gamma0_tgA'])))
    d.P('Ход апертурных лучей из осевой точки предмета и главного луча из точки B через всю систему показан на '
        'рисунке %d.' % fig10)
    d.figure(os.path.join(ROOT, 'figures', 'fig10.png'),
             'Ход апертурных лучей и главного луча через систему (масштаб по вертикали увеличен в 2 раза)', 16.0)
    vg = p3['vignetting_B']
    low, lim, vex = vg['edges'][1], vg['limits'], vg['example']
    assert low['stopped_by'] == 2 and vg['edges'][0]['stopped_by'] is None
    d.P('Апертурная диафрагма определяется для пучка лучей из осевой точки предмета. Нижнюю часть наклонного пучка '
        'из точки B срезают оправы второй и третьей поверхностей. Луч из B через нижний край АД встречает вторую '
        'поверхность на высоте ', ('$', r'%s\t{ мм}' % f(low['h'][1], 3)), ', т. е. за пределами её оправы '
        '(полудиаметр 3,6 мм), и задерживается ею. Третья оправа ограничивает пучок сильнее: через систему проходят '
        'только лучи из B, пересекающие плоскость АД выше ', ('$', r'%s\t{ мм}' % f(lim['3'], 3)),
        ' (вторая оправа задерживает лучи ниже ', ('$', r'%s\t{ мм}' % f(lim['2'], 3)), '). Например, луч, '
        'пересекающий АД на высоте ', ('$', r'%s\t{ мм}' % f(vex['y_AD'], 1)), ', проходит вторую оправу на высоте ',
        ('$', r'%s\t{ мм}' % f(vex['h'][1], 3)), ' и задерживается третьей на высоте ',
        ('$', r'%s\t{ мм}' % f(vex['h'][2], 3)), '. Верхнюю часть пучка оправы не ограничивают. Это виньетирование [1]; '
        'его расчёт заданием не предусмотрен, поэтому на рисунке %d для точки B показан только главный луч.' % fig10,
        ('mk', '§ 5.4, с. 47'))

    # ---------------- заключение и источники
    r1 = p1['ray']
    d.heading(1, 'Заключение')
    d.P('В курсовой работе выполнен параксиальный расчёт склеенного дуплета (вариант № 10) двумя независимыми '
        'методами - расчётом параксиальных лучей и матричным методом. Результаты, полученные обоими методами, '
        'совпали.')
    d.P('1. Определены кардинальные элементы дуплета: фокусные расстояния ', ('$', r"f'=%s\t{ мм}" % f(r1['f_prime'], 3)),
        ' и ', ('$', r'f=%s\t{ мм}' % f(r1['f'], 3)), ', фокальные отрезки ',
        ('$', r"S_{F'}^{'}=%s\t{ мм}" % f(r1['SF_prime'], 3)), ' и ', ('$', r'S_{F}=%s\t{ мм}' % f(r1['SF'], 3)),
        ', положения главных плоскостей ', ('$', r"S_{H'}^{'}=%s\t{ мм}" % f(r1['SH_prime'], 3)), ' и ',
        ('$', r'S_{H}=%s\t{ мм}' % f(r1['SH'], 3)), '; система находится в воздухе, поэтому узловые точки совпадают с '
        'главными. Правильность расчёта подтверждена совпадением результатов двух '
        'независимых методов (таблица 4).')
    d.P('2. Рассчитаны положение и размер изображения предмета высотой ', ('$', r'y_{1}=10\t{ мм}'),
        ', расположенного на расстоянии ', ('$', r'S_{1}=-45\t{ мм}'), ': изображение действительное, перевёрнутое, '
        'увеличенное (', ('$', r'β_{0}=%s' % f(beta0, 4)), '), имеет высоту ', ('$', r"y'=%s\t{ мм}" % f(p2['y_prime'], 3)),
        ' и находится на расстоянии ', ('$', r"S'=%s\t{ мм}" % f(Sp, 3)), ' за последней поверхностью системы.')
    d.P('3. Матричным методом установлено, что апертурной диафрагмой является оправа первой преломляющей поверхности '
        '(', ('$', r'D_{АД}=7,200\t{ мм}'), '); выбор подтверждён ходом первого параксиального луча. Входной зрачок '
        'совпадает с апертурной диафрагмой (', ('$', r'S_{P}=0\t{ мм}'), ', ', ('$', r'D=7,200\t{ мм}'), '). Выходной '
        'зрачок - мнимый, прямой, расположен внутри первой линзы на расстоянии ',
        ('$', r"S_{P'}^{'}=%s\t{ мм}" % f(ex['S_P_prime'], 3)), ' от последней поверхности, его диаметр ',
        ('$', r"D'=%s\t{ мм}" % f(ex['D_prime'], 3)), ', линейное увеличение в зрачках ',
        ('$', r'β_{ОР}=%s' % f(ex['beta_op'], 3)), '. Матричный метод и расчёт второго параксиального луча дали '
        'одинаковые результаты. Апертурные углы: ', ('$', r'σ_{A}=%s°' % f(ang['sigma_A_deg'], 3)), ', ',
        ('$', r"σ_{A}^{'}=%s°" % f(ang['sigma_A_prime_deg'], 3)), '.')
    d.heading(1, 'Список использованных источников')
    d.P('1. Евтихиева О.А. Геометрическая оптика: учеб. пособие / О.А. Евтихиева. - М.: Издательство МЭИ, 2021. - 60 с.')


# ------------------------------------------------------------------------------------------------ рендер
def render(docx, outdir=RENDER, fmt='pdf'):
    """Рендер LibreOffice: pdf - для осмотра и номеров страниц, odt - для проверки ширины формул (check_docx)."""
    os.makedirs(outdir, exist_ok=True)
    subprocess.run([SOFFICE, '--headless', '--convert-to', fmt, '--outdir', outdir, docx], check=True,
                   capture_output=True, timeout=300)
    return os.path.join(outdir, os.path.splitext(os.path.basename(docx))[0] + '.' + fmt)


def find_pages(pdf, toc):
    import pymupdf
    doc = pymupdf.open(pdf)
    texts = [re.sub(r'\s+', ' ', pg.get_text()) for pg in doc]
    pages = {}
    start = 3
    for level, text, name in toc:
        key = re.sub(r'\s+', ' ', text)
        for i in range(start, len(texts)):
            if key in texts[i]:
                pages[name] = i + 1
                start = i
                break
    return pages


def build(draft, pages=None, path=None, noai=False):
    d = Doc(draft)
    content(d)
    if noai:
        d.noai()
    path = path or (NOAI if noai else DRAFT if draft else FINAL)
    d.finish(path, pages)
    return d, path


def main():
    args = set(sys.argv[1:]) or {'--all'}
    pages = json.load(open(PAGES, encoding='utf-8')) if os.path.exists(PAGES) else {}
    if '--all' in args:
        os.makedirs(RENDER, exist_ok=True)
        tmp = os.path.join(RENDER, 'pass1.docx')
        d, _ = build(False, {}, tmp)
        pdf = render(tmp)
        pages = find_pages(pdf, d.toc_all)
        json.dump(pages, open(PAGES, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
        missing = [t for _, t, n in d.toc_all if n not in pages]
        if missing:
            print('не найдены страницы заголовков:', missing)
        args = {'--final', '--draft', '--noai'}
        os.remove(tmp)
        os.remove(pdf)
    for a in ('--final', '--draft'):
        if a in args:
            d, path = build(a == '--draft', pages)
            pdf = render(path)
            if a == '--final':
                render(path, fmt='odt')
            print(f'{os.path.relpath(path, ROOT)}: рисунки {d.base_last["fig"] + 1}-{d.counters["fig"]}, таблицы '
                  f'{d.base_last["tab"] + 1}-{d.counters["tab"]}, формулы ({d.base_last["eq"] + 1})-({d.counters["eq"]}); '
                  f'правки аудита п. 1-2: {len(d.fixed)} ({", ".join(sorted(set(d.fixed)))}); '
                  f'тире автора -> дефис: {d.hyphens}; '
                  f'PDF {os.path.relpath(pdf, ROOT)}')
    if '--final' in args:
        shutil.copy(os.path.join(RENDER, os.path.splitext(os.path.basename(FINAL))[0] + '.pdf'),
                    os.path.join(ROOT, 'output', os.path.splitext(os.path.basename(FINAL))[0] + '.pdf'))
    if '--noai' in args:
        # свой проход для номеров страниц: правки стиля сдвигают вёрстку
        tmp = os.path.join(RENDER, 'pass1_noai.docx')
        d, _ = build(False, {}, tmp, noai=True)
        pdf = render(tmp)
        pages_n = find_pages(pdf, d.toc_all)
        os.remove(tmp)
        os.remove(pdf)
        d, path = build(False, pages_n, noai=True)
        pdf = render(path)
        render(path, fmt='odt')
        shutil.copy(pdf, os.path.join(ROOT, 'output', os.path.basename(pdf)))
        print(f'{os.path.relpath(path, ROOT)}: правки «без ИИ»: {len(d.noai_fixed)}; индексов Unicode -> формат Word: '
              f'{d.subs}; PDF {os.path.relpath(pdf, ROOT)}')


if __name__ == '__main__':
    main()
