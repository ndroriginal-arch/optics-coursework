# Окружение: инструменты и новая машина

Проверено 2026-12-09 командами `python --version`, `codex --version`, `agy --version`, `gemini --version`, `gh auth status`,
`git --version`. Факт об окружении записывать сюда только после такой проверки.

## Машина 1
- Windows Server 2025 (10.0.26100), PowerShell 5.1, Git Bash (инструмент Bash), приложение Claude (вкладка Code).
- Python 3.14.10 - `C:\Users\Administrator\AppData\Local\Programs\Python\Python314\python.exe`; пакеты: lxml, python-docx 1.2.0,
  numpy, matplotlib (шрифты STIX), pymupdf 2.1 (рендер страниц учебника и PDF-проверок).
- LibreOffice 26.8 - `C:\Program Files\LibreOffice\program\soffice.com`: рендер docx -> PDF для проверки вёрстки. Вёрстка
  LibreOffice близка к Word, но не равна ей (переносы страниц, ширина формул) - номера страниц в содержании проверять в Word.
- Codex CLI 0.177.4 - `C:\Users\Administrator\AppData\Roaming\npm\codex.cmd`; модель `gpt-6.3-astra`; тест 2026-12-13 - ответ
  получен (0.170.0 модель `gpt-6.3-astra` не принимает).
  Codex читает файлы через PowerShell 5.1, вывод консоли которого не в UTF-8: без подсказки первое чтение даёт кракозябры
  (журналы кругов 2026-12-09); `tools/review.py` дописывает к промпту `CODEX_HINT` - читать файлы внешней программой
  (`cmd /c type`, `git show`), не `Get-Content`.
- Antigravity CLI 1.5.25 - `C:\Users\Administrator\AppData\Local\agy\bin\agy.exe`; модели `gemini-4-neon-xhigh`,
  `gemini-4-neon-high`. 2026-12-09: первый тест - ответ получен, следующие - «Eligibility check failed … not currently
  available in your location». После входа пользователя круги ревью отвечают, как правило, с первой
  попытки; в режиме `-p` вызов инструмента рецензентом отклоняется - ответа нет, нужен повторный запуск (так было в
  p3_r1). Доступ может плавать; ограничение не обходится, статус ревью записывается как есть. В режиме `-p` инструменты
  запрещены (запрос разрешения автоматически отклоняется): материал - в тексте промпта.
- Gemini CLI 0.72.0 (`gemini`) - 2026-12-09: «This client is no longer supported for Gemini Code Assist for individuals»;
  не используется (решение пользователя: Antigravity CLI).
- git 2.56, gh (вошёл пользователь, учётная запись этой машины); `pdftotext` - Git Bash `/ucrt64/bin` (учебник - скан, текста
  не даёт).
- Настольной Word на машине нет: docx проверяется рендером LibreOffice и текстовым дампом `calc/dump_docx.py`.

Проверка: `python -c "import lxml, docx, numpy, matplotlib, pymupdf"`, `codex --version`, `agy --version` без ошибки.

## Новая машина
1. `git clone https://github.com/ndroriginal-arch/optics-coursework`.
2. Python 3.10+ и `pip install lxml python-docx numpy matplotlib pymupdf`; LibreOffice (путь к `soffice.com` - в
   `calc/build_docx.py`, константа `SOFFICE`).
3. Codex и Antigravity - вход выполняет пользователь.
4. Проверка: `python tools/check_all.py`.
