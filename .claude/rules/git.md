# Git и GitHub

Репозиторий — `https://github.com/ndroriginal-arch/optics-coursework` (публичный, ветка `main`), локально —
`C:\Users\Administrator\Desktop\optics-coursework` (подключён к `origin` 2026-12-09). Коммит и push в `origin main` от
учётной записи этой машины разрешены пользователем 2026-12-09. Запреты исполняет клиент по `.claude/settings.json`.

## Что в git
- Всё, кроме закрытого `.gitignore`: временные рендеры (`output/render/`), `__pycache__/`, блокировки офисных программ.
- Сдаваемый docx, черновик с пометками, рисунки, `results.json`, промпты и ответы ревью — в git: по истории видно, что и
  когда менялось. Учебник уже лежит в публичном репозитории (добавлен пользователем) — не удалять и не дублировать.
- Концы строк — `.gitattributes`: текст LF, docx, pdf, png — двоичные.

## Коммит
1. Когда: закрыта фаза плана или этап задачи — сразу, не копить.
2. Перед коммитом — `python tools/check_all.py`.
3. `git add` поимённо; `git diff --cached --stat` — нет паролей, токенов и личных данных.
4. Сообщение по-русски — что изменилось и зачем; файлом через Write в scratchpad, затем `git commit -F <файл>`.
5. `git push origin main`; `--force` запрещён. Отказ push — сказать пользователю, не обходить.

Проверка: `git status` чист, `git log origin/main -1` = локальный HEAD.
