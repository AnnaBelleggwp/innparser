innparser
===========

Простой парсер: берёт ИНН(ы), открывает rusprofile.ru, находит карточку компании и извлекает «Юридический адрес». Результат сохраняется в Excel (`.xlsx`). Работает «тихо» (без окна браузера) по умолчанию.

Быстрый старт
-------------

1) Скачайте код (или склонируйте репозиторий) в любую папку.
2) Подготовьте файл с ИНН: отредактируйте `scripts/inns.txt` — по одному ИНН в строке (10 или 12 цифр). Лишние символы будут отброшены.
3) Запустите:
   - macOS / Linux: `bash scripts/run.sh`
   - Windows: двойной клик по `scripts/run.bat` или в терминале `scripts\\run.bat`
4) Готово: появится файл `rusprofile.xlsx` рядом с папкой `scripts`.

Скрипт сам создаст виртуальное окружение, поставит зависимости и нужный браузер (Playwright Chromium).

Ручной запуск
-------------

- macOS / Linux:
  - `python3 -m venv .venv && source .venv/bin/activate`
  - `pip install -r scripts/requirements.txt`
  - `python -m playwright install chromium`
  - `python scripts/rusprofile_scraper.py --inn-file scripts/inns.txt --output rusprofile.xlsx`

- Windows (PowerShell/Командная строка):
  - `python -m venv .venv`
  - `./.venv/Scripts/activate` (PowerShell) или `.venv\\Scripts\\activate` (cmd)
  - `pip install -r scripts/requirements.txt`
  - `python -m playwright install chromium`
  - `python scripts\\rusprofile_scraper.py --inn-file scripts\\inns.txt --output rusprofile.xlsx`

Полезные флаги
--------------

- `--headed` — показать окно браузера (по умолчанию скрыто, headless).
- `--slowmo 200` — замедлить действия для стабильности (мс).
- `--max-retries 1` — сколько раз повторять, если попали на «общую» страницу сайта (по умолчанию 3; для скорости ставьте 1).
- `--timeout 12000` — общий таймаут действий Playwright (мс).
- `--no-dropdown` — игнорировать выпадающие подсказки (для ИНН не нужны).

Пример:

`python scripts/rusprofile_scraper.py --inn-file scripts/inns.txt --output rusprofile.xlsx --max-retries 1 --timeout 8000`

Результат
---------

В `rusprofile.xlsx` сохраняются колонки:
- `timestamp` — дата/время
- `query` — исходный ИНН
- `company_name` — название компании
- `legal_address` — найденный юридический адрес (или ближайший адресный фоллбек)
- `company_url` — ссылка на карточку компании

Советы по стабильности
----------------------

- Если сайт показывает защиту/капчу — попробуйте запустить со включённым окном (`--headed`) и небольшим замедлением (`--slowmo 200`).
- Для максимальной скорости уменьшите `--max-retries` и `--timeout`.

Публикация на GitHub
--------------------

Я не могу создать репозиторий в вашем аккаунте без токена доступа. Выберите вариант:

Вариант A. Создать репозиторий вручную
1) Зайдите в GitHub → New Repository → имя: `innparser` → Create repository.
2) В папке проекта выполните:

```
git init
git add .
git commit -m "Add INN parser (Playwright + Excel)"
git branch -M main
git remote add origin <URL_ВАШЕГО_РЕПОЗИТОРИЯ>
git push -u origin main
```

Вариант B. Через токен (скрипт)
1) Создайте GitHub Personal Access Token (classic) со scope `repo`.
2) Экспортируйте переменные и запустите скрипт создания/публикации:

- macOS / Linux:

```
export GITHUB_USER=ВАШ_ЛОГИН
export GITHUB_TOKEN=ВАШ_TOKEN
bash scripts/publish_to_github.sh innparser
```

- Windows (PowerShell):

```
$env:GITHUB_USER="ВАШ_ЛОГИН"
$env:GITHUB_TOKEN="ВАШ_TOKEN"
scripts/publish_to_github.bat innparser
```

Лицензия
--------

Без лицензии (по умолчанию все права защищены). При необходимости добавьте файл LICENSE.
