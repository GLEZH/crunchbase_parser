# Crunchbase parser

## Setup

```bash
python -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
```

## Usage

Скрипт работает через реальный API `v4/data/searches/organization.companies`.

Можно положить переменные в `.env`:

```bash
.venv/bin/python crunchbase_parser.py
```

Для автообновления куки можно передать логин и пароль:

```bash
CRUNCHBASE_EMAIL=you@example.com
CRUNCHBASE_PASSWORD=your_password
CRUNCHBASE_HEADLESS=true
```

Если `CRUNCHBASE_COOKIE` отсутствует, скрипт попробует залогиниться через браузер и обновить `.env` сам.

Или явно:

```bash
.venv/bin/python crunchbase_parser.py \
  --cookie 'cid=...; authcookie=...; trustcookie=...' \
  --client-app-instance-id '1048278f-ea06-4b65-8a6b-5bb9f3791ec3' \
  --pages 3
```

## Large Downloads

Для больших выгрузок используйте чанки и checkpoint:

```bash
.venv/bin/python crunchbase_parser.py --resume
```

По умолчанию:

- чанки по `5000` строк
- файлы складываются в `output/chunks/`
- manifest пишется в `output/crunchbase_manifest.json`
- checkpoint пишется в `output/crunchbase_checkpoint.json`

варианты:

```bash
.venv/bin/python crunchbase_parser.py --chunk-size 10000 --resume
.venv/bin/python crunchbase_parser.py --pages 100 --resume
```

## Output

- `output/crunchbase_companies.csv` - плоский CSV
- `output/crunchbase_companies.json` - JSON со всеми строками
- `output/crunchbase_companies.xlsx` - Excel-таблица с фильтрами и форматированием
- `output/crunchbase_last_response.json` - последний сырой ответ API для отладки
- `output/chunks/` - чанки для больших выгрузок
- `output/crunchbase_manifest.json` - список всех сохраненных чанков
- `output/crunchbase_checkpoint.json` - точка продолжения для `--resume`
