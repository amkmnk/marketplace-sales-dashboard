# Маржинальность и рентабельность маркетплейсов

Streamlit-дашборд по продажам Ozon, Wildberries и Яндекс Маркет:
сводка по юрлицам и артикулам, фильтры, KPI, графики, выгрузка в CSV.

## Локальный запуск

```bash
pip install -r requirements.txt
python3 build_summary.py      # собирает сводную из выгрузок Indeepa в data/
streamlit run dashboard.py
```

## Публикация (Streamlit Community Cloud)

1. Создайте приложение на https://share.streamlit.io из этого репозитория,
   основной файл — `dashboard.py`.
2. В настройках приложения → Secrets вставьте содержимое локального
   `secrets_template.toml` (сервисный аккаунт Google + `spreadsheet_id`).
3. Облачный дашборд читает лист «Детализация» из Google Sheets
   и обновляется после каждого запуска `upload_to_gsheet.py`.

## Файлы

- `dashboard.py` — Streamlit-приложение.
- `build_summary.py` — сборка сводной (Excel + CSV + JSON) из выгрузок в `data/`.
- `upload_to_gsheet.py` — загрузка сводной в Google Sheets через сервисный аккаунт.

Секреты (`credentials.json`, `secrets_template.toml`) и данные в репозиторий
не входят и добавлены в `.gitignore`.
