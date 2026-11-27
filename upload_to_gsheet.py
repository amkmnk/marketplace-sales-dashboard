# -*- coding: utf-8 -*-
"""
Загрузка сводной таблицы в Google Sheets через сервисный аккаунт Google.

Подготовка (один раз):
  1. В Google Cloud Console создайте проект, включите API:
     Google Sheets API и Google Drive API.
  2. Создайте сервисный аккаунт, выпустите JSON-ключ и сохраните его
     как credentials.json рядом с этим скриптом.
  3. Откройте Google-таблицу «Сводная таблица» на Диске и выдайте доступ
     «Редактор» email сервисного аккаунта
     (вида имя@проект.iam.gserviceaccount.com).

Запуск:
  pip install gspread google-auth pandas openpyxl
  python3 upload_to_gsheet.py

Скрипт заполняет 4 листа: Детализация, По юрлицам, По маркетплейсам, По артикулам.
При повторном запуске данные на этих листах полностью обновляются.
"""

from pathlib import Path

import gspread
import pandas as pd

BASE = Path(__file__).resolve().parent
CREDENTIALS = BASE / "credentials.json"
SOURCE_XLSX = BASE / "Сводная_таблица.xlsx"
SPREADSHEET_ID = "16B-W_KFXquQyNFLWBo-kS6yun6HXlurIWJt_fZ0lYOA"
SHEETS = ["Детализация", "По юрлицам", "По маркетплейсам", "По артикулам"]


def main():
    if not CREDENTIALS.exists():
        raise SystemExit(f"Не найден {CREDENTIALS}. Сохраните JSON-ключ сервисного аккаунта рядом со скриптом.")

    gc = gspread.service_account(filename=str(CREDENTIALS))
    sh = gc.open_by_key(SPREADSHEET_ID)
    print(f"Таблица: {sh.title} — {sh.url}")

    for name in SHEETS:
        df = pd.read_excel(SOURCE_XLSX, sheet_name=name)
        for col in df.columns:  # даты -> строки ISO, иначе gspread их не сериализует
            if pd.api.types.is_datetime64_any_dtype(df[col]):
                df[col] = df[col].dt.strftime("%Y-%m-%d")
        df = df.astype(object).where(pd.notna(df), "")
        values = [list(df.columns)] + df.values.tolist()

        try:
            ws = sh.worksheet(name)
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=name, rows=len(values) + 10, cols=len(values[0]) + 2)
        ws.clear()
        try:
            ws.update(range_name="A1", values=values)
        except TypeError:  # совместимость со старыми версиями gspread
            ws.update("A1", values)
        ws.format("1:1", {"textFormat": {"bold": True}})
        ws.freeze(rows=1)
        print(f"[ok] {name}: {len(df)} строк × {len(df.columns)} колонок")

    print("Готово. Данные обновлены.")


if __name__ == "__main__":
    main()
