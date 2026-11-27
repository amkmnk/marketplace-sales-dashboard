# -*- coding: utf-8 -*-
"""
Сводная таблица по продажам 3 маркетплейсов (Ozon, Wildberries, Яндекс Маркет)
по юрлицам и артикулам + данные для дашборда.

Запуск:
    python build_summary.py

Вход:  файлы выгрузок Indeepa в папке data/ (PL_Ozon*.xlsx, PL_WB*.xlsm, PL_YM*.xlsx)
Выход: Сводная_таблица.xlsx  — листы «Детализация», «По юрлицам», «По маркетплейсам», «По артикулам»
       dashboard_data.json   — данные для интерактивного дашборда (index.html)

Чтобы добавить новый период: положите новые выгрузки в data/ с тем же шаблоном
имени (например PL_Ozon_ноябрь.xlsx) — период берётся из имени файла.
"""

import json
import re
from pathlib import Path

import numpy as np
import pandas as pd

BASE = Path(__file__).resolve().parent
DATA_DIR = BASE / "data"
OUT_XLSX = BASE / "Сводная_таблица.xlsx"
OUT_JSON = BASE / "dashboard_data.json"

# ---------------------------------------------------------------------------
# Настройка источников: (шаблон имени файла, маркетплейс)
# ---------------------------------------------------------------------------
SOURCES = [
    ("PL_Ozon*.xls*", "Ozon"),
    ("PL_WB*.xls*", "Wildberries"),
    ("PL_YM*.xls*", "Яндекс Маркет"),
]

# Алиасы юрлиц: ЭкоТайм и Газ Хаус — это Федоров, везде используем «Федоров»
ENTITY_ALIASES = {"ЭкоТайм": "Федоров", "Газ Хаус": "Федоров"}
# Городские суффиксы в названиях кабинетов: 'Рудник Казань' -> 'Рудник'
CITY_SUFFIXES = ("Казань", "Уфа")

# Единая схема: целевая колонка -> английский ключ в исходном названии колонки
COLUMN_MAP = {
    "Название": "Name",
    "SKU": "nm_id",
    "Артикул МП": None,  # OfferId / SupplierArticle — задаётся ниже по МП
    "Кабинет": "Label",
    "Бренд": "BrandName",
    "Категория": "SubjectName",
    "Indeepa.Index": None,  # IndexName / CategoryMarginUnit
    "Продажи (GMV), ₽": "Amount",
    "Продажи с СПП, ₽": None,  # Amount_SPP / Amount_Fin_price
    "Продажи, шт": "Qty",
    "Расходы МП, ₽": "allCosts",
    "Расходы нераспределенные, ₽": "allCostsNeraspred",
    "Операционные расходы, ₽": "OperCosts",
    "Продажи по себестоимости, ₽": "SumCost",
    "Итого расходы, ₽": None,  # AllCosts_Sum / ItogoCosts
    "К начислению, ₽": None,  # AmountFoAaccrual / ToAccrual / Amount_For_Pay
    "Маржа, ₽": "Margin",
    "Маржинальность, %": "MarginPercent",
    "ROM, %": None,  # ROM / ROI
    "EBITDA, ₽": None,  # NetProfit / revenue
    "EBITDA Margin, %": "Profitability",
    "ROI, %": "RetornOfTotalCosts",
    "Остаток, шт": None,  # TotalStock / StockTotal
    "Оборачиваемость, дн": "Turnover",
    "Скорость, шт/дн": "Speed2Week",
    "Фото": "Picters",
}

# Специфичные для маркетплейсов ключи (у МП разные английские имена одних полей)
MP_KEYS = {
    "Ozon": {
        "Артикул МП": "OfferId",
        "Indeepa.Index": "IndexName",
        "Продажи с СПП, ₽": "Amount_SPP",
        "Итого расходы, ₽": "AllCosts_Sum",
        "К начислению, ₽": "AmountFoAaccrual",
        "ROM, %": "ROM",
        "EBITDA, ₽": "NetProfit",
        "Остаток, шт": "TotalStock",
    },
    "Wildberries": {
        "Артикул МП": "SupplierArticle",
        "Indeepa.Index": "CategoryMarginUnit",
        "Продажи с СПП, ₽": "Amount_Fin_price",
        "Итого расходы, ₽": "ItogoCosts",
        "К начислению, ₽": "ToAccrual",
        "ROM, %": "ROI",
        "EBITDA, ₽": "revenue",
        "Остаток, шт": "StockTotal",
    },
    "Яндекс Маркет": {
        "Артикул МП": "SupplierArticle",
        "Indeepa.Index": "CategoryMarginUnit",
        "Продажи с СПП, ₽": "Amount_Fin_price",
        "Итого расходы, ₽": "ItogoCosts",
        "К начислению, ₽": "Amount_For_Pay",
        "ROM, %": "ROI",
        "EBITDA, ₽": "revenue",
        "Остаток, шт": "StockTotal",
    },
}

SUM_COLS = [
    "Продажи, шт", "Продажи (GMV), ₽", "Продажи с СПП, ₽", "Расходы МП, ₽",
    "Расходы нераспределенные, ₽", "Операционные расходы, ₽",
    "Продажи по себестоимости, ₽", "Итого расходы, ₽", "К начислению, ₽",
    "Маржа, ₽", "EBITDA, ₽",
]


def find_column(df: pd.DataFrame, eng_key: str):
    """Находит колонку по английскому ключу в скобках: '... (Amount)'."""
    pattern = re.compile(r"\(" + re.escape(eng_key) + r"\)")
    for col in df.columns:
        if pattern.search(str(col)):
            return col
    return None


def to_num(series: pd.Series) -> pd.Series:
    """Чистит числа: убирает ₽, пробелы, заменяет запятую на точку."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")
    cleaned = (
        series.astype(str)
        .str.replace(r"[^\d,.\-]", "", regex=True)
        .str.replace(",", ".", regex=False)
    )
    return pd.to_numeric(cleaned, errors="coerce")


def period_from_filename(path: Path) -> str:
    """Период из имени файла, напр. 'PL_Ozon_сентябрь_октябрь.xlsx' -> 'Сентябрь–октябрь'."""
    stem = re.sub(r"^PL_[^_]+_?", "", path.stem, flags=re.IGNORECASE)
    stem = re.sub(r"^[РP]L_[^_]+_?", "", stem, flags=re.IGNORECASE)
    stem = stem.strip("_- ")
    if not stem:
        return "Без периода"
    return stem.replace("_", "–").replace("-", "–").capitalize()


MONTHS_RU = {
    "январь": 1, "февраль": 2, "март": 3, "апрель": 4, "май": 5, "июнь": 6,
    "июль": 7, "август": 8, "сентябрь": 9, "октябрь": 10, "ноябрь": 11, "декабрь": 12,
}


def period_dates(path: Path, period: str):
    """Даты начала/конца периода из его названия ('Сентябрь–октябрь').
    Год выводится из даты изменения файла: месяц не может быть позже месяца выгрузки."""
    import calendar
    from datetime import date, datetime

    months = [MONTHS_RU[m] for m in MONTHS_RU if m in period.lower()]
    if not months:
        return None, None
    mtime = datetime.fromtimestamp(path.stat().st_mtime)
    m_start, m_end = months[0], months[-1]
    y_start = mtime.year if m_start <= mtime.month else mtime.year - 1
    y_end = mtime.year if m_end <= mtime.month else mtime.year - 1
    return date(y_start, m_start, 1), date(y_end, m_end, calendar.monthrange(y_end, m_end)[1])


def load_source(path: Path, marketplace: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name="Отчет")
    keys = dict(COLUMN_MAP)
    keys.update(MP_KEYS[marketplace])

    out = pd.DataFrame(index=raw.index)
    out["Период"] = period_from_filename(path)
    out["Начало периода"], out["Конец периода"] = period_dates(path, out["Период"].iloc[0])
    out["Маркетплейс"] = marketplace

    for target, eng_key in keys.items():
        if eng_key is None:
            continue
        src = find_column(raw, eng_key)
        if src is None and target in ("Название", "Кабинет"):
            # В новых выгрузках ЯМ колонки называются просто «Название» и «Кабинет»
            src = next((c for c in raw.columns if str(c).strip() == target), None)
        if src is None:
            out[target] = np.nan
        elif target in SUM_COLS or target in (
            "Маржинальность, %", "ROM, %", "EBITDA Margin, %", "ROI, %",
            "Оборачиваемость, дн", "Скорость, шт/дн",
        ):
            out[target] = to_num(raw[src])
        else:
            out[target] = raw[src]

    # Юрлицо из названия кабинета: 'Ozon Федоров' -> 'Федоров',
    # 'Рудник Казань' -> 'Рудник', 'ЭкоТайм'/'Газ Хаус' -> 'Федоров' (алиасы)
    def extract_entity(cab):
        if pd.isna(cab):
            return "Не указано"
        name = str(cab).strip()
        for prefix in ("Ozon", "Wildberries", "Яндекс Маркет", "ЯМ", "WB"):
            if name.lower().startswith(prefix.lower()):
                name = name[len(prefix):].strip()
        parts = name.split()
        if len(parts) > 1 and parts[-1] in CITY_SUFFIXES:
            name = " ".join(parts[:-1])
        name = ENTITY_ALIASES.get(name, name)
        return name or "Не указано"

    out["Юрлицо"] = out["Кабинет"].apply(extract_entity)
    out["Артикул МП"] = out["Артикул МП"].astype(str).str.strip().replace("nan", np.nan)
    out["SKU"] = out["SKU"].apply(lambda x: str(int(x)) if pd.notna(x) and str(x).replace(".0", "").isdigit() else ("" if pd.isna(x) else str(x)))
    return out


def aggregate(df: pd.DataFrame, by: list) -> pd.DataFrame:
    """Группировка с суммами и пересчётом процентных метрик от сумм."""
    agg = df.groupby(by, dropna=False)[SUM_COLS].sum(min_count=1).reset_index()
    agg["Карточек"] = df.groupby(by, dropna=False).size().values
    with np.errstate(divide="ignore", invalid="ignore"):
        agg["Маржинальность, %"] = np.where(
            agg["Продажи (GMV), ₽"] != 0,
            agg["Маржа, ₽"] / agg["Продажи (GMV), ₽"] * 100, np.nan)
        agg["EBITDA Margin, %"] = np.where(
            agg["Продажи (GMV), ₽"] != 0,
            agg["EBITDA, ₽"] / agg["Продажи (GMV), ₽"] * 100, np.nan)
        agg["ROI, %"] = np.where(
            agg["Итого расходы, ₽"] != 0,
            agg["EBITDA, ₽"] / agg["Итого расходы, ₽"].abs() * 100, np.nan)
    return agg.sort_values("Маржа, ₽", ascending=False)


def style_sheet(ws, freeze="A2"):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill("solid", fgColor="1F4E78")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF", size=10)
        cell.fill = header_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws.freeze_panes = freeze
    ws.auto_filter.ref = ws.dimensions
    for idx, col in enumerate(ws.columns, 1):
        header = str(ws.cell(row=1, column=idx).value or "")
        width = max(12, min(45, len(header) + 4))
        if header in ("Название",):
            width = 45
        ws.column_dimensions[get_column_letter(idx)].width = width
        if "₽" in header or "%" in header or "шт" in header:
            for cell in list(col)[1:]:
                cell.number_format = "#,##0.00" if "%" in header or "дн" in header else "#,##0"


def main():
    frames = []
    for pattern, marketplace in SOURCES:
        files = sorted(DATA_DIR.glob(pattern))
        if not files:
            print(f"[!] Не найдено файлов: {pattern}")
            continue
        for f in files:
            part = load_source(f, marketplace)
            frames.append(part)
            print(f"[ok] {f.name}: {len(part)} строк ({marketplace})")

    detail = pd.concat(frames, ignore_index=True)

    # У WB нет названий товаров — подтягиваем по «Артикул МП» из Ozon и ЯМ
    names = (
        detail[detail["Название"].notna() & detail["Артикул МП"].notna()]
        .drop_duplicates("Артикул МП")
        .set_index("Артикул МП")["Название"]
    )
    mask = detail["Название"].isna() & detail["Артикул МП"].notna()
    detail.loc[mask, "Название"] = detail.loc[mask, "Артикул МП"].map(names)
    print(f"[ok] Названия подтянуты по артикулам для {int(mask.sum())} строк WB")

    detail = detail[[
        "Период", "Начало периода", "Конец периода", "Маркетплейс", "Юрлицо", "Кабинет", "Артикул МП", "SKU",
        "Название", "Бренд", "Категория", "Indeepa.Index",
        "Продажи, шт", "Продажи (GMV), ₽", "Продажи с СПП, ₽",
        "Расходы МП, ₽", "Расходы нераспределенные, ₽", "Операционные расходы, ₽",
        "Продажи по себестоимости, ₽", "Итого расходы, ₽", "К начислению, ₽",
        "Маржа, ₽", "Маржинальность, %", "ROM, %", "EBITDA, ₽",
        "EBITDA Margin, %", "ROI, %", "Остаток, шт", "Оборачиваемость, дн",
        "Скорость, шт/дн", "Фото",
    ]]

    by_entity = aggregate(detail, ["Юрлицо", "Маркетплейс"])
    by_mp = aggregate(detail, ["Маркетплейс"])
    by_article = aggregate(detail, ["Артикул МП", "Название"])

    with pd.ExcelWriter(OUT_XLSX, engine="openpyxl") as writer:
        detail.to_excel(writer, sheet_name="Детализация", index=False)
        by_entity.to_excel(writer, sheet_name="По юрлицам", index=False)
        by_mp.to_excel(writer, sheet_name="По маркетплейсам", index=False)
        by_article.to_excel(writer, sheet_name="По артикулам", index=False)
        for ws in writer.book.worksheets:
            style_sheet(ws)
    print(f"[ok] Excel: {OUT_XLSX.name}")

    # CSV-версия детализации (используется Streamlit-дашбордом и для публикации)
    detail.to_csv(BASE / "detail.csv", index=False)
    print("[ok] CSV: detail.csv")

    # JSON для дашборда (компактные ключи)
    key_map = {
        "Период": "period", "Маркетплейс": "mp", "Юрлицо": "entity",
        "Артикул МП": "article", "SKU": "sku", "Название": "name",
        "Бренд": "brand", "Категория": "category", "Indeepa.Index": "index",
        "Продажи, шт": "qty", "Продажи (GMV), ₽": "gmv",
        "Продажи с СПП, ₽": "gmv_spp", "Итого расходы, ₽": "costs",
        "Маржа, ₽": "margin", "Маржинальность, %": "margin_pct",
        "EBITDA, ₽": "ebitda", "EBITDA Margin, %": "ebitda_pct",
        "ROI, %": "roi", "Остаток, шт": "stock", "Фото": "photo",
    }
    payload = detail[list(key_map)].rename(columns=key_map)
    payload = payload.where(pd.notna(payload), None)
    records = json.loads(payload.to_json(orient="records", force_ascii=False))
    OUT_JSON.write_text(
        json.dumps({"rows": records}, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )
    print(f"[ok] JSON для дашборда: {OUT_JSON.name} ({len(records)} строк)")

    # Контрольные итоги
    print("\n=== Итого ===")
    print(f"Строк: {len(detail)} | GMV: {detail['Продажи (GMV), ₽'].sum():,.0f} ₽ | "
          f"Маржа: {detail['Маржа, ₽'].sum():,.0f} ₽ | EBITDA: {detail['EBITDA, ₽'].sum():,.0f} ₽")
    print(by_mp[["Маркетплейс", "Продажи (GMV), ₽", "Маржа, ₽", "EBITDA, ₽"]].to_string(index=False))
    print()
    print(by_entity[["Юрлицо", "Маркетплейс", "Продажи (GMV), ₽", "Маржа, ₽"]].to_string(index=False))


if __name__ == "__main__":
    main()
