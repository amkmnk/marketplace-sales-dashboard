# -*- coding: utf-8 -*-
"""
Интерактивный дашборд по продажам маркетплейсов (Ozon, Wildberries, Яндекс Маркет).

Локальный запуск:
    pip install -r requirements.txt
    streamlit run dashboard.py

Вход: логин admin, пароль sales2026 (меняется в Secrets:
dashboard_login, dashboard_password).

Данные: файл detail.csv (приоритетно) или «Сводная_таблица.xlsx» (лист «Детализация»)
рядом с этим скриптом. Оба формируются скриптом build_summary.py из выгрузок
Indeepa в папке data/.

Публикация в веб: Streamlit Community Cloud (https://share.streamlit.io).
В облаке приложение читает лист «Детализация» из Google Sheets — добавьте
в Secrets приложения содержимое secrets_template.toml (сервисный аккаунт
и spreadsheet_id). Локально достаточно detail.csv рядом со скриптом.
"""

from pathlib import Path
import hmac

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

BASE = Path(__file__).resolve().parent
DATA_FILE = BASE / "Сводная_таблица.xlsx"

st.set_page_config(page_title="Продажи маркетплейсов", page_icon="📊", layout="wide")

SUM_COLS = [
    "Продажи, шт", "Продажи (GMV), ₽", "Итого расходы, ₽", "Маржа, ₽", "EBITDA, ₽",
]


@st.cache_data(show_spinner="Загружаю данные…", ttl=300)
def load_data() -> pd.DataFrame:
    """Источники по приоритету: detail.csv (локально) -> Google Sheets (облако,
    ключ в st.secrets) -> Сводная_таблица.xlsx."""
    csv_file = BASE / "detail.csv"
    if csv_file.exists():
        df = pd.read_csv(csv_file)
    else:
        df = None
        try:
            secrets = dict(st.secrets)
        except Exception:
            secrets = {}
        if "gcp_service_account" in secrets:
            import gspread

            gc = gspread.service_account_from_dict(dict(secrets["gcp_service_account"]))
            sh = gc.open_by_key(secrets["spreadsheet_id"])
            values = sh.worksheet("Детализация").get_values(
                value_render_option=gspread.utils.ValueRenderOption.unformatted
            )
            values = [row for row in values if any(str(c).strip() for c in row)]
            df = pd.DataFrame(values[1:], columns=values[0])
        else:
            df = pd.read_excel(DATA_FILE, sheet_name="Детализация")
    for col in SUM_COLS + ["Маржинальность, %", "ROI, %"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    for col in ("Начало периода", "Конец периода"):
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors="coerce").dt.date
    return df


def get_secrets() -> dict:
    try:
        return dict(st.secrets)
    except Exception:
        return {}


def check_auth() -> bool:
    """Простая общая авторизация. Логин/пароль по умолчанию admin / sales2026,
    переопределяются в Secrets: dashboard_login, dashboard_password."""
    if st.session_state.get("auth_ok"):
        return True
    secrets = get_secrets()
    expected_login = str(secrets.get("dashboard_login", "admin"))
    expected_password = str(secrets.get("dashboard_password", "sales2026"))

    st.title("🔒 Продажи маркетплейсов — вход")
    with st.form("login_form"):
        login = st.text_input("Логин")
        password = st.text_input("Пароль", type="password")
        submitted = st.form_submit_button("Войти", width="stretch")
    if submitted:
        if hmac.compare_digest(login, expected_login) and hmac.compare_digest(password, expected_password):
            st.session_state.auth_ok = True
            st.rerun()
        else:
            st.error("Неверный логин или пароль")
    return False


def aggregate(df: pd.DataFrame, by: list) -> pd.DataFrame:
    """Суммы по группе + пересчёт процентных метрик от сумм."""
    agg = df.groupby(by, dropna=False)[SUM_COLS].sum(min_count=1).reset_index()
    agg["Карточек"] = df.groupby(by, dropna=False).size().values
    with np.errstate(divide="ignore", invalid="ignore"):
        agg["Маржинальность, %"] = np.where(
            agg["Продажи (GMV), ₽"] != 0, agg["Маржа, ₽"] / agg["Продажи (GMV), ₽"] * 100, np.nan)
        agg["ROI, %"] = np.where(
            agg["Итого расходы, ₽"] != 0, agg["EBITDA, ₽"] / agg["Итого расходы, ₽"].abs() * 100, np.nan)
    return agg.sort_values("Маржа, ₽", ascending=False)


def compact(n) -> str:
    if n is None or pd.isna(n):
        return "—"
    if abs(n) >= 1e6:
        return f"{n / 1e6:,.2f} млн ₽".replace(",", " ")
    if abs(n) >= 1e3:
        return f"{n / 1e3:,.1f} тыс ₽".replace(",", " ")
    return f"{n:,.0f} ₽".replace(",", " ")


FILTER_KEYS = ["f_dates", "f_mp", "f_entity", "f_brand", "f_category", "f_index",
               "f_q", "f_loss", "f_margin"]


def multiselect(label: str, df: pd.DataFrame, col: str, key: str):
    values = sorted(v for v in df[col].dropna().unique())
    return st.sidebar.multiselect(label, values, default=[], placeholder="Все", key=key)


def main():
    if not check_auth():
        st.stop()

    st.title("📊 Продажи маркетплейсов")
    st.caption("Ozon · Wildberries · Яндекс Маркет — сводная по юрлицам и артикулам")

    df = load_data()

    # ------------------------------- Фильтры -------------------------------
    st.sidebar.header("Фильтры")
    if st.sidebar.button("Выйти", key="logout"):
        st.session_state.pop("auth_ok", None)
        st.rerun()

    date_range = None
    if "Начало периода" in df.columns and df["Начало периода"].notna().any():
        min_d = min(d for d in df["Начало периода"] if d is not None)
        max_d = max(d for d in df["Конец периода"] if d is not None)
        date_range = st.sidebar.date_input(
            "Период по датам", value=(min_d, max_d),
            min_value=min_d, max_value=max_d,
            format="DD.MM.YYYY", key="f_dates",
        )
    mp = multiselect("Маркетплейс", df, "Маркетплейс", "f_mp")
    entity = multiselect("Юрлицо", df, "Юрлицо", "f_entity")
    brand = multiselect("Бренд", df, "Бренд", "f_brand")
    category = multiselect("Категория", df, "Категория", "f_category")
    index = multiselect("Indeepa.Index", df, "Indeepa.Index", "f_index")

    query = st.sidebar.text_input("Артикул, название или SKU", placeholder="Например, NAVIEN или PNGB2100024L001", key="f_q")
    only_loss = st.sidebar.checkbox("Только убыточные (маржа < 0)", key="f_loss")
    margin_range = st.sidebar.slider(
        "Маржинальность, %", min_value=-100.0, max_value=100.0,
        value=(-100.0, 100.0), step=1.0, key="f_margin",
    )
    st.sidebar.caption(
        "В выгрузках нет подневных дат: каждая строка относится к периоду файла "
        "(например, сентябрь–октябрь). Фильтр по датам отбирает периоды, "
        "пересекающиеся с выбранным диапазоном."
    )

    fdf = df.copy()
    if date_range:
        d0 = date_range[0]
        d1 = date_range[-1]
        fdf = fdf[(fdf["Начало периода"] <= d1) & (fdf["Конец периода"] >= d0)]
    for col, selected in [
        ("Маркетплейс", mp), ("Юрлицо", entity),
        ("Бренд", brand), ("Категория", category), ("Indeepa.Index", index),
    ]:
        if selected:
            fdf = fdf[fdf[col].isin(selected)]
    if query:
        q = query.strip().lower()
        hay = (
            fdf["Артикул МП"].fillna("").astype(str) + " "
            + fdf["Название"].fillna("").astype(str) + " "
            + fdf["SKU"].fillna("").astype(str)
        ).str.lower()
        fdf = fdf[hay.str.contains(q, regex=False)]
    if only_loss:
        fdf = fdf[fdf["Маржа, ₽"] < 0]
    if margin_range != (-100.0, 100.0):  # фильтр применяем, только если пользователь его изменил
        fdf = fdf[
            fdf["Маржинальность, %"].fillna(0).between(margin_range[0], margin_range[1])
            | fdf["Маржинальность, %"].isna()
        ]

    st.sidebar.markdown(f"**Показано:** {len(fdf):,} из {len(df):,} карточек".replace(",", " "))
    if st.sidebar.button("Сбросить фильтры", width="stretch"):
        for key in FILTER_KEYS:
            st.session_state.pop(key, None)
        st.rerun()

    # --------------------------------- KPI ---------------------------------
    gmv = fdf["Продажи (GMV), ₽"].sum()
    margin = fdf["Маржа, ₽"].sum()
    ebitda = fdf["EBITDA, ₽"].sum()
    costs = fdf["Итого расходы, ₽"].sum()
    loss_count = int((fdf["Маржа, ₽"] < 0).sum())

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Продажи (GMV)", compact(gmv), f"{fdf['Продажи, шт'].sum():,.0f} шт".replace(",", " "))
    c2.metric("Маржа", compact(margin), f"{margin / gmv * 100:.1f}% маржинальность" if gmv else "—")
    c3.metric("EBITDA", compact(ebitda), f"{ebitda / gmv * 100:.1f}% от GMV" if gmv else "—")
    c4.metric("ROI", f"{ebitda / abs(costs) * 100:.1f}%" if costs else "—", "EBITDA / расходы")
    c5.metric("Карточек", f"{len(fdf):,}".replace(",", " "), f"{loss_count} убыточных")

    st.divider()

    # ------------------------------- Графики -------------------------------
    if fdf.empty:
        st.warning("Ничего не найдено — измените фильтры.")
        return

    left, right = st.columns(2)
    by_mp = aggregate(fdf, ["Маркетплейс"])
    left.plotly_chart(
        px.bar(by_mp, x="Маркетплейс", y="Продажи (GMV), ₽", text_auto=".3s",
               title="Продажи (GMV) по маркетплейсам", color_discrete_sequence=["#2f6fed"]),
        width="stretch",
    )
    by_ent = aggregate(fdf, ["Юрлицо"])
    by_ent["Знак"] = np.where(by_ent["Маржа, ₽"] >= 0, "Прибыль", "Убыток")
    right.plotly_chart(
        px.bar(by_ent, x="Юрлицо", y="Маржа, ₽", text_auto=".3s", color="Знак",
               title="Маржа по юрлицам",
               color_discrete_map={"Прибыль": "#2f6fed", "Убыток": "#d64545"}),
        width="stretch",
    )

    top = aggregate(fdf, ["Артикул МП", "Название"]).head(20).copy()
    top["Товар"] = top["Артикул МП"].fillna("—") + " · " + top["Название"].fillna("—").str.slice(0, 45)
    st.plotly_chart(
        px.bar(top.sort_values("Маржа, ₽"), x="Маржа, ₽", y="Товар", orientation="h",
               title="Топ-20 артикулов по марже", color_discrete_sequence=["#2f6fed"]),
        width="stretch",
    )

    # ------------------------------- Таблица -------------------------------
    st.subheader("Сводная таблица")
    dim_label = st.radio(
        "Группировка",
        ["Юрлица", "Артикулы", "Маркетплейсы", "Бренды", "Детализация"],
        horizontal=True, label_visibility="collapsed",
    )
    group_map = {
        "Юрлица": ["Юрлицо", "Маркетплейс"],
        "Артикулы": ["Артикул МП", "Название"],
        "Маркетплейсы": ["Маркетплейс"],
        "Бренды": ["Бренд"],
    }
    if dim_label == "Детализация":
        table = fdf.drop(columns=["Фото"], errors="ignore")
    else:
        table = aggregate(fdf, group_map[dim_label])

    st.dataframe(
        table,
        width="stretch",
        hide_index=True,
        height=460,
        column_config={
            "Продажи (GMV), ₽": st.column_config.NumberColumn(format="%,.0f ₽"),
            "Маржа, ₽": st.column_config.NumberColumn(format="%,.0f ₽"),
            "EBITDA, ₽": st.column_config.NumberColumn(format="%,.0f ₽"),
            "Итого расходы, ₽": st.column_config.NumberColumn(format="%,.0f ₽"),
            "Маржинальность, %": st.column_config.NumberColumn(format="%.1f %%"),
            "ROI, %": st.column_config.NumberColumn(format="%.1f %%"),
        },
    )
    st.download_button(
        "⬇️ Скачать таблицу в CSV",
        data=table.to_csv(index=False).encode("utf-8-sig"),
        file_name=f"сводка_{dim_label.lower()}.csv",
        mime="text/csv",
    )


main()
