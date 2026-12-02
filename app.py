# -*- coding: utf-8 -*-
"""
ДМС-дашборд клиники.
Загружаете один Excel-отчёт «ДМС» своей клиники — получаете полный разбор:
выручка и уникальные пациенты по каждой страховой, рейтинг самых профитных
страховых компаний, динамика по дням, топ услуг и пациентов.

Запуск локально:   streamlit run app.py
Деплой:            GitHub → Streamlit Community Cloud (нужны app.py + requirements.txt)
"""

import io
import re
from datetime import date

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

APP_VERSION = "1.1.0 (2026-12-02)"

st.set_page_config(
    page_title="ДМС · дашборд клиники",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------- стили
st.markdown(
    """
    <style>
      .block-container {padding-top: 2.2rem; padding-bottom: 3rem;}
      h1 {font-size: 1.9rem !important; margin-bottom: .1rem;}
      h2, h3 {margin-top: .4rem;}
      div[data-testid="stMetric"] {
          background: #FFFFFF; border: 1px solid #E6E8EB; border-radius: 12px;
          padding: 14px 16px; box-shadow: 0 1px 2px rgba(16,24,40,.05);
      }
      div[data-testid="stMetricLabel"] {font-size: .85rem;}
      div[data-testid="stMetricValue"] {font-size: 1.55rem;}
      div[data-testid="stMetric"] {min-height: 118px;}
      div[data-testid="stPlotlyChart"] {
          background: #FFFFFF; border: 1px solid #E6E8EB; border-radius: 12px;
          padding: 14px 14px 6px; box-shadow: 0 1px 2px rgba(16,24,40,.05);
      }
      .app-caption {color: #8A94A6; font-size: .8rem; margin-bottom: 1.2rem;}
      .kpi-note {color:#667085; font-size:.82rem;}
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------------------------------------------------------------- константы
PLOTLY_TEMPLATE = "plotly_white"
# Градиенты с контрастной нижней границей (малые значения не сливаются с фоном)
SCALE_BLUES = [[0, "#C6DBEF"], [1, "#08306B"]]
SCALE_GREENS = [[0, "#A6D96A"], [1, "#00441B"]]
SCALE_ORANGES = [[0, "#FDD0A2"], [1, "#7F2704"]]
COLOR_LINE = "#D62728"
COLOR_BAR = "#2C7FB8"

# Организационно-правовые формы и страховые аббревиатуры — выкидываем при
# нормализации названий страховых («Совкомбанк страхование АО» ==
# «СовкомБанк Страхование», САО "РЕСО-Гарантия" == «Ресо-Гарантия СПАО»).
LEGAL_FORMS = re.compile(
    r"\b(ООО|АО|ПАО|ОАО|ЗАО|САО|СПАО|СЗАО|НАО|СК|ГСК|АК|МСК|САК|ВСК|НПФ|ЛЛС|ГРУППА)\b",
    re.IGNORECASE,
)


# ---------------------------------------------------------------- форматирование
def fmt_money(v) -> str:
    return f"{v:,.0f}".replace(",", "\u2009") + " ₽"


def fmt_int(v) -> str:
    return f"{v:,.0f}".replace(",", "\u2009")


def fmt_pct(v, digits=1) -> str:
    return f"{v:.{digits}f}%".replace(".", ",")


def fmt_money_short(v) -> str:
    """Компактно: 406 тыс. ₽ / 2,3 млн ₽ — для узких карточек метрик
    (точное значение — во всплывающей подсказке)."""
    if abs(v) >= 1_000_000:
        return f"{v / 1_000_000:.1f}".replace(".", ",") + " млн ₽"
    if abs(v) >= 1_000:
        return f"{v / 1_000:.0f}" + " тыс. ₽"
    return fmt_money(v)


# ---------------------------------------------------------------- парсинг отчёта
def _read_all_sheets(data: bytes, filename: str) -> dict:
    """Читает все листы книги; старые .xls — строго через xlrd."""
    bio = io.BytesIO(data)
    if filename.lower().endswith(".xls") and not filename.lower().endswith(".xlsx"):
        return pd.read_excel(bio, sheet_name=None, header=None, engine="xlrd")
    return pd.read_excel(bio, sheet_name=None, header=None)


def _extract_meta(raw: pd.DataFrame) -> dict:
    """Шапка отчёта: «С: …», «ПО: …», «Клиника: …» в первых строках."""
    meta = {"clinic": None, "date_from": None, "date_to": None}
    for i in range(min(12, len(raw))):
        for val in raw.iloc[i].tolist():
            if not isinstance(val, str):
                continue
            s = val.strip()
            m = re.match(r"^С:\s*(\d{2}\.\d{2}\.\d{4})", s)
            if m:
                meta["date_from"] = m.group(1)
                continue
            m = re.match(r"^ПО:\s*(\d{2}\.\d{2}\.\d{4})", s)
            if m:
                meta["date_to"] = m.group(1)
                continue
            m = re.match(r"^Клиника:\s*(.+)$", s)
            if m:
                meta["clinic"] = m.group(1).strip()
    return meta


def _find_header_row(raw: pd.DataFrame) -> int:
    for i in range(min(25, len(raw))):
        for val in raw.iloc[i, :4].tolist():
            if isinstance(val, str) and val.strip().lower().startswith("номер карты"):
                return i
    raise ValueError(
        "Не найдена строка заголовков («Номер карты»). "
        "Похоже, это не отчёт «ДМС» или его формат изменился."
    )


def _norm_insurer(name: str) -> str:
    """Ключ нормализации названия страховой: без ОПФ, скобок, кавычек,
    регистра и пробелов — «АльфаСтрахование ОАО» == «ОАО "Альфа страхование"»."""
    s = str(name).upper()
    s = re.sub(r"\([^)]*\)", " ", s)          # содержимое скобок — пояснение
    s = re.sub(r'["«»\'\-,–.]', " ", s)
    s = LEGAL_FORMS.sub(" ", s)
    return re.sub(r"\s+", "", s)


def _clean_card(x) -> str:
    if pd.isna(x):
        return ""
    s = str(x).strip()
    return s[:-2] if s.endswith(".0") else s


@st.cache_data(show_spinner=False)
def load_report(data: bytes, filename: str):
    """
    Полный парсинг отчёта → (df, meta, issues).
    df колонки: patient_id, fio, service, date, insurer_raw, insurer,
                retail, ins_cost, discount, visit_key.
    """
    sheets = _read_all_sheets(data, filename)
    sheet_name = "Результат" if "Результат" in sheets else list(sheets)[0]
    raw = sheets[sheet_name]

    meta = _extract_meta(raw)
    hdr = _find_header_row(raw)

    df = raw.iloc[hdr + 1:, :7].copy()
    df.columns = ["card", "fio", "service", "date", "insurer_raw", "retail", "ins_cost"]
    df = df.dropna(how="all")

    issues = []
    before = len(df)
    df = df[df["fio"].notna() & df["insurer_raw"].notna()]
    if len(df) < before:
        issues.append(f"Пропущено строк без пациента или страховой: {before - len(df)}")

    for col in ("fio", "service", "insurer_raw"):
        df[col] = df[col].astype(str).str.strip()

    df["date"] = pd.to_datetime(df["date"], dayfirst=True, errors="coerce")
    bad_dates = int(df["date"].isna().sum())
    if bad_dates:
        df = df[df["date"].notna()]
        issues.append(f"Строк с нераспознанной датой приёма: {bad_dates} (исключены)")

    for col in ("retail", "ins_cost"):
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    df["card"] = df["card"].map(_clean_card)
    # Ключ пациента: номер карты; если карты нет — ФИО
    df["patient_id"] = df.apply(
        lambda r: r["card"] if r["card"] else "ФИО:" + r["fio"], axis=1
    )

    # Нормализация названий страховых. Каноническое (отображаемое) имя —
    # самый частый вариант, предпочтительно без кавычек и ОПФ в начале.
    def _pick_canonical(s: pd.Series) -> str:
        counts = s.value_counts()
        nice = [
            v for v in counts.index
            if not re.match(r"^(ООО|АО|ПАО|ОАО|ЗАО|САО|СПАО|СЗАО)\b", v)
            and '"' not in v and "«" not in v
        ]
        pool = nice or list(counts.index)
        return max(pool, key=lambda v: counts[v])

    df["_norm"] = df["insurer_raw"].map(_norm_insurer)
    canonical = df.groupby("_norm")["insurer_raw"].agg(_pick_canonical).to_dict()
    df["insurer"] = df["_norm"].map(canonical)
    merged = {
        canon: sorted(df.loc[df["insurer"] == canon, "insurer_raw"].unique())
        for canon in canonical.values()
    }
    merged = {k: v for k, v in merged.items() if len(v) > 1}

    df["discount"] = df["retail"] - df["ins_cost"]  # может быть < 0
    df["visit_key"] = df["patient_id"] + "|" + df["date"].dt.strftime("%Y-%m-%d")

    # Период: из шапки, запасной вариант — по данным
    try:
        p_from = pd.to_datetime(meta["date_from"], format="%d.%m.%Y").date() if meta["date_from"] else df["date"].min().date()
        p_to = pd.to_datetime(meta["date_to"], format="%d.%m.%Y").date() if meta["date_to"] else df["date"].max().date()
    except (ValueError, TypeError):
        p_from, p_to = df["date"].min().date(), df["date"].max().date()
    meta["period_from"], meta["period_to"] = p_from, p_to
    meta["clinic"] = meta["clinic"] or "Клиника не определена"
    meta["sheet"] = sheet_name
    meta["merged_insurers"] = merged

    df["date"] = df["date"].dt.normalize()
    return df.reset_index(drop=True), meta, issues


# ---------------------------------------------------------------- агрегации
def agg_by_insurer(df: pd.DataFrame) -> pd.DataFrame:
    """Сводка по страховым: выручка, пациенты, визиты, услуги, чеки, скидка."""
    g = df.groupby("insurer")
    visits = df.drop_duplicates(["visit_key", "insurer"]).groupby("insurer").size()
    out = pd.DataFrame(
        {
            "Выручка": g["ins_cost"].sum(),
            "Розничный прайс": g["retail"].sum(),
            "Разница с розницей": g["discount"].sum(),
            "Пациенты": g["patient_id"].nunique(),
            "Визиты": visits,
            "Услуги": g.size(),
        }
    ).fillna(0)
    total_rev = out["Выручка"].sum()
    out["Доля выручки, %"] = (out["Выручка"] / total_rev * 100) if total_rev else 0.0
    out["Средний чек пациента"] = out["Выручка"] / out["Пациенты"].clip(lower=1)
    out["Средний чек визита"] = out["Выручка"] / out["Визиты"].clip(lower=1)
    out["Скидка к рознице, %"] = (
        (1 - out["Выручка"] / out["Розничный прайс"].replace(0, pd.NA)) * 100
    ).fillna(0.0)
    out = out.sort_values("Выручка", ascending=False)
    out.insert(0, "Ранг", ["🥇", "🥈", "🥉"] + [str(i) for i in range(4, len(out) + 1)])
    return out.reset_index().rename(columns={"insurer": "Страховая"})


def agg_daily(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("date")
    return pd.DataFrame(
        {
            "date": g.size().index,
            "Выручка": g["ins_cost"].sum().values,
            "Пациенты": g["patient_id"].nunique().values,
            "Визиты": df.drop_duplicates("visit_key").groupby("date").size().reindex(g.size().index, fill_value=0).values,
            "Услуги": g.size().values,
        }
    ).sort_values("date")


def agg_services(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("service")
    out = pd.DataFrame(
        {
            "Кол-во": g.size(),
            "Выручка": g["ins_cost"].sum(),
            "Средняя цена": g["ins_cost"].mean(),
            "Пациенты": g["patient_id"].nunique(),
        }
    ).sort_values("Выручка", ascending=False)
    return out.reset_index().rename(columns={"service": "Услуга"})


def agg_patients(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("patient_id")
    out = pd.DataFrame(
        {
            "Пациент": g["fio"].first(),
            "Страховые": g["insurer"].agg(lambda s: ", ".join(sorted(s.unique()))),
            "Визиты": df.drop_duplicates("visit_key").groupby("patient_id").size().reindex(g.size().index, fill_value=0),
            "Услуги": g.size(),
            "Выручка": g["ins_cost"].sum(),
        }
    ).sort_values("Выручка", ascending=False)
    return out.reset_index().rename(columns={"patient_id": "_pid"})


# ---------------------------------------------------------------- графики
def _finalize(fig: go.Figure) -> go.Figure:
    """Общая отделка: прозрачный фон (график лежит в скруглённой карточке),
    единый стиль всплывающих подсказок."""
    fig.update_layout(
        template=PLOTLY_TEMPLATE,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        hoverlabel=dict(bgcolor="#FFFFFF", bordercolor="#E6E8EB",
                        font=dict(size=13, color="#101828")),
    )
    return fig


def chart_daily_revenue(daily: pd.DataFrame) -> go.Figure:
    fig = go.Figure(
        go.Bar(
            x=daily["date"], y=daily["Выручка"],
            marker=dict(color=daily["Выручка"], colorscale=SCALE_BLUES, showscale=False),
            hovertemplate="%{x|%d.%m.%Y}<br>Выручка: %{y:,.0f} ₽<extra></extra>",
        )
    )
    fig.update_layout(
        height=380, margin=dict(l=10, r=10, t=20, b=10), bargap=0.25,
        yaxis=dict(title="Выручка, ₽", rangemode="tozero", automargin=True),
        xaxis=dict(title="", tickformat="%d.%m"),
    )
    return _finalize(fig)


def chart_daily_patients(daily: pd.DataFrame) -> go.Figure:
    max_p = int(daily["Пациенты"].max()) if len(daily) else 1
    step = max(1, -(-max_p // 5))  # целый шаг оси — без дробных тиков
    fig = go.Figure(
        go.Bar(
            x=daily["date"], y=daily["Пациенты"],
            marker=dict(color=daily["Пациенты"], colorscale=SCALE_GREENS, showscale=False),
            hovertemplate="%{x|%d.%m.%Y}<br>Пациенты: %{y} чел.<extra></extra>",
        )
    )
    fig.update_layout(
        height=380, margin=dict(l=10, r=10, t=20, b=10), bargap=0.25,
        yaxis=dict(title="Пациенты, чел.", range=[0, step * 5.4],
                   dtick=step, tickformat="d", automargin=True),
        xaxis=dict(title="", tickformat="%d.%m"),
    )
    return _finalize(fig)


def chart_top_insurers(ins: pd.DataFrame, metric: str, colorscale, top_n=10) -> go.Figure:
    """Горизонтальный топ страховых с богатой подсказкой при наведении."""
    d = ins.head(top_n).iloc[::-1].reset_index(drop=True)
    customdata = np.stack(
        [
            d["Выручка"].map(fmt_money),
            d["Доля выручки, %"].map(fmt_pct),
            d["Пациенты"].astype(str),
            d["Визиты"].astype(str),
            d["Средний чек пациента"].map(fmt_money),
        ],
        axis=-1,
    )
    if metric == "Выручка":
        texts = [f"{fmt_money(v)} · {fmt_pct(s)}" for v, s in zip(d["Выручка"], d["Доля выручки, %"])]
        hover = (
            "<b>%{y}</b><br>Выручка: %{customdata[0]} (%{customdata[1]} выручки клиники)"
            "<br>Пациенты: %{customdata[2]} чел. · Визиты: %{customdata[3]}"
            "<br>Средний чек пациента: %{customdata[4]}<extra></extra>"
        )
    else:
        texts = [f"{v} чел." for v in d[metric]]
        hover = (
            "<b>%{y}</b><br>Пациенты: %{customdata[2]} чел. · Визиты: %{customdata[3]}"
            "<br>Выручка: %{customdata[0]} (%{customdata[1]} выручки клиники)"
            "<br>Средний чек пациента: %{customdata[4]}<extra></extra>"
        )
    fig = go.Figure(
        go.Bar(
            x=d[metric], y=d["Страховая"], orientation="h",
            text=texts, textposition="outside", cliponaxis=False,
            marker=dict(color=d[metric], colorscale=colorscale, showscale=False),
            customdata=customdata, hovertemplate=hover,
        )
    )
    fig.update_layout(
        height=max(400, 40 * len(d) + 100), bargap=0.3,
        margin=dict(l=10, r=110, t=20, b=10),
        yaxis=dict(automargin=True, title=""),
        xaxis=dict(title="Выручка, ₽" if metric == "Выручка" else "Уникальные пациенты, чел.",
                   rangemode="tozero", nticks=5, tickangle=0),
    )
    return _finalize(fig)


def chart_pareto(ins: pd.DataFrame) -> go.Figure:
    d = ins.copy()
    d["cum"] = d["Выручка"].cumsum() / d["Выручка"].sum() * 100
    fig = go.Figure()
    fig.add_bar(
        x=d["Страховая"], y=d["Выручка"], name="Выручка",
        marker=dict(color=d["Выручка"], colorscale=SCALE_BLUES, showscale=False),
        customdata=d["Доля выручки, %"].map(fmt_pct),
        hovertemplate="%{x}<br>Выручка: %{y:,.0f} ₽<br>Доля: %{customdata}<extra></extra>",
    )
    fig.add_scatter(
        x=d["Страховая"], y=d["cum"], name="Накопительная доля, %",
        yaxis="y2", mode="lines+markers", line=dict(color=COLOR_LINE, width=2),
        hovertemplate="%{x}<br>Накоплено: %{y:.1f}% выручки<extra></extra>",
    )
    fig.add_hline(y=80, line_dash="dot", line_color="#98A2B3", yref="y2")
    fig.update_layout(
        template=PLOTLY_TEMPLATE, height=460,
        margin=dict(l=10, r=10, t=30, b=10),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0),
        yaxis=dict(title="Выручка, ₽", rangemode="tozero"),
        yaxis2=dict(title="Накопительная доля, %", overlaying="y", side="right",
                    range=[0, 105], showgrid=False),
        xaxis=dict(title="", tickangle=-45),
    )
    return _finalize(fig)


def chart_scatter(ins: pd.DataFrame) -> go.Figure:
    customdata = np.stack(
        [
            ins["Выручка"].map(fmt_money),
            ins["Визиты"].astype(str),
            ins["Услуги"].astype(str),
        ],
        axis=-1,
    )
    fig = go.Figure(
        go.Scatter(
            x=ins["Пациенты"], y=ins["Средний чек пациента"],
            mode="markers", text=ins["Страховая"], customdata=customdata,
            marker=dict(
                size=ins["Выручка"], sizemode="area",
                sizeref=2.0 * ins["Выручка"].max() / (55**2), sizemin=6,
                color=ins["Выручка"], colorscale=SCALE_BLUES, showscale=False,
                line=dict(width=1, color="#FFFFFF"),
            ),
            hovertemplate=(
                "<b>%{text}</b><br>Пациенты: %{x} чел."
                "<br>Средний чек пациента: %{y:,.0f} ₽"
                "<br>Выручка: %{customdata[0]} · Визиты: %{customdata[1]}"
                " · Услуги: %{customdata[2]}<extra></extra>"
            ),
        )
    )
    med_x, med_y = ins["Пациенты"].median(), ins["Средний чек пациента"].median()
    fig.add_vline(x=med_x, line_dash="dot", line_color="#98A2B3")
    fig.add_hline(y=med_y, line_dash="dot", line_color="#98A2B3")
    fig.update_layout(
        height=460, margin=dict(l=10, r=10, t=30, b=10),
        xaxis=dict(title="Уникальные пациенты, чел.", rangemode="tozero"),
        yaxis=dict(title="Средний чек пациента, ₽", rangemode="tozero"),
    )
    return _finalize(fig)


def chart_services(svc: pd.DataFrame, top_n=15) -> go.Figure:
    d = svc.head(top_n).iloc[::-1].reset_index(drop=True)
    label = d["Услуга"].str.slice(0, 55).str.strip() + np.where(
        d["Услуга"].str.len() > 55, "…", ""
    )
    # Услуги с одинаковым усечённым названием («…оториноларинголога п…»)
    # Plotly склеивает в одну категорию — делаем подписи уникальными
    # невидимыми символами, отображаемый текст не меняется.
    label = [lbl + "\u200b" * i for i, lbl in enumerate(label)]
    texts = [f"{fmt_money(v)} · {fmt_int(c)} шт." for v, c in zip(d["Выручка"], d["Кол-во"])]
    customdata = np.stack(
        [
            d["Услуга"],
            d["Кол-во"].astype(str),
            d["Выручка"].map(fmt_money),
            d["Средняя цена"].map(fmt_money),
            d["Пациенты"].astype(str),
        ],
        axis=-1,
    )
    fig = go.Figure(
        go.Bar(
            x=d["Выручка"], y=label, orientation="h",
            text=texts, textposition="outside", cliponaxis=False,
            marker=dict(color=d["Выручка"], colorscale=SCALE_GREENS, showscale=False),
            customdata=customdata,
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>Выручка: %{customdata[2]}"
                "<br>Оказано: %{customdata[1]} шт. · Средняя цена: %{customdata[3]}"
                "<br>Пациенты: %{customdata[4]} чел.<extra></extra>"
            ),
        )
    )
    fig.update_layout(
        height=max(400, 38 * len(d) + 120), bargap=0.35,
        margin=dict(l=10, r=110, t=20, b=10),
        yaxis=dict(automargin=True, title=""),
        xaxis_title="Выручка, ₽",
    )
    return _finalize(fig)


def chart_loyalty(patients_visits: pd.Series) -> go.Figure:
    buckets = pd.cut(
        patients_visits, bins=[0, 1, 2, 10**9],
        labels=["1 визит", "2 визита", "3 и более"],
    ).value_counts().reindex(["1 визит", "2 визита", "3 и более"]).fillna(0)
    fig = go.Figure(
        go.Pie(
            labels=buckets.index, values=buckets.values, hole=0.55,
            marker=dict(colors=["#84CC16", "#2C7FB8", "#08306B"]),
            textinfo="percent", sort=False,
            hovertemplate="%{label}: %{value} чел. (%{percent})<extra></extra>",
        )
    )
    fig.update_layout(
        template=PLOTLY_TEMPLATE, height=340,
        legend=dict(orientation="h", yanchor="top", y=-0.05, x=0.5, xanchor="center"),
        margin=dict(l=10, r=10, t=10, b=10),
        annotations=[dict(text="визиты<br>пациентов", x=0.5, y=0.5,
                          font_size=14, showarrow=False, font_color="#667085")],
    )
    return _finalize(fig)


# ---------------------------------------------------------------- выгрузки
def to_excel_bytes(sheets: dict) -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="xlsxwriter") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name[:31], index=False)
    return bio.getvalue()


# ---------------------------------------------------------------- интерфейс
def render_start_screen():
    st.title("🏥 ДМС · дашборд клиники")
    st.markdown(
        '<div class="app-caption">Загрузите отчёт «ДМС» — слева в панели, '
        "и получите полный разбор по страховым компаниям.</div>",
        unsafe_allow_html=True,
    )
    with st.expander("📖 Как это работает", expanded=True):
        st.markdown(
            """
            **Шаг 1.** Выгрузите из МИС отчёт **«ДМС»** за нужный период
            (Excel, `.xlsx` или `.xls`) — тот самый, где колонки
            «Номер карты · ФИО пациента · Услуга · Дата приема · Страховая ·
            Розница · Стоимость по страховой».

            **Шаг 2.** Загрузите файл кнопкой в боковой панели.
            Клиника и период подтянутся из шапки отчёта автоматически.

            **Шаг 3.** Смотрите вкладки:

            | Вкладка | Что показывает |
            |---|---|
            | **Обзор** | KPI клиники, динамика по дням, топ страховых |
            | **Страховые** | Рейтинг страховых по выручке и пациентам, Парето, карта эффективности |
            | **Пациенты и услуги** | Топ услуг и пациентов, повторные визиты |
            | **Карточка страховой** | Полный портрет одной страховой компании |
            | **Данные** | Исходная таблица, аномалии, выгрузка в Excel |

            Названия страховых автоматически склеиваются по смыслу:
            `САО "РЕСО-Гарантия"` = `Ресо-Гарантия СПАО` и т.п.
            (можно отключить в фильтрах).
            """
        )
    st.info("👈 Файл пока не загружен — жду отчёт в боковой панели.")


def main():
    with st.sidebar:
        st.header("📤 Отчёт")
        uploaded = st.file_uploader(
            "Один отчёт «ДМС» вашей клиники",
            type=["xlsx", "xls"],
            accept_multiple_files=False,
            help="Excel-выгрузка отчёта «ДМС» из МИС за выбранный период",
        )
        st.caption(f"Версия приложения: {APP_VERSION}")

    if uploaded is None:
        render_start_screen()
        return

    try:
        df_raw, meta, issues = load_report(uploaded.getvalue(), uploaded.name)
    except Exception as exc:  # noqa: BLE001 — показываем пользователю понятную ошибку
        st.error(f"Не удалось прочитать файл **{uploaded.name}**: {exc}")
        return

    if df_raw.empty:
        st.warning("В файле не найдено ни одной строки с данными.")
        return

    clinic, p_from, p_to = meta["clinic"], meta["period_from"], meta["period_to"]
    meta_key = re.sub(r"\W+", "_", f"{clinic}_{p_from}_{p_to}")

    # ----------------------------------------------------- фильтры (сайдбар)
    with st.sidebar:
        st.success(f"**{clinic}**\n\nПериод: {p_from:%d.%m.%Y} — {p_to:%d.%m.%Y}", icon="🏥")
        st.caption(f"Файл: {uploaded.name} · строк: {fmt_int(len(df_raw))}")

        st.divider()
        st.subheader("⚙️ Фильтры")

        all_insurers = sorted(df_raw["insurer"].unique())
        use_norm = st.checkbox(
            "Склеивать варианты названий страховых",
            value=True, key=f"norm_{meta_key}",
            help="Объединяет разные написания одной страховой "
                 '(САО "РЕСО-Гарантия" = «Ресо-Гарантия СПАО»)',
        )
        picked_insurers = st.multiselect(
            "Страховые компании",
            options=all_insurers,
            default=all_insurers,
            key=f"ins_{meta_key}",
        )
        picked_insurers = [i for i in picked_insurers if i in all_insurers] or all_insurers

        d_min, d_max = df_raw["date"].min().date(), df_raw["date"].max().date()
        picked_dates = st.date_input(
            "Период внутри отчёта",
            value=(d_min, d_max), min_value=d_min, max_value=d_max,
            key=f"dates_{meta_key}",
        )

    # Применяем фильтры
    src = df_raw if use_norm else df_raw.assign(insurer=df_raw["insurer_raw"])
    df = src[src["insurer"].isin(picked_insurers)]
    if isinstance(picked_dates, (tuple, list)) and len(picked_dates) == 2:
        d0, d1 = picked_dates
    elif isinstance(picked_dates, (tuple, list)) and len(picked_dates) == 1:
        d0 = d1 = picked_dates[0]
    else:
        d0 = d1 = picked_dates if isinstance(picked_dates, date) else d_min
    df = df[(df["date"] >= pd.Timestamp(d0)) & (df["date"] <= pd.Timestamp(d1))]

    if df.empty:
        st.warning("По выбранным фильтрам данных нет — ослабьте фильтры слева.")
        return

    # ----------------------------------------------------- шапка
    st.title(f"🏥 {clinic}")
    st.markdown(
        f'<div class="app-caption">ДМС · отчёт за период '
        f"<b>{p_from:%d.%m.%Y} — {p_to:%d.%m.%Y}</b> · версия {APP_VERSION}</div>",
        unsafe_allow_html=True,
    )
    for msg in issues:
        st.warning(msg, icon="⚠️")

    ins = agg_by_insurer(df)
    daily = agg_daily(df)
    svc = agg_services(df)
    patients = agg_patients(df)

    total_rev = df["ins_cost"].sum()
    total_retail = df["retail"].sum()
    n_patients = df["patient_id"].nunique()
    n_visits = df["visit_key"].nunique()
    n_services = len(df)

    tab1, tab2, tab3, tab4, tab5 = st.tabs(
        ["📊 Обзор", "🏆 Страховые", "🧑‍🤝‍🧑 Пациенты и услуги",
         "🔎 Карточка страховой", "📁 Данные"]
    )

    # ======================================================== 1. ОБЗОР
    with tab1:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Выручка по ДМС", fmt_money(total_rev))
        c2.metric("Уникальные пациенты", fmt_int(n_patients))
        c3.metric("Визиты", fmt_int(n_visits),
                  help="Один визит = пациент в один день (в нём может быть несколько услуг)")
        c4.metric("Оказано услуг", fmt_int(n_services))

        c5, c6, c7, c8 = st.columns(4)
        c5.metric("Средний чек пациента", fmt_money(total_rev / max(n_patients, 1)))
        c6.metric("Средний чек визита", fmt_money(total_rev / max(n_visits, 1)))
        c7.metric("Средняя цена услуги", fmt_money(total_rev / max(n_services, 1)))
        c8.metric(
            "Разница с розницей", fmt_money(total_retail - total_rev),
            delta=fmt_pct((1 - total_rev / total_retail) * 100 if total_retail else 0),
            delta_color="inverse",
            help="Розница минус оплата страховыми. Положительная скидка — "
                 "страховые платят меньше прайса; отрицательная — больше прайса.",
        )

        st.subheader("Динамика по дням")
        st.markdown("**Выручка по ДМС по дням**")
        st.plotly_chart(chart_daily_revenue(daily), use_container_width=True)
        st.markdown("**Уникальные пациенты по дням**")
        st.plotly_chart(chart_daily_patients(daily), use_container_width=True)

        st.subheader("Лидеры периода")
        col_l, col_r = st.columns(2)
        with col_l:
            st.markdown("**Топ-10 страховых по выручке**")
            st.plotly_chart(
                chart_top_insurers(ins, "Выручка", SCALE_BLUES),
                use_container_width=True,
            )
        with col_r:
            st.markdown("**Топ-10 страховых по уникальным пациентам**")
            st.plotly_chart(
                chart_top_insurers(ins, "Пациенты", SCALE_GREENS),
                use_container_width=True,
            )

    # ======================================================== 2. СТРАХОВЫЕ
    with tab2:
        top1_share = ins["Доля выручки, %"].iloc[0]
        top3_share = ins["Доля выручки, %"].head(3).sum()
        k1, k2 = st.columns(2)
        k1.metric("Страховых в отчёте", fmt_int(len(ins)))
        k2.metric("Доля топ-3 страховых", fmt_pct(top3_share),
                  help="Концентрация выручки: чем выше, тем сильнее клиника зависит от пары страховых")
        k3, k4 = st.columns(2)
        k3.metric("Лидер по выручке", ins["Страховая"].iloc[0],
                  delta=fmt_pct(top1_share) + " выручки", delta_color="off")
        best_loyal = ins.sort_values("Средний чек пациента", ascending=False).iloc[0]
        k4.metric("Самый «дорогой» пациент у", best_loyal["Страховая"],
                  delta=fmt_money(best_loyal["Средний чек пациента"]) + " / пациент",
                  delta_color="off")

        st.subheader("Рейтинг страховых компаний")
        show = ins.copy()
        show["Выручка"] = show["Выручка"].map(fmt_money)
        show["Розничный прайс"] = show["Розничный прайс"].map(fmt_money)
        show["Разница с розницей"] = show["Разница с розницей"].map(fmt_money)
        show["Средний чек пациента"] = show["Средний чек пациента"].map(fmt_money)
        show["Средний чек визита"] = show["Средний чек визита"].map(fmt_money)
        st.dataframe(
            show,
            use_container_width=True, hide_index=True,
            height=min(70 + 35 * len(show), 720),
            column_config={
                "Доля выручки, %": st.column_config.ProgressColumn(
                    "Доля выручки", format="%.1f%%", min_value=0,
                    max_value=float(ins["Доля выручки, %"].max()),
                ),
                "Скидка к рознице, %": st.column_config.NumberColumn(format="%.1f%%"),
            },
            column_order=[
                "Ранг", "Страховая", "Выручка", "Доля выручки, %", "Пациенты",
                "Визиты", "Услуги", "Средний чек пациента", "Средний чек визита",
                "Скидка к рознице, %", "Розничный прайс", "Разница с розницей",
            ],
        )
        st.caption(
            "🥇🥈🥉 — по выручке за период. «Скидка к рознице» — на сколько процентов "
            "страховая платит меньше розничного прайса (отрицательное значение — платит больше)."
        )

        st.subheader("Парето: концентрация выручки")
        st.plotly_chart(chart_pareto(ins), use_container_width=True)

        st.subheader("Карта эффективности страховых")
        st.markdown(
            '<div class="kpi-note">По горизонтали — сколько пациентов привела страховая, '
            "по вертикали — сколько клиника зарабатывает на одном её пациенте. "
            "Правый верхний квадрант — лучшие партнёры.</div>",
            unsafe_allow_html=True,
        )
        st.plotly_chart(chart_scatter(ins), use_container_width=True)

    # ======================================================== 3. ПАЦИЕНТЫ И УСЛУГИ
    with tab3:
        visits_per_patient = df.drop_duplicates("visit_key").groupby("patient_id").size()
        repeat_share = (visits_per_patient >= 2).mean() * 100
        c1, c2, c3 = st.columns(3)
        c1.metric("Пациентов с 2+ визитами", fmt_pct(repeat_share))
        c2.metric("Визитов на пациента", f"{n_visits / max(n_patients, 1):.2f}".replace(".", ","))
        c3.metric("Услуг на визит", f"{n_services / max(n_visits, 1):.2f}".replace(".", ","))

        col_a, col_b = st.columns([2, 1])
        with col_a:
            st.subheader(f"Топ-{min(15, len(svc))} услуг по выручке")
            st.plotly_chart(chart_services(svc), use_container_width=True)
        with col_b:
            st.subheader("Повторные визиты")
            st.plotly_chart(chart_loyalty(visits_per_patient), use_container_width=True)
            st.caption(
                "Пациенты, пришедшие больше одного раза за период, — индикатор "
                "качества маршрутизации внутри клиники."
            )

        st.subheader("Топ-20 пациентов по выручке")
        st.caption("Нажмите на строку пациента — раскроется состав его услуг за период.")
        for _, p in patients.head(20).iterrows():
            title = (
                f"**{p['Пациент']}** · {fmt_money(p['Выручка'])} · "
                f"{p['Визиты']} виз. · {p['Услуги']} усл. — {p['Страховые']}"
            )
            with st.expander(title, expanded=False):
                rows = df[df["patient_id"] == p["_pid"]]
                det = (
                    rows.groupby("service")
                    .agg(
                        Даты=("date", lambda s: ", ".join(sorted({d.strftime('%d.%m') for d in s}))),
                        **{"Кол-во": ("ins_cost", "size"),
                           "Сумма": ("ins_cost", "sum"),
                           "Средняя цена": ("ins_cost", "mean")},
                    )
                    .sort_values("Сумма", ascending=False)
                    .reset_index()
                    .rename(columns={"service": "Услуга"})
                )
                for col in ("Сумма", "Средняя цена"):
                    det[col] = det[col].map(fmt_money)
                st.dataframe(det, use_container_width=True, hide_index=True)

        with st.expander("Все услуги (полная таблица)"):
            svc_show = svc.copy()
            for col in ("Выручка", "Средняя цена"):
                svc_show[col] = svc_show[col].map(fmt_money)
            st.dataframe(svc_show, use_container_width=True, hide_index=True,
                         height=min(70 + 35 * min(len(svc_show), 40), 800))

    # ======================================================== 4. КАРТОЧКА СТРАХОВОЙ
    with tab4:
        options = ins["Страховая"].tolist()
        sel = st.selectbox(
            "Страховая компания", options=options,
            key=f"card_ins_{meta_key}_{len(options)}",
        )
        one = df[df["insurer"] == sel]
        row = ins[ins["Страховая"] == sel].iloc[0]

        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Ранг по выручке", row["Ранг"])
        c2.metric("Выручка", fmt_money_short(row["Выручка"]),
                  delta=fmt_pct(row["Доля выручки, %"]) + " выручки",
                  delta_color="off", help=fmt_money(row["Выручка"]))
        c3.metric("Пациенты", fmt_int(row["Пациенты"]))
        c4.metric("Визиты", fmt_int(row["Визиты"]),
                  delta=f"{fmt_int(row['Услуги'])} услуг", delta_color="off")
        c5.metric("Скидка к рознице", fmt_pct(row["Скидка к рознице, %"]))

        one_daily = agg_daily(one)
        st.markdown("**Выручка по дням**")
        st.plotly_chart(chart_daily_revenue(one_daily), use_container_width=True)
        st.markdown("**Пациенты по дням**")
        st.plotly_chart(chart_daily_patients(one_daily), use_container_width=True)

        col_s, col_p = st.columns(2)
        with col_s:
            st.markdown("**Топ услуг этой страховой**")
            one_svc = agg_services(one).head(12)
            for col in ("Выручка", "Средняя цена"):
                one_svc[col] = one_svc[col].map(fmt_money)
            st.dataframe(one_svc, use_container_width=True, hide_index=True, height=440)
        with col_p:
            st.markdown("**Пациенты этой страховой**")
            one_pat = agg_patients(one)
            one_pat["Выручка"] = one_pat["Выручка"].map(fmt_money)
            st.dataframe(
                one_pat.drop(columns=["Страховые", "_pid"]),
                use_container_width=True, hide_index=True, height=440,
            )

    # ======================================================== 5. ДАННЫЕ
    with tab5:
        st.subheader("Исходные данные (после фильтров)")
        raw_show = df[["date", "fio", "service", "insurer", "retail", "ins_cost", "discount"]].copy()
        raw_show.columns = ["Дата приема", "ФИО пациента", "Услуга", "Страховая",
                            "Розница", "Стоимость по страховой", "Разница"]
        raw_show = raw_show.sort_values("Дата приема")
        raw_show["Дата приема"] = raw_show["Дата приема"].dt.strftime("%d.%m.%Y")
        st.dataframe(raw_show, use_container_width=True, hide_index=True, height=520)

        xlsx = to_excel_bytes(
            {
                "Сводка по страховым": ins,
                "Услуги": svc,
                "Пациенты": patients.drop(columns=["_pid"]),
                "Исходные данные": raw_show,
            }
        )
        st.download_button(
            "⬇️ Скачать сводку в Excel",
            data=xlsx,
            file_name=f"ДМС_сводка_{p_from:%Y-%m-%d}_{p_to:%Y-%m-%d}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        st.subheader("Контроль данных")
        zero_cost = df[df["ins_cost"] == 0]
        a1, _a2, _a3 = st.columns(3)
        a1.metric("Услуг с нулевой оплатой страховой", fmt_int(len(zero_cost)),
                  help="Розничная стоимость этих услуг: " + fmt_money(zero_cost["retail"].sum()))

        if len(zero_cost):
            with st.expander(f"Услуги с нулевой оплатой ({len(zero_cost)})"):
                z = zero_cost[["date", "fio", "service", "insurer", "retail"]].copy()
                z.columns = ["Дата", "Пациент", "Услуга", "Страховая", "Розница"]
                z["Дата"] = z["Дата"].dt.strftime("%d.%m.%Y")
                st.dataframe(z, use_container_width=True, hide_index=True)
        if use_norm and meta["merged_insurers"]:
            with st.expander("Как объединились названия страховых"):
                rows = [
                    {"Единое название": k, "Варианты в отчёте": " · ".join(v)}
                    for k, v in sorted(meta["merged_insurers"].items())
                ]
                st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
