"""
WB/Ozon Price Processor — Автоматизация прайсов поставщиков.

Версия 4: поддержка .ods (OpenDocument Spreadsheet) через odfpy,
чтение всех листов Excel-книги, добавление колонки «Лист»,
пропуск пустых и нерелевантных листов (Титульник, Контакты и т.п.).
"""

import io
import logging
import math
import re
from pathlib import Path
from typing import Any, Dict, List, Optional

import numpy as np
import pandas as pd
import streamlit as st

LOG_FILE = Path(__file__).parent / "app.log"


def setup_logging() -> logging.Logger:
    log = logging.getLogger("price_processor")
    if not log.handlers:
        log.setLevel(logging.INFO)
        handler = logging.FileHandler(LOG_FILE, encoding="utf-8")
        handler.setFormatter(
            logging.Formatter("%(asctime)s | %(levelname)-8s | %(message)s")
        )
        log.addHandler(handler)
    return log


logger = setup_logging()

SKU_KEYWORDS = ["артикул", "sku", "код товара", "код", "арт", "id", "номер"]
PRICE_KEYWORDS = [
    "опт", "закупка", "закупочная", "оптовая",
    "стоимость", "цена", "price", "прайс",
]
NAME_KEYWORDS = ["наименование", "название", "товар", "name", "описание", "продукт"]
QTY_KEYWORDS = ["количество", "кол-во", "кол.", "остаток", "склад", "qty", "stock"]


def detect_column(columns: List[Any], keywords: List[str]) -> Optional[str]:
    for kw in keywords:
        for col in columns:
            if kw in str(col).lower():
                return col
    return None


def make_unique_columns(df: pd.DataFrame) -> pd.DataFrame:
    seen = {}
    new_cols = []
    for col in df.columns:
        c = str(col).strip()
        if c in seen:
            seen[c] += 1
            new_cols.append(f"{c}_{seen[c]}")
        else:
            seen[c] = 0
            new_cols.append(c)
    df.columns = new_cols
    return df


def find_header_row(raw: pd.DataFrame) -> int:
    all_kw = SKU_KEYWORDS + PRICE_KEYWORDS + NAME_KEYWORDS + QTY_KEYWORDS
    best_row, best_score = 0, -1
    for i in range(min(20, len(raw))):
        vals = [str(v).lower() for v in raw.iloc[i].tolist() if pd.notna(v)]
        score = sum(1 for kw in all_kw for v in vals if kw in v)
        if len(vals) >= 2:
            score += 1
        if score > best_score:
            best_score, best_row = score, i
    return best_row


def _process_single_sheet(raw: pd.DataFrame, sheet_name: str) -> Optional[pd.DataFrame]:
    """Обрабатывает один лист: находит шапку, добавляет колонку «Лист».
    Возвращает None, если лист пустой."""
    if raw is None or raw.empty:
        return None
    hdr = find_header_row(raw)
    header_vals = raw.iloc[hdr].tolist()
    df = raw.iloc[hdr + 1:].copy()
    cols = [
        str(v).strip() if pd.notna(v) and str(v).strip() else f"col_{i}"
        for i, v in enumerate(header_vals)
    ]
    df.columns = cols
    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty:
        return None
    df = make_unique_columns(df)
    df["Лист"] = sheet_name
    return df


def _sheet_is_relevant(df: pd.DataFrame) -> bool:
    """Проверяет, что лист содержит ценовую колонку и колонку наименования/артикула."""
    cols = list(df.columns)
    has_price = detect_column(cols, PRICE_KEYWORDS) is not None
    has_name_or_sku = (
        detect_column(cols, NAME_KEYWORDS) is not None
        or detect_column(cols, SKU_KEYWORDS) is not None
    )
    return has_price and has_name_or_sku


def read_file(file) -> pd.DataFrame:
    """Читает .xlsx/.xls/.ods (все листы) или .csv. Возвращает объединённый
    DataFrame с колонкой «Лист». Пустые и нерелевантные листы пропускаются
    с записью в лог."""
    name = file.name.lower()

    # ----- CSV -----
    if name.endswith(".csv"):
        raw = None
        for enc in ["utf-8", "utf-8-sig", "cp1251", "latin-1"]:
            try:
                file.seek(0)
                raw = pd.read_csv(file, encoding=enc, sep=None, engine="python", header=None)
                break
            except Exception:
                continue
        if raw is None:
            raise ValueError("Не удалось прочитать CSV")
        df = _process_single_sheet(raw, Path(file.name).stem or "CSV")
        if df is None:
            raise ValueError("CSV не содержит данных")
        return df

    # ----- Excel / ODS: все листы книги -----
    ext = Path(file.name).suffix.lower()
    if ext == ".xls":
        engine = "xlrd"
    elif ext in (".xlsx", ".xlsm"):
        engine = "openpyxl"
    elif ext == ".ods":
        engine = "odf"
    else:
        engine = None

    try:
        file.seek(0)
        sheets: Dict[str, pd.DataFrame] = pd.read_excel(
            file, sheet_name=None, header=None, engine=engine,
        )
    except ImportError as e:
        if ext == ".xls":
            logger.exception("Не установлен xlrd для чтения .xls: %s", e)
            raise ValueError(
                "Для чтения файлов .xls нужна библиотека xlrd. "
                "Установите её командой: pip install xlrd>=2.0.1"
            ) from e
        if ext == ".ods":
            logger.exception("Не установлен odfpy для чтения .ods: %s", e)
            raise ValueError(
                "Для чтения файлов .ods нужна библиотека odfpy. "
                "Установите её командой: pip install odfpy>=1.4.1"
            ) from e
        raise

    frames: List[pd.DataFrame] = []
    skipped: List[str] = []

    for sheet_name, raw in sheets.items():
        try:
            df = _process_single_sheet(raw, sheet_name)
            if df is None:
                logger.warning(
                    "Лист '%s' в файле '%s' пустой — пропущен.",
                    sheet_name, file.name,
                )
                skipped.append(sheet_name)
                continue
            if not _sheet_is_relevant(df):
                logger.warning(
                    "Лист '%s' в файле '%s' не содержит нужных колонок "
                    "(цена + наименование/артикул) — пропущен.",
                    sheet_name, file.name,
                )
                skipped.append(sheet_name)
                continue
            frames.append(df)
        except Exception as e:
            logger.exception(
                "Ошибка обработки листа '%s' в '%s': %s",
                sheet_name, file.name, e,
            )
            skipped.append(sheet_name)

    if not frames:
        raise ValueError(
            f"В книге '{file.name}' нет подходящих листов с колонками "
            f"цены и наименования/артикула. Пропущены: "
            f"{', '.join(map(str, skipped)) or '—'}"
        )

    logger.info(
        "Файл '%s': обработано листов=%d, пропущено=%d",
        file.name, len(frames), len(skipped),
    )
    return pd.concat(frames, ignore_index=True)


def clean_price(value: Any) -> float:
    """Очищает цену: убирает буквы/валюты, корректно обрабатывает 1 250 / 99,00 / 1.250,00."""
    if pd.isna(value):
        return np.nan
    s = str(value).strip()
    if not s or s.lower() in {"nan", "none", "-", "—"}:
        return np.nan
    s = re.sub(r"[^\d.,\-]", "", s)
    if s in {"", "-", ".", ","}:
        return np.nan

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif s.count(".") > 1:
        parts = s.split(".")
        if len(parts[-1]) in (1, 2):
            s = "".join(parts[:-1]) + "." + parts[-1]
        else:
            s = "".join(parts)
    try:
        return float(s)
    except (ValueError, TypeError):
        return np.nan


def round_to_9(price: float) -> float:
    if pd.isna(price) or price <= 0:
        return price
    return float(math.ceil((price + 1) / 10) * 10 - 1)


# ---------------------------------------------------------------------------
st.set_page_config(page_title="WB/Ozon Price Processor", page_icon="📊", layout="wide")

with st.sidebar:
    st.header("⚙️ Настройки обработки")
    markup = st.slider("Наценка, %", 10, 200, 30, 5)
    round_9_flag = st.checkbox("Округлять розницу до «...9»", value=True)
    exclude_negative = st.checkbox(
        "Исключать позиции с отрицательным остатком", value=True,
        help="В прайсах остаток -1/-6 обычно значит «под заказ» или ошибку.",
    )
    st.divider()
    st.caption(f"📝 Логи пишутся в `{LOG_FILE.name}`")

st.title("📊 WB/Ozon Price Processor — Автоматизация прайсов")
st.caption("Загрузите прайс-листы поставщиков — сервис нормализует данные, удалит дубли и посчитает розничные цены.")

uploaded_files = st.file_uploader(
    "Загрузите прайс-листы поставщиков (.xlsx, .xls, .ods, .csv)",
    type=["xlsx", "xls", "ods", "csv"],
    accept_multiple_files=True,
)

if not uploaded_files:
    st.info("👆 Загрузите хотя бы один файл, чтобы начать обработку.")
    st.stop()

logger.info("Получено файлов: %d", len(uploaded_files))
all_frames: List[pd.DataFrame] = []
total_rows_loaded = 0

with st.spinner("🔄 Обработка файлов..."):
    for idx, uploaded_file in enumerate(uploaded_files):
        st.subheader(f"📄 {uploaded_file.name}")
        try:
            df = read_file(uploaded_file)
            total_rows_loaded += len(df)
            st.caption(
                f"Строк данных: **{len(df)}** · Колонок: **{len(df.columns)}** · "
                f"Определённые колонки: `{', '.join(map(str, df.columns))}`"
            )

            cols = list(df.columns)
            auto_sku = detect_column(cols, SKU_KEYWORDS)
            auto_price = detect_column(cols, PRICE_KEYWORDS)
            auto_name = detect_column(cols, NAME_KEYWORDS)
            auto_qty = detect_column(cols, QTY_KEYWORDS)

            # Если нет SKU — используем наименование как артикул
            sku_fallback_from_name = False
            if auto_sku is None and auto_name is not None:
                auto_sku = auto_name
                sku_fallback_from_name = True

            with st.expander(
                "🔧 Сопоставление колонок",
                expanded=sku_fallback_from_name or auto_price is None,
            ):
                if sku_fallback_from_name:
                    st.warning(
                        "⚠️ Колонка «Артикул / SKU» не найдена — "
                        "в качестве артикула используется наименование товара."
                    )
                key_prefix = f"{idx}_{uploaded_file.name}"

                sku_col = st.selectbox(
                    "Колонка с артикулом (или наименованием, если SKU нет)",
                    options=cols,
                    index=cols.index(auto_sku) if auto_sku in cols else 0,
                    key=f"sku_{key_prefix}",
                )
                price_col = st.selectbox(
                    "Колонка с закупочной ценой (Опт / закупка)",
                    options=cols,
                    index=cols.index(auto_price) if auto_price in cols else min(1, len(cols) - 1),
                    key=f"price_{key_prefix}",
                )
                name_col = st.selectbox(
                    "Колонка с названием товара",
                    options=["—"] + cols,
                    index=(cols.index(auto_name) + 1) if auto_name in cols else 0,
                    key=f"name_{key_prefix}",
                )
                qty_col = st.selectbox(
                    "Колонка с остатком / количеством (опционально)",
                    options=["—"] + cols,
                    index=(cols.index(auto_qty) + 1) if auto_qty in cols else 0,
                    key=f"qty_{key_prefix}",
                )

                if price_col == sku_col or (name_col != "—" and price_col == name_col):
                    st.error(
                        "❌ Колонка цены совпадает с колонкой наименования/артикула! "
                        "Выберите колонку «Опт, руб.» или другую ценовую колонку."
                    )

            if price_col == sku_col:
                st.error(
                    f"Файл **{uploaded_file.name}** пропущен: "
                    "цена и артикул — одна и та же колонка."
                )
                continue

            normalized = pd.DataFrame()
            normalized["sku"] = (
                df[sku_col].fillna("").astype(str).str.strip()
                .str.replace(r"\s+", " ", regex=True)
            )
            normalized["name"] = (
                df[name_col].fillna("").astype(str).str.strip()
                if name_col != "—"
                else normalized["sku"]
            )
            normalized["price"] = df[price_col].apply(clean_price)
            normalized["qty"] = df[qty_col].apply(clean_price) if qty_col != "—" else np.nan
            normalized["Лист"] = (
                df["Лист"].fillna("").astype(str)
                if "Лист" in df.columns
                else ""
            )

            before = len(normalized)
            normalized = normalized[normalized["sku"].str.len() > 0]
            normalized = normalized[normalized["price"].notna() & (normalized["price"] > 0)]
            if exclude_negative:
                normalized = normalized[
                    ~(normalized["qty"].notna() & (normalized["qty"] < 0))
                ]

            # Защита от «цен из наименования»
            if not normalized.empty and normalized["price"].mean() > 1_000_000:
                st.warning(
                    f"⚠️ Средняя цена в файле **{uploaded_file.name}** подозрительно большая "
                    f"({normalized['price'].mean():,.0f}). "
                    "Скорее всего, выбрана не та колонка цены. "
                    "Проверьте сопоставление колонок!"
                )

            st.caption(
                f"После фильтрации категорий/пустых строк: "
                f"**{len(normalized)}** из {before}"
            )
            all_frames.append(normalized)
            logger.info(
                "Файл '%s': строк=%d, SKU=%s, PRICE=%s",
                uploaded_file.name, len(df), sku_col, price_col,
            )

        except Exception as e:
            logger.exception("Ошибка обработки '%s': %s", uploaded_file.name, e)
            st.error(f"❌ Не удалось обработать **{uploaded_file.name}**: {e}")

if not all_frames:
    st.error("😔 Не удалось обработать ни один файл.")
    st.stop()

combined = pd.concat(all_frames, ignore_index=True)
rows_before_dedup = len(combined)
combined = (
    combined.sort_values("price")
    .drop_duplicates(subset=["sku"], keep="first")
    .reset_index(drop=True)
)
removed_dupes = rows_before_dedup - len(combined)

combined["retail_price"] = combined["price"] * (1 + markup / 100)
if round_9_flag:
    combined["retail_price"] = combined["retail_price"].apply(round_to_9)
combined["retail_price"] = combined["retail_price"].round(2)

st.divider()
st.subheader("📈 Аналитика")
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("📥 Загружено строк", f"{total_rows_loaded}")
c2.metric("🧹 Дублей удалено", f"{removed_dupes}")
c3.metric("✅ Итоговых товаров", f"{len(combined)}")
c4.metric(
    "💰 Ср. закупочная",
    f"{combined['price'].mean():,.2f} ₽" if not combined.empty else "—",
)
c5.metric(
    "🏷️ Ср. розничная",
    f"{combined['retail_price'].mean():,.2f} ₽" if not combined.empty else "—",
)

st.subheader("📋 Предпросмотр итоговой таблицы")
result = combined[["sku", "name", "price", "retail_price", "Лист"]].copy()
result.columns = ["Артикул", "Наименование", "Цена закупки", "Цена розничная", "Лист"]
result = result.sort_values("Артикул").reset_index(drop=True)
st.dataframe(result, use_container_width=True, height=420)

buffer = io.BytesIO()
try:
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        result.to_excel(writer, index=False, sheet_name="Prices")
    excel_bytes = buffer.getvalue()
except Exception as e:
    logger.exception("Ошибка формирования Excel: %s", e)
    st.error(f"❌ Не удалось сформировать Excel: {e}")
    excel_bytes = None

if excel_bytes:
    st.download_button(
        "⬇️ Скачать wb_upload_ready.xlsx",
        data=excel_bytes,
        file_name="wb_upload_ready.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )