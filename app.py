import io
import time
import pandas as pd
import requests
import streamlit as st
from openpyxl.styles import PatternFill

# -----------------------------------------------------------------------------
# 1. КОНФИГУРАЦИЯ СТРАНИЦЫ И СОСТОЯНИЯ
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="Анализатор тарифов СДЭК для Ozon realFBS",
    page_icon="📦",
    layout="wide"
)

if "results_df" not in st.session_state:
    st.session_state.results_df = None
if "stop_calc" not in st.session_state:
    st.session_state.stop_calc = False


# -----------------------------------------------------------------------------
# 2. ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ (API и Excel)
# -----------------------------------------------------------------------------
def get_cdek_token(client_id: str, client_secret: str) -> str:
    url = "https://api.cdek.ru/v2/oauth/token"
    payload = {
        "grant_type": "client_credentials",
        "client_id": client_id.strip(),
        "client_secret": client_secret.strip()
    }
    resp = requests.post(url, data=payload, timeout=15)
    resp.raise_for_status()
    return resp.json()["access_token"]


@st.cache_data(ttl=86400, show_spinner="Загружаем актуальную базу ПВЗ СДЭК по России...")
def fetch_cdek_cities(client_id: str, client_secret: str) -> pd.DataFrame:
    token = get_cdek_token(client_id, client_secret)
    headers = {"Authorization": f"Bearer {token}"}
    url = "https://api.cdek.ru/v2/deliverypoints"
    params = {"country_code": "RU"}

    resp = requests.get(url, headers=headers, params=params, timeout=120)
    resp.raise_for_status()
    points = resp.json()

    cities_map = {}
    for pt in points:
        loc = pt.get("location", {})
        city_code = loc.get("city_code")
        if not city_code:
            continue

        pt_type = pt.get("type", "")
        if city_code not in cities_map:
            cities_map[city_code] = {
                "city_code": city_code,
                "region": loc.get("region", "Не указан"),
                "city": loc.get("city", "Не указан"),
                "pvz_count": 0,
                "postamat_count": 0
            }

        if pt_type == "PVZ":
            cities_map[city_code]["pvz_count"] += 1
        elif pt_type == "POSTAMAT":
            cities_map[city_code]["postamat_count"] += 1

    df = pd.DataFrame(list(cities_map.values()))
    df = df.sort_values(by=["region", "city"]).reset_index(drop=True)
    return df


def calculate_tariff_debug(token: str, from_code: int, to_code: int, tariff_code: int,
                           weight: int, length: int, width: int, height: int):
    """Возвращает (total_sum, period_min, period_max, error_text, raw_response)"""
    url = "https://api.cdek.ru/v2/calculator/tarifflist"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    payload = {
        "tariff_code": tariff_code,
        "from_location": {"code": from_code},
        "to_location": {"code": to_code},
        "packages": [
            {
                "weight": weight,
                "length": length,
                "width": width,
                "height": height
            }
        ]
    }

    for attempt in range(3):
        try:
            resp = requests.post(url, json=payload, headers=headers, timeout=15)
            
            # Сохраняем полный ответ для диагностики
            raw_response = f"Status: {resp.status_code}\nBody: {resp.text[:500]}"
            
            if resp.status_code == 401:
                return "TOKEN_EXPIRED", None, None, "Токен истёк", raw_response
            if resp.status_code == 429:
                time.sleep(1.5 * (attempt + 1))
                continue
            if resp.status_code in (400, 404):
                msg = ""
                try:
                    j = resp.json()
                    if isinstance(j, dict):
                        errs = j.get("errors") or []
                        if isinstance(errs, list) and errs and isinstance(errs[0], dict):
                            msg = errs[0].get("message") or str(errs[0])
                        else:
                            msg = j.get("message") or j.get("error_description") or ""
                except Exception:
                    msg = resp.text[:200]
                return None, None, None, (msg or f"Ошибка {resp.status_code}"), raw_response
            
            resp.raise_for_status()

            data = resp.json()
            
            # Проверяем структуру ответа
            if isinstance(data, list):
                if len(data) == 0:
                    return None, None, None, "API вернул пустой список тарифов", raw_response
                
                target = None
                for t in data:
                    if isinstance(t, dict) and (t.get("tariff_code") == tariff_code or t.get("code") == tariff_code):
                        target = t
                        break
                
                if target is None:
                    # Показываем какие тарифы вернулись
                    available_codes = [t.get("tariff_code") or t.get("code") for t in data if isinstance(t, dict)]
                    return None, None, None, f"Тариф {tariff_code} не найден. Доступные: {available_codes}", raw_response
                
                data = target
            
            # Проверяем есть ли total_sum
            if "total_sum" not in data:
                return None, None, None, f"В ответе нет поля total_sum. Поля: {list(data.keys())}", raw_response
            
            return (data.get("total_sum"), data.get("period_min"),
                    data.get("period_max"), None, raw_response)
                    
        except requests.RequestException as e:
            if attempt == 2:  # Последняя попытка
                return None, None, None, f"Сетевая ошибка: {e}", ""
            time.sleep(1)
    
    return None, None, None, "Превышено количество попыток", ""


def generate_excel(df_cities: pd.DataFrame, df_regions: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_regions.to_excel(writer, sheet_name="Сводка по регионам", index=False)
        df_cities.to_excel(writer, sheet_name="Все города", index=False)

        wb = writer.book
        ws_cities = wb["Все города"]

        green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
        red_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

        if "Статус" in df_cities.columns:
            status_col_idx = list(df_cities.columns).index("Статус") + 1
            for row in range(2, ws_cities.max_row + 1):
                status_val = ws_cities.cell(row=row, column=status_col_idx).value
                fill = green_fill if status_val == "Выгодно" else (red_fill if status_val == "Невыгодно" else None)
                if fill:
                    for col in range(1, ws_cities.max_column + 1):
                        ws_cities.cell(row=row, column=col).fill = fill

        for sheet in [wb["Сводка по регионам"], ws_cities]:
            for col in sheet.columns:
                max_len = max(len(str(cell.value or "")) for cell in col)
                sheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 45)

    return output.getvalue()


# -----------------------------------------------------------------------------
# 3. ИНТЕРФЕЙС STREAMLIT (SIDEBAR)
# -----------------------------------------------------------------------------
with st.sidebar:
    st.header("🔑 Ключи API СДЭК")
    default_id = st.secrets.get("CDEK_CLIENT_ID", "") if hasattr(st, "secrets") else ""
    default_secret = st.secrets.get("CDEK_CLIENT_SECRET", "") if hasattr(st, "secrets") else ""

    client_id = st.text_input("Account (Client ID)", value=default_id, type="password")
    client_secret = st.text_input("Secure password (Secret)", value=default_secret, type="password")

    st.divider()
    st.header("📦 Параметры отправки")
    from_code = st.number_input("Код города отправления (288 = Благовещенск)", value=288, step=1)

    # Запасной список тарифов
    tariff_options = {
        "136 — Посылка склад-склад": 136,
        "137 — Посылка склад-дверь": 137,
        "233 — Посылка дверь-склад": 233,
        "234 — Экономичная посылка склад-склад": 234,
        "235 — Экономичная посылка склад-дверь": 235,
        "236 — Экономичная посылка дверь-склад": 236,
        "291 — Посылка склад-постамат": 291,
        "361 — Экспресс лайт дверь-постамат": 361,
        "363 — Экспресс лайт склад-постамат": 363,
        "366 — Посылка дверь-постамат": 366,
        "368 — Посылка склад-постамат": 368,
        "483 — Экспресс склад-склад": 483,
    }

    selected_tariff_label = st.selectbox("Тариф СДЭК", list(tariff_options.keys()))
    tariff_code = tariff_options[selected_tariff_label]

    weight = st.number_input("Вес посылки (граммы)", min_value=1, value=1500, step=100)
    col_l, col_w, col_h = st.columns(3)
    with col_l:
        length = st.number_input("Длина (см)", min_value=1, value=30)
    with col_w:
        width = st.number_input("Ширина (см)", min_value=1, value=20)
    with col_h:
        height = st.number_input("Высота (см)", min_value=1, value=10)

    st.divider()
    st.header("💰 Фильтр рентабельности")
    max_price = st.number_input("Макс. выгодная цена доставки (₽)", min_value=50, value=800, step=50)


# -----------------------------------------------------------------------------
# 4. ОСНОВНАЯ ЛОГИКА ПРИЛОЖЕНИЯ
# -----------------------------------------------------------------------------
st.title("📦 Анализ стоимости доставки СДЭК для Ozon realFBS")
st.markdown("Инструмент проверяет тарифы по вашему договору СДЭК из **Благовещенска** по всем городам РФ, где есть ПВЗ или постаматы.")

if not client_id or not client_secret:
    st.info("👈 Введите **Account** и **Secure password** из личного кабинета СДЭК (`lk.cdek.ru` → Интеграция) в меню слева, чтобы загрузить базу городов.")
    st.stop()

try:
    cities_df = fetch_cdek_cities(client_id, client_secret)
except Exception as e:
    st.error(f"Ошибка авторизации или загрузки городов СДЭК. Проверьте правильность ключей. Детали: {e}")
    st.stop()

all_regions = sorted(cities_df["region"].unique().tolist())

st.subheader("1. Выберите область проверки")
check_mode = st.radio(
    "Что проверяем?",
    ["Выбранные регионы (быстрый тест)", "Вся Россия (~3 500 городов, займёт 15–20 минут)"],
    horizontal=True
)

if check_mode == "Выбранные регионы (быстрый тест)":
    selected_regions = st.multiselect(
        "Выберите один или несколько регионов:",
        options=all_regions,
        default=[r for r in ["Амурская область", "Приморский край", "Ростовская область"] if r in all_regions]
    )
    target_df = cities_df[cities_df["region"].isin(selected_regions)].copy()
else:
    target_df = cities_df.copy()

st.write(f"Городов и посёлков к проверке: **{len(target_df)}**")

col_btn1, col_btn2 = st.columns([1, 4])
with col_btn1:
    start_btn = st.button("🚀 Запустить расчёт", type="primary", disabled=len(target_df) == 0)
with col_btn2:
    if st.button("🛑 Остановить"):
        st.session_state.stop_calc = True


if start_btn:
    st.session_state.stop_calc = False
    token = get_cdek_token(client_id, client_secret)

    progress_bar = st.progress(0)
    status_text = st.empty()
    metrics_placeholder = st.empty()
    debug_placeholder = st.empty()

    results = []
    total = len(target_df)
    first_debug_response = None

    for idx, row in enumerate(target_df.itertuples(), start=1):
        if st.session_state.stop_calc:
            st.warning("Расчёт остановлен пользователем. Показаны уже собранные данные.")
            break

        status_text.text(f"Обработано {idx} из {total}: {row.region}, {row.city}...")

        price, p_min, p_max, err, raw_resp = calculate_tariff_debug(
            token, from_code, row.city_code, tariff_code, weight, length, width, height
        )

        # Сохраняем первый ответ для диагностики
        if idx == 1:
            first_debug_response = raw_resp

        if price == "TOKEN_EXPIRED":
            token = get_cdek_token(client_id, client_secret)
            price, p_min, p_max, err, raw_resp = calculate_tariff_debug(
                token, from_code, row.city_code, tariff_code, weight, length, width, height
            )

        if price is not None and isinstance(price, (int, float)):
            status = "Выгодно" if price <= max_price else "Невыгодно"
            days_str = f"{p_min}-{p_max}" if p_min != p_max else f"{p_min}"
            reason = ""
        else:
            price = None
            status = "Тариф недоступен"
            days_str = "-"
            reason = err or "Неизвестная ошибка"

        results.append({
            "Регион": row.region,
            "Населённый пункт": row.city,
            "Код города СДЭК": row.city_code,
            "ПВЗ (шт)": row.pvz_count,
            "Постаматы (шт)": row.postamat_count,
            "Стоимость (₽)": price,
            "Срок (дн)": days_str,
            "Статус": status,
            "Причина": reason
        })

        if idx % 5 == 0 or idx == total:
            progress_bar.progress(idx / total)
            temp_df = pd.DataFrame(results)
            valid_prices = temp_df["Стоимость (₽)"].dropna()
            profitable_cnt = (temp_df["Статус"] == "Выгодно").sum()
            unprofitable_cnt = (temp_df["Статус"] == "Невыгодно").sum()
            avg_p = int(valid_prices.mean()) if len(valid_prices) > 0 else 0

            with metrics_placeholder.container():
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Проверено городов", f"{idx} / {total}")
                m2.metric("Выгодных", profitable_cnt)
                m3.metric("Невыгодных", unprofitable_cnt)
                m4.metric("Средняя цена", f"{avg_p} ₽")

        time.sleep(0.12)

    st.session_state.results_df = pd.DataFrame(results)
    status_text.text("✅ Расчёт завершён!")
    
    # Показываем диагностику первого запроса
    if first_debug_response:
        with debug_placeholder.container():
            st.divider()
            st.subheader("🔍 Диагностика API СДЭК (первый запрос)")
            st.caption("Техническая информация — что вернул СДЭК для первого города:")
            st.code(first_debug_response, language=None)


# -----------------------------------------------------------------------------
# 5. ВЫВОД РЕЗУЛЬТАТОВ
# -----------------------------------------------------------------------------
if st.session_state.results_df is not None and not st.session_state.results_df.empty:
    res_df = st.session_state.results_df.copy()

    if res_df["Стоимость (₽)"].isna().all():
        first_reason = res_df["Причина"].dropna().astype(str)
        first_reason = first_reason[first_reason != ""].iloc[0] if len(first_reason[first_reason != ""]) > 0 else "неизвестно"
        st.error(
            f"❌ Ни по одному городу не удалось получить цену. Причина от СДЭК: **«{first_reason}»**.\n\n"
            "Попробуйте другой тариф из списка слева. Если ни один не работает — обратитесь к менеджеру СДЭК, "
            "чтобы подключили нужный тариф и интеграцию по API."
        )

    res_df["Статус"] = res_df["Стоимость (₽)"].apply(
        lambda x: "Тариф недоступен" if pd.isna(x) else ("Выгодно" if x <= max_price else "Невыгодно")
    )

    region_summary = []
    for reg, group in res_df.groupby("Регион"):
        valid = group.dropna(subset=["Стоимость (₽)"])
        total_c = len(group)
        prof_c = (group["Статус"] == "Выгодно").sum()
        pct = round((prof_c / total_c) * 100, 1) if total_c > 0 else 0
        min_p = round(valid["Стоимость (₽)"].min(), 0) if not valid.empty else None
        avg_p = round(valid["Стоимость (₽)"].mean(), 0) if not valid.empty else None
        max_p = round(valid["Стоимость (₽)"].max(), 0) if not valid.empty else None

        region_summary.append({
            "Регион": reg,
            "Всего городов с точками": total_c,
            "Выгодных городов": prof_c,
            "Доля выгодных (%)": pct,
            "Мин. цена (₽)": min_p,
            "Средняя цена (₽)": avg_p,
            "Макс. цена (₽)": max_p
        })

    df_regions = pd.DataFrame(region_summary).sort_values(
        by=["Доля выгодных (%)", "Средняя цена (₽)"], ascending=[False, True]
    )

    st.divider()
    st.subheader("2. Результаты анализа")

    excel_data = generate_excel(res_df, df_regions)
    st.download_button(
        label="📥 Скачать полный отчёт в Excel (.xlsx)",
        data=excel_data,
        file_name=f"cdek_ozon_analysis_{from_code}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    tab1, tab2 = st.tabs(["🗺️ Сводка по регионам (для Ozon)", "🏙️ Все населённые пункты"])

    with tab1:
        st.caption("Используйте эту таблицу для настройки шага «География» в Ozon realFBS: регионы с долей выгодных 100% можно включать целиком, а где доля ниже — исключать дорогие посёлки.")
        st.dataframe(df_regions, use_container_width=True, hide_index=True)

    with tab2:
        col_f1, col_f2 = st.columns([1, 2])
        with col_f1:
            status_filter = st.selectbox("Фильтр по статусу", ["Все", "Выгодно", "Невыгодно", "Тариф недоступен"])
        with col_f2:
            search_query = st.text_input("Поиск по региону или городу", placeholder="Например: Никольский или Ростовская")

        filtered_df = res_df.copy()
        if status_filter != "Все":
            filtered_df = filtered_df[filtered_df["Статус"] == status_filter]
        if search_query:
            mask = (
                filtered_df["Регион"].str.contains(search_query, case=False, na=False) |
                filtered_df["Населённый пункт"].str.contains(search_query, case=False, na=False)
            )
            filtered_df = filtered_df[mask]

        st.dataframe(filtered_df, use_container_width=True, hide_index=True)
