import io
import time
import pandas as pd
import requests
import streamlit as st
from openpyxl.styles import PatternFill
from math import radians, sin, cos, sqrt, atan2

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
# 2. ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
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


def haversine(lat1, lon1, lat2, lon2):
    """Расстояние между двумя точками в км по формуле гаверсинусов."""
    R = 6371
    dlat = radians(lat2 - lat1)
    dlon = radians(lon2 - lon1)
    a = sin(dlat/2)**2 + cos(radians(lat1)) * cos(radians(lat2)) * sin(dlon/2)**2
    c = 2 * atan2(sqrt(a), sqrt(1-a))
    return R * c


def calc_chargeable_weight(weight_g: int, length_cm: int, width_cm: int, height_cm: int) -> int:
    """Расчётный вес по правилам СДЭК: максимум из физического и объёмного.
    Объёмный (г) = Д × Ш × В / 5 (если размеры в см)."""
    volume_weight = (length_cm * width_cm * height_cm) / 5
    return max(weight_g, int(volume_weight))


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
                "latitude": loc.get("latitude"),
                "longitude": loc.get("longitude"),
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


def calculate_all_tariffs(token: str, from_code: int, to_code: int,
                          weight: int, length: int, width: int, height: int):
    """Возвращает словарь {tariff_code: (price, p_min, p_max)} для всех доступных тарифов."""
    url = "https://api.cdek.ru/v2/calculator/tarifflist"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json"
    }
    payload = {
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
            if resp.status_code == 401:
                return "TOKEN_EXPIRED"
            if resp.status_code == 429:
                time.sleep(1.5 * (attempt + 1))
                continue
            if resp.status_code in (400, 404):
                return {}
            resp.raise_for_status()

            data = resp.json()
            
            if isinstance(data, dict):
                tariff_list = data.get("tariff_codes") or data.get("tariffs") or []
            elif isinstance(data, list):
                tariff_list = data
            else:
                return {}
            
            result = {}
            for t in tariff_list:
                if isinstance(t, dict):
                    code = t.get("tariff_code") or t.get("code")
                    price = t.get("delivery_sum") or t.get("total_sum")
                    p_min = t.get("period_min")
                    p_max = t.get("period_max")
                    if code and price is not None:
                        result[code] = (price, p_min, p_max)
            
            return result
            
        except requests.RequestException:
            time.sleep(1)
    return {}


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

    weight = st.number_input("Вес посылки (граммы)", min_value=1, value=1500, step=100)
    col_l, col_w, col_h = st.columns(3)
    with col_l:
        length = st.number_input("Длина (см)", min_value=1, value=30)
    with col_w:
        width = st.number_input("Ширина (см)", min_value=1, value=20)
    with col_h:
        height = st.number_input("Высота (см)", min_value=1, value=10)

    # Автоматический расчёт расчётного веса
    chargeable_weight = calc_chargeable_weight(weight, length, width, height)
    volume_weight = int((length * width * height) / 5)
    st.caption(f"📊 Объёмный вес: **{volume_weight} г** | Расчётный вес: **{chargeable_weight} г**")

    st.divider()
    st.header("💰 Объявленная стоимость и налоги")
    declared_value = st.number_input("Объявленная стоимость (₽)", min_value=0, value=1000, step=100)
    declared_fee_pct = st.number_input("Процент сбора за ОЦ (%)", min_value=0.0, max_value=10.0, value=1.0, step=0.1, format="%.1f")
    vat_rate = st.number_input("НДС (%)", min_value=0.0, max_value=30.0, value=20.0, step=1.0, format="%.0f")

    declared_fee = round(declared_value * declared_fee_pct / 100, 2)
    st.caption(f"💵 Сбор за ОЦ: **{declared_fee} ₽** ({declared_value} × {declared_fee_pct}%)")

    st.divider()
    st.header("💰 Фильтр рентабельности")
    max_price = st.number_input("Макс. выгодная цена доставки (₽, итого с НДС и сбором)", min_value=50, value=800, step=50)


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
    ["Выбранные регионы (быстрый тест)", "Вся Россия (~3 500 городов)", "🔍 Поиск ближайших альтернатив"],
    horizontal=True
)

target_df = pd.DataFrame()
selected_city_code = None

if check_mode == "Выбранные регионы (быстрый тест)":
    selected_regions = st.multiselect(
        "Выберите один или несколько регионов:",
        options=all_regions,
        default=[r for r in ["Амурская область", "Приморский край", "Ростовская область"] if r in all_regions]
    )
    target_df = cities_df[cities_df["region"].isin(selected_regions)].copy()
elif check_mode == "Вся Россия (~3 500 городов)":
    target_df = cities_df.copy()
else:
    st.subheader("Поиск города для анализа")
    search_query = st.text_input("Введите название города или посёлка:", placeholder="Например: Благовещенск")
    top_n = st.number_input("Сколько ближайших альтернатив показать:", min_value=1, max_value=20, value=5, step=1)
    
    if search_query:
        mask = (
            cities_df["city"].str.contains(search_query, case=False, na=False) |
            cities_df["region"].str.contains(search_query, case=False, na=False)
        )
        search_results = cities_df[mask]
        
        if len(search_results) > 0:
            st.write(f"Найдено {len(search_results)} населённых пунктов:")
            st.dataframe(search_results[["region", "city", "pvz_count", "postamat_count"]].rename(
                columns={"region": "Регион", "city": "Населённый пункт", "pvz_count": "ПВЗ", "postamat_count": "Постаматы"}
            ), use_container_width=True, hide_index=True)
            
            selected_city_code = st.selectbox(
                "Выберите город:",
                options=search_results["city_code"].tolist(),
                format_func=lambda x: f"{cities_df[cities_df['city_code'] == x]['city'].values[0]} ({cities_df[cities_df['city_code'] == x]['region'].values[0]})"
            )
            
            sel_row = cities_df[cities_df["city_code"] == selected_city_code].iloc[0]
            sel_lat, sel_lon = sel_row["latitude"], sel_row["longitude"]
            
            if pd.notna(sel_lat) and pd.notna(sel_lon):
                cities_df = cities_df.copy()
                cities_df["distance_km"] = cities_df.apply(
                    lambda r: haversine(sel_lat, sel_lon, r["latitude"], r["longitude"]) 
                    if pd.notna(r["latitude"]) and pd.notna(r["longitude"]) else 99999,
                    axis=1
                )
                target_df = cities_df[cities_df["distance_km"] <= 500].copy()
                st.info(f"📍 Будут проверены города в радиусе **500 км** от выбранного ({len(target_df)} городов). Это займёт ~2-3 минуты.")
            else:
                st.warning("⚠️ У выбранного города нет координат. Будут проверены все города России.")
                target_df = cities_df.copy()
        else:
            st.warning("Ничего не найдено. Попробуйте другой запрос.")

if len(target_df) > 0:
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

        results = []
        total = len(target_df)

        for idx, row in enumerate(target_df.itertuples(), start=1):
            if st.session_state.stop_calc:
                st.warning("Расчёт остановлен пользователем. Показаны уже собранные данные.")
                break

            status_text.text(f"Обработано {idx} из {total}: {row.region}, {row.city}...")

            # Используем расчётный вес (как делает СДЭК)
            tariffs_data = calculate_all_tariffs(
                token, from_code, row.city_code, chargeable_weight, length, width, height
            )

            if tariffs_data == "TOKEN_EXPIRED":
                token = get_cdek_token(client_id, client_secret)
                tariffs_data = calculate_all_tariffs(
                    token, from_code, row.city_code, chargeable_weight, length, width, height
                )

            if isinstance(tariffs_data, dict) and len(tariffs_data) > 0:
                # Находим тариф с минимальной базовой ценой
                min_tariff = min(tariffs_data.keys(), key=lambda k: tariffs_data[k][0])
                base_price, p_min, p_max = tariffs_data[min_tariff]
                
                # Автоматический расчёт итоговой цены: база + сбор за ОЦ + НДС
                vat_amount = round(base_price * vat_rate / 100, 2)
                total_price = round(base_price + declared_fee + vat_amount, 2)
                
                status = "Выгодно" if total_price <= max_price else "Невыгодно"
                days_str = f"{p_min}-{p_max}" if p_min != p_max else f"{p_min}"
                
                # Все тарифы с итоговыми ценами
                tariffs_str = "; ".join([
                    f"{code}: {round(p + declared_fee + p * vat_rate / 100, 2)}₽" 
                    for code, (p, _, _) in sorted(tariffs_data.items())
                ])
                
                results.append({
                    "Регион": row.region,
                    "Населённый пункт": row.city,
                    "Код города СДЭК": row.city_code,
                    "ПВЗ (шт)": row.pvz_count,
                    "Постаматы (шт)": row.postamat_count,
                    "Базовая цена (₽)": base_price,
                    "Сбор за ОЦ (₽)": declared_fee,
                    "НДС (₽)": vat_amount,
                    "Итого (₽)": total_price,
                    "Тариф": min_tariff,
                    "Срок (дн)": days_str,
                    "Статус": status,
                    "Все тарифы (итого)": tariffs_str,
                    "Расстояние (км)": getattr(row, "distance_km", None)
                })
            else:
                results.append({
                    "Регион": row.region,
                    "Населённый пункт": row.city,
                    "Код города СДЭК": row.city_code,
                    "ПВЗ (шт)": row.pvz_count,
                    "Постаматы (шт)": row.postamat_count,
                    "Базовая цена (₽)": None,
                    "Сбор за ОЦ (₽)": None,
                    "НДС (₽)": None,
                    "Итого (₽)": None,
                    "Тариф": None,
                    "Срок (дн)": "-",
                    "Статус": "Тариф недоступен",
                    "Все тарифы (итого)": "Нет доступных тарифов",
                    "Расстояние (км)": getattr(row, "distance_km", None)
                })

            if idx % 5 == 0 or idx == total:
                progress_bar.progress(idx / total)
                temp_df = pd.DataFrame(results)
                valid_prices = temp_df["Итого (₽)"].dropna()
                profitable_cnt = (temp_df["Статус"] == "Выгодно").sum()
                unprofitable_cnt = (temp_df["Статус"] == "Невыгодно").sum()
                avg_p = int(valid_prices.mean()) if len(valid_prices) > 0 else 0

                with metrics_placeholder.container():
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("Проверено городов", f"{idx} / {total}")
                    m2.metric("Выгодных", profitable_cnt)
                    m3.metric("Невыгодных", unprofitable_cnt)
                    m4.metric("Средняя цена (итого)", f"{avg_p} ₽")

            time.sleep(0.12)

        st.session_state.results_df = pd.DataFrame(results)
        status_text.text("✅ Расчёт завершён!")

        # === БЛОК БЛИЖАЙШИХ АЛЬТЕРНАТИВ ===
        if check_mode == "🔍 Поиск ближайших альтернатив" and selected_city_code:
            st.divider()
            st.subheader("🔍 Ближайшие альтернативы (даже в других регионах)")
            
            res_df = st.session_state.results_df.copy()
            res_df_with_price = res_df[res_df["Итого (₽)"].notna()].copy()
            
            selected_row = res_df[res_df["Код города СДЭК"] == selected_city_code]
            selected_price = selected_row["Итого (₽)"].values[0] if len(selected_row) > 0 else None
            
            if selected_price is not None:
                st.info(f"💰 Доставка в выбранный город: **{selected_price} ₽** (итого с НДС и сбором за ОЦ)")
            
            alternatives = res_df_with_price[res_df_with_price["Код города СДЭК"] != selected_city_code].copy()
            
            if "Расстояние (км)" in alternatives.columns:
                alternatives = alternatives.sort_values("Расстояние (км)")
            else:
                alternatives = alternatives.sort_values("Итого (₽)")
            
            top_alternatives = alternatives.head(top_n)
            
            if len(top_alternatives) > 0:
                st.write(f"**Топ-{top_n} ближайших городов с ПВЗ:**")
                
                for idx, row in top_alternatives.iterrows():
                    distance = row.get("Расстояние (км)")
                    price = row["Итого (₽)"]
                    
                    diff_text = ""
                    if selected_price is not None:
                        diff = price - selected_price
                        if diff < 0:
                            diff_text = f" 🟢 **дешевле на {abs(int(diff))} ₽**"
                        elif diff > 0:
                            diff_text = f" 🔴 дороже на {int(diff)} ₽"
                        else:
                            diff_text = " ⚪ та же цена"
                    
                    distance_str = f"**{int(distance)} км**" if distance and distance < 99999 else "—"
                    
                    st.markdown(f"""
                    **📍 {row['Населённый пункт']}** ({row['Регион']})
                    - Расстояние: {distance_str}
                    - Цена: **{int(price)} ₽** (тариф {row['Тариф']}){diff_text}
                    - Срок: {row['Срок (дн)']} дн. | ПВЗ: {row['ПВЗ (шт)']} | Постаматы: {row['Постаматы (шт)']}
                    """)
                
                st.info("💡 Если доставка в ваш город дорогая — предложите клиенту забрать посылку в одном из этих городов. Часто соседний город в другом регионе оказывается ближе и дешевле!")
            else:
                st.warning("Не удалось найти альтернативы с доступными тарифами.")

# -----------------------------------------------------------------------------
# 5. ВЫВОД РЕЗУЛЬТАТОВ
# -----------------------------------------------------------------------------
if st.session_state.results_df is not None and not st.session_state.results_df.empty:
    res_df = st.session_state.results_df.copy()

    st.divider()
    st.subheader("2. Результаты анализа")

    excel_data = generate_excel(res_df, pd.DataFrame())
    st.download_button(
        label="📥 Скачать полный отчёт в Excel (.xlsx)",
        data=excel_data,
        file_name=f"cdek_ozon_analysis_{from_code}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    tab1, tab2 = st.tabs(["🗺️ Сводка по регионам", "🏙️ Все населённые пункты"])

    with tab1:
        region_summary = []
        for reg, group in res_df.groupby("Регион"):
            valid = group.dropna(subset=["Итого (₽)"])
            total_c = len(group)
            prof_c = (group["Статус"] == "Выгодно").sum()
            pct = round((prof_c / total_c) * 100, 1) if total_c > 0 else 0
            min_p = round(valid["Итого (₽)"].min(), 0) if not valid.empty else None
            avg_p = round(valid["Итого (₽)"].mean(), 0) if not valid.empty else None
            max_p = round(valid["Итого (₽)"].max(), 0) if not valid.empty else None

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
        
        st.caption("Используйте эту таблицу для настройки шага «География» в Ozon realFBS.")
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
