import hashlib
import io
import json
import os
import random
from datetime import date, datetime, timedelta
import xml.etree.ElementTree as ET

import pandas as pd
import psycopg2
from psycopg2.extras import RealDictCursor, execute_values
import requests
import streamlit as st

# ==============================================================================
# КОНФІГУРАЦІЯ ТА ПІДКЛЮЧЕННЯ ДО ХМАРНОЇ БАЗИ SUPABASE (POSTGRESQL)
# ==============================================================================

st.set_page_config(page_title="Opt-Drop -> Хорошоп Cloud", layout="wide")


def get_db_url() -> str:
    if "DATABASE_URL" in st.secrets:
        return st.secrets["DATABASE_URL"]
    return os.environ.get("DATABASE_URL", "")


def get_admin_creds():
    admin_user = st.secrets.get("ADMIN_USER", "admin") if hasattr(st, "secrets") else "admin"
    admin_pass = st.secrets.get("ADMIN_PASS", "admin12345") if hasattr(st, "secrets") else "admin12345"
    return admin_user, admin_pass


def hash_password(raw_pass: str) -> str:
    return hashlib.sha256(raw_pass.strip().encode("utf-8")).hexdigest()


def get_conn():
    db_url = get_db_url()
    if not db_url:
        st.error("Не знайдено DATABASE_URL у налаштуваннях Secrets!")
        st.stop()
    return psycopg2.connect(db_url, sslmode="require")


@st.cache_resource
def init_cloud_db():
    conn = get_conn()
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS clients (
            username TEXT PRIMARY KEY,
            password_hash TEXT NOT NULL,
            store_name TEXT NOT NULL,
            prefix TEXT DEFAULT '',
            xml_url TEXT DEFAULT 'https://opt-drop.com/storage/xml/opt-drop-0.xml',
            selected_groups TEXT DEFAULT '',
            settings_json TEXT DEFAULT '{}',
            valid_until DATE NOT NULL,
            is_active BOOLEAN DEFAULT TRUE,
            created_at TIMESTAMP DEFAULT NOW()
        )
    """)
    cur.execute("""
        ALTER TABLE clients ADD COLUMN IF NOT EXISTS settings_json TEXT DEFAULT '{}'
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS sku_category_map (
            raw_sku TEXT PRIMARY KEY,
            site_category TEXT NOT NULL,
            supplier_group TEXT DEFAULT ''
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS group_fallback_map (
            supplier_group TEXT PRIMARY KEY,
            site_category TEXT NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS category_translations (
            cat_ua TEXT PRIMARY KEY,
            cat_ru TEXT NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS synced_products (
            username TEXT NOT NULL,
            raw_sku TEXT NOT NULL,
            full_sku TEXT,
            site_category TEXT,
            brand TEXT,
            first_synced_at TIMESTAMP DEFAULT NOW(),
            last_status TEXT,
            PRIMARY KEY (username, raw_sku)
        )
    """)
    cur.execute("SELECT COUNT(*) FROM clients")
    if cur.fetchone()[0] == 0:
        cur.execute(
            """
            INSERT INTO clients (username, password_hash, store_name, prefix, valid_until, is_active)
            VALUES (%s, %s, %s, %s, %s, %s)
            """,
            ("maxytrends", hash_password("maxy2026"), "MaxyTrends", "MT-", date(2030, 12, 31), True)
        )
    conn.commit()
    cur.close()
    conn.close()
    return True


init_cloud_db()


def sanitize_category_path(cat_path: str) -> str:
    """Нормалізує шлях категорії для внутрішнього зберігання та зіставлення."""
    if not cat_path:
        return ""
    cleaned = str(cat_path).replace("/", " > ").replace("\\", " > ")
    cleaned = cleaned.replace("—", "-").replace("–", "-")
    parts = [p.strip() for p in cleaned.split(">") if p.strip()]
    return " > ".join(parts)


def format_horoshop_category(cat_path: str) -> str:
    """Форматує шлях категорії для імпорту в Хорошоп: роздільник '/' без пробілів."""
    if not cat_path:
        return ""
    cleaned = str(cat_path).replace("\\", "/").replace(">", "/")
    cleaned = cleaned.replace("—", "-").replace("–", "-")
    parts = [p.strip() for p in cleaned.split("/") if p.strip()]
    return "/".join(parts)


def extract_two_levels(horoshop_path: str):
    """Повертає (Головна категорія 1-го рівня, Шлях до 2-го рівня включно)."""
    if not horoshop_path:
        return "", ""
    parts = [p.strip() for p in horoshop_path.split("/") if p.strip()]
    if not parts:
        return "", ""
    l1 = parts[0]
    l2 = f"{parts[0]}/{parts[1]}" if len(parts) >= 2 else parts[0]
    return l1, l2


def load_client_settings(raw_json: str) -> dict:
    defaults = {
        "selected_l2_paths": [],
        "include_unmapped": False,
        "hide_new_on_site": True,
        "only_in_stock": True,
        "min_qty": 2,
        "min_price_enabled": False,
        "min_price_val": 800,
        "t1_on": True, "t1_pct": 45,
        "t2_on": True, "t2_pct": 35,
        "t3_on": True, "t3_pct": 30,
        "t4_on": True, "t4_pct": 25,
        "t5_on": True, "t5_pct": 20,
        "old_price_min": 15,
        "old_price_max": 20,
        "promo_days_options": [4, 5]
    }
    if not raw_json:
        return defaults
    try:
        saved = json.loads(raw_json)
        if isinstance(saved, dict):
            defaults.update(saved)
    except Exception:
        pass
    return defaults


def toggle_all_subcategories(master_key: str, child_keys: list):
    """Синхронізує стан усіх підгруп 2-го рівня при кліку на головну галочку."""
    new_state = bool(st.session_state.get(master_key, False))
    for ck in child_keys:
        st.session_state[ck] = new_state


# ==============================================================================
# ЗАВАНТАЖЕННЯ ДОВІДНИКА КАТЕГОРІЙ ТА ПЕРЕКЛАДІВ (category_map.xlsx) У ХМАРУ
# ==============================================================================

def import_category_map_to_cloud(excel_source):
    xls = pd.ExcelFile(excel_source)
    sheet_name = "Вход" if "Вход" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(xls, sheet_name=sheet_name, dtype=str).fillna("")

    cols = list(df.columns)
    if len(cols) < 4:
        raise ValueError("У файлі має бути мінімум 4 колонки (Артикул, Назва, Група постачальника, Категорія сайту UA).")

    sku_col, group_col, site_cat_col = cols[0], cols[2], cols[3]
    sku_dict = {}
    group_counter = {}

    for _, row in df.iterrows():
        raw_sku = str(row[sku_col]).strip()
        sup_group = str(row[group_col]).strip()
        site_cat = sanitize_category_path(row[site_cat_col])

        if raw_sku and site_cat:
            sku_dict[raw_sku] = (raw_sku, site_cat, sup_group)
            if sup_group:
                group_counter.setdefault(sup_group, {})
                group_counter[sup_group][site_cat] = group_counter[sup_group].get(site_cat, 0) + 1

    sku_rows = list(sku_dict.values())
    fallback_rows = []
    for g_name, cats_dict in group_counter.items():
        best_cat = max(cats_dict.items(), key=lambda x: x[1])[0]
        fallback_rows.append((g_name, best_cat))

    trans_dict = {}
    if "Переводы" in xls.sheet_names:
        df_tr = pd.read_excel(xls, sheet_name="Переводы", dtype=str).fillna("")
        if len(df_tr.columns) >= 2:
            ua_col, ru_col = df_tr.columns[0], df_tr.columns[1]
            for _, r in df_tr.iterrows():
                c_ua = sanitize_category_path(r[ua_col])
                c_ru = sanitize_category_path(r[ru_col])
                if c_ua and c_ru:
                    trans_dict[c_ua] = (c_ua, c_ru)

    trans_rows = list(trans_dict.values())

    conn = get_conn()
    cur = conn.cursor()
    if sku_rows:
        execute_values(
            cur,
            """
            INSERT INTO sku_category_map (raw_sku, site_category, supplier_group)
            VALUES %s
            ON CONFLICT (raw_sku) DO UPDATE SET
                site_category = EXCLUDED.site_category,
                supplier_group = EXCLUDED.supplier_group
            """,
            sku_rows,
            page_size=2000
        )
    if fallback_rows:
        execute_values(
            cur,
            """
            INSERT INTO group_fallback_map (supplier_group, site_category)
            VALUES %s
            ON CONFLICT (supplier_group) DO UPDATE SET
                site_category = EXCLUDED.site_category
            """,
            fallback_rows,
            page_size=500
        )
    if trans_rows:
        execute_values(
            cur,
            """
            INSERT INTO category_translations (cat_ua, cat_ru)
            VALUES %s
            ON CONFLICT (cat_ua) DO UPDATE SET
                cat_ru = EXCLUDED.cat_ru
            """,
            trans_rows,
            page_size=1000
        )
    conn.commit()
    cur.close()
    conn.close()
    return len(sku_rows), len(fallback_rows), len(trans_rows)


# ==============================================================================
# ПАРСЕР ДЖЕРЕЛ ПОСТАЧАЛЬНИКА (XML ПО ПОСИЛАННЮ АБО EXCEL ВРУЧНУ)
# ==============================================================================

def parse_optdrop_xml(xml_url: str) -> pd.DataFrame:
    resp = requests.get(xml_url, timeout=60)
    resp.raise_for_status()
    root = ET.fromstring(resp.content)

    categories_dict = {}
    for cat in root.findall(".//categories/category"):
        cid = (cat.attrib.get("id") or "").strip()
        cname = (cat.text or "").strip()
        if cid:
            categories_dict[cid] = cname

    items = []
    for offer in root.findall(".//offers/offer"):
        raw_sku = (offer.findtext("vendorCode") or offer.attrib.get("id") or "").strip()
        if not raw_sku:
            continue

        available_attr = offer.attrib.get("available", "true").lower()
        qty_text = (offer.findtext("stock_quantity") or offer.findtext("quantity_in_stock") or "").strip()
        try:
            qty = int(float(qty_text)) if qty_text else (10 if available_attr == "true" else 0)
        except ValueError:
            qty = 10 if available_attr == "true" else 0

        in_stock = (available_attr == "true") and (qty > 0)

        name_ua = (offer.findtext("name_ua") or offer.findtext("name") or "").strip()
        name_ru = (offer.findtext("name") or name_ua).strip()
        desc_ua = (offer.findtext("description_ua") or offer.findtext("description") or "").strip()
        desc_ru = (offer.findtext("description") or desc_ua).strip()

        price_str = (offer.findtext("price") or "0").replace(",", ".").strip()
        try:
            price = float(price_str)
        except ValueError:
            price = 0.0

        brand = (offer.findtext("vendor") or "").strip()
        cat_id = (offer.findtext("categoryId") or "").strip()
        sup_group = categories_dict.get(cat_id, f"ID_{cat_id}")

        pics = [p.text.strip() for p in offer.findall("picture") if p.text and p.text.strip()]
        photos_joined = ";".join(pics)

        chars = {}
        for param in offer.findall("param"):
            p_name = (param.attrib.get("name") or "").strip()
            p_unit = (param.attrib.get("unit") or "").strip()
            p_val = (param.text or "").strip()
            if p_name and p_val:
                full_val = f"{p_val} {p_unit}".strip() if p_unit else p_val
                chars[p_name] = full_val

        items.append({
            "raw_sku": raw_sku,
            "name_ua": name_ua,
            "name_ru": name_ru,
            "desc_ua": desc_ua,
            "desc_ru": desc_ru,
            "price": price,
            "qty": qty,
            "in_stock": in_stock,
            "brand": brand,
            "supplier_group": sup_group,
            "photos": photos_joined,
            "chars": chars
        })

    return pd.DataFrame(items)


def parse_optdrop_excel(excel_file) -> pd.DataFrame:
    df = pd.read_excel(excel_file, dtype=str).fillna("")
    grouped = {}

    for _, row in df.iterrows():
        raw_sku = str(row.get("Код_товару") or row.get("Ідентифікатор_товару") or "").strip()
        if not raw_sku:
            continue

        if raw_sku not in grouped:
            avail_sign = str(row.get("Наявність", "")).strip()
            qty_raw = str(row.get("Кількість", "0")).replace(",", ".").strip()
            try:
                qty = int(float(qty_raw)) if qty_raw else 0
            except ValueError:
                qty = 0

            in_stock = (avail_sign == "+") or (qty > 0 and avail_sign != "-")

            price_raw = str(row.get("Ціна", "0")).replace(",", ".").strip()
            try:
                price = float(price_raw)
            except ValueError:
                price = 0.0

            pics_raw = str(row.get("Посилання_зображення", "")).strip()
            pics_list = [p.strip() for p in pics_raw.split(",") if p.strip()]
            grp_name = str(row.get("Ідентифікатор_групи") or row.get("Назва_групи") or "").strip()

            grouped[raw_sku] = {
                "raw_sku": raw_sku,
                "name_ua": str(row.get("Назва_позиції_укр") or row.get("Назва_позиції") or "").strip(),
                "name_ru": str(row.get("Назва_позиції") or row.get("Назва_позиції_укр") or "").strip(),
                "desc_ua": str(row.get("Опис_укр") or row.get("Опис") or "").strip(),
                "desc_ru": str(row.get("Опис") or row.get("Опис_укр") or "").strip(),
                "price": price,
                "qty": qty,
                "in_stock": in_stock,
                "brand": str(row.get("Виробник", "")).strip(),
                "supplier_group": grp_name,
                "photos": ";".join(pics_list),
                "chars": {}
            }

        c_name = str(row.get("Назва_Характеристики", "")).strip()
        c_unit = str(row.get("Одиниця_виміру_Характеристики", "")).strip()
        c_val = str(row.get("Значення_Характеристики", "")).strip()
        if c_name and c_val:
            full_val = f"{c_val} {c_unit}".strip() if c_unit else c_val
            grouped[raw_sku]["chars"][c_name] = full_val

    return pd.DataFrame(list(grouped.values()))


# ==============================================================================
# ЦІНОУТВОРЕННЯ ТА ОЧИЩЕНИЙ ШАБЛОН КОЛОНОК ХОРОШОПА
# ==============================================================================

def calculate_final_price(base_price: float, tiers: list, round_to_int: bool) -> int:
    markup_pct = 0.0
    for t in tiers:
        if t["enabled"] and t["min"] <= base_price <= t["max"]:
            markup_pct = t["pct"]
            break
    final_p = base_price * (1.0 + markup_pct / 100.0)
    return int(round(final_p)) if round_to_int else round(final_p, 2)


HOROSHOP_BASE_COLUMNS = [
    "Артикул", "Родительский артикул", "Артикул для отображения на сайте",
    "Название модификации (UA)", "Название модификации (RU)",
    "Название (UA)", "Название (RU)", "Бренд", "Раздел",
    "Цена", "Старая цена", "Валюта", "Отображать", "Наличие",
    "Дополнительные разделы", "Фото", "Галерея", "Обзор 360",
    "HTML title (UA)", "HTML title (RU)",
    "META keywords (UA)", "META keywords (RU)",
    "META description (UA)", "META description (RU)",
    "h1 заголовок (UA)", "h1 заголовок (RU)",
    "Поставщик", "Иконки", "Единицы измерения",
    "Скидка %", "Популярность", "Количество",
    "Описание товара (UA)", "Описание товара (RU)",
    "Короткое описание (UA)", "Короткое описание (RU)",
    "Цвет", "Тип гарантии", "Гарантийный срок, мес.",
    "Дата и время окончания акции", "Текст акции (UA)", "Текст акции (RU)",
    "Описание для маркетплейсов (UA)", "Описание для маркетплейсов (RU)",
    "Выгружать на маркетплейсы", "Состояние товара",
    "Код производителя товара (MPN)"
]


def build_horoshop_row(item, full_sku, horoshop_cat, retail_price, old_price, avail_str, promo_end_str, display_flag, all_char_columns):
    row_dict = {col: "" for col in HOROSHOP_BASE_COLUMNS}
    row_dict["Артикул"] = full_sku
    row_dict["Родительский артикул"] = full_sku
    row_dict["Артикул для отображения на сайте"] = full_sku
    row_dict["Название (UA)"] = item["name_ua"]
    row_dict["Название (RU)"] = item["name_ru"]
    row_dict["Бренд"] = item["brand"]
    row_dict["Раздел"] = horoshop_cat
    row_dict["Цена"] = retail_price
    row_dict["Старая цена"] = old_price
    row_dict["Валюта"] = "UAH"
    row_dict["Отображать"] = display_flag
    row_dict["Наличие"] = avail_str
    row_dict["Фото"] = item["photos"]
    row_dict["Описание товара (UA)"] = item["desc_ua"]
    row_dict["Описание товара (RU)"] = item["desc_ru"]
    row_dict["Дата и время окончания акции"] = promo_end_str
    row_dict["Выгружать на маркетплейсы"] = "Google Feed for Merchant Center; Facebook Feed"
    row_dict["Состояние товара"] = "Новий"

    for ch_name, ch_val in item["chars"].items():
        all_char_columns.add(ch_name)
        row_dict[ch_name] = ch_val

    return row_dict


# ==============================================================================
# ДОВІДКА ТА ІНСТРУКЦІЯ КОРИСТУВАЧА
# ==============================================================================

def render_user_guide():
    with st.expander("📖 Інструкція та довідка: як працює система і що робити з файлами"):
        st.markdown("""
### Навіщо потрібна ця програма?
Сервіс автоматизує щоденне завантаження та оновлення товарів дропшипінг-постачальника **Opt-Drop** для інтернет-магазинів на платформі **Хорошоп**. Програма сама додає префікс до артикулів, розкладає товари по вашій структурі категорій вітрини (`Розділ/Підрозділ`), рахує роздрібну ціну за ступінчастою націнкою, генерує акційну стару ціну з таймером та відокремлює нові позиції від оновлення залишків.

---

### Як користуватися сервісом (покроково)
1. **Перевірте префікс зліва:** у бічній панелі вказано префікс вашого магазину (наприклад, `MT-`), який автоматично додається до кожного артикулу постачальника, щоб уникнути дублів на сайті.
2. **Крок 1 (Завантаження прайсу):** натисніть **«Завантажити та розібрати XML постачальника»** для отримання актуальних цін і залишків онлайн (або завантажте Excel-файл постачальника вручну).
3. **Крок 2 (Вибір категорій вітрини до 2-го рівня та фільтри):** поставте галочку **«Всі»** біля головної категорії, щоб миттєво вибрати всі її підрозділи, або розкрийте головний розділ для точкового вибору підкатегорій 2-го рівня.
4. **Крок 3 (Націнка та акції):** налаштуйте відсоток націнки для кожного цінового діапазону, діапазон накрутки для закресленої «Старої ціни» та кількість днів до завершення акції.
5. **Крок 4 (Збереження налаштувань та формування файлів):** натисніть **«💾 Зберегти мої налаштування»**, щоб усі обрані категорії, фільтри та націнки закріпилися за вашим акаунтом на майбутнє, а потім натисніть **«🚀 Сформувати файли вивантаження для Хорошопа»**.

---

### Що означає кожен сформований файл?
* **📥 1. Імпорт нових товарів (Хорошоп):** повністю готові картки нових товарів із розподіленими категоріями через `/`, фотографіями, характеристиками та цінами.
* **📥 2. Оновлення цін та наявності:** легкий файл тільки для тих товарів, які вже були вивантажені у ваш магазин раніше. Він оновлює виключно ціни, статус наявності та дату акції, **не затираючи ваші унікальні тексти, фото та SEO-налаштування** в Хорошопі.
* **📥 3. Довідник категорій та брендів:** список нових розділів (одразу на двох мовах — UA та RU у форматі `Розділ/Підрозділ`) і нових виробників, яких ще не було у вашому магазині.
* **📥 4. Нові товари без точної категорії (формат Хорошопа):** свіжі новинки постачальника, яких ще немає в базі точних артикулів (якщо ви поставили галочку в блоці нерозмічених товарів).
        """)


# ==============================================================================
# ЕКРАН АВТОРИЗАЦІЇ ТА ПЕРЕВІРКА ПІДПИСКИ
# ==============================================================================

def check_login():
    if st.session_state.get("authenticated"):
        return True

    st.title("🔐 Вхід у систему Opt-Drop -> Хорошоп")
    st.caption("Введіть ваш логін та пароль для доступу до кабінету синхронізації.")

    with st.form("login_form"):
        u_input = st.text_input("Логін")
        p_input = st.text_input("Пароль", type="password")
        submitted = st.form_submit_button("Увійти", type="primary")

    if submitted:
        admin_u, admin_p = get_admin_creds()
        if u_input.strip() == admin_u and p_input.strip() == admin_p:
            st.session_state["authenticated"] = True
            st.session_state["is_admin"] = True
            st.session_state["username"] = admin_u
            st.rerun()

        conn = get_conn()
        cur = conn.cursor(cursor_factory=RealDictCursor)
        cur.execute("SELECT * FROM clients WHERE username = %s", (u_input.strip().lower(),))
        user_rec = cur.fetchone()
        cur.close()
        conn.close()

        if not user_rec or user_rec["password_hash"] != hash_password(p_input):
            st.error("Невірний логін або пароль.")
            return False

        if not user_rec["is_active"]:
            st.error("Ваш доступ призупинено адміністратором. Зверніться до підтримки.")
            return False

        if user_rec["valid_until"] < date.today():
            st.error(f"Термін дії вашої підписки закінчився ({user_rec['valid_until']}). Продовжіть підписку для відновлення роботи.")
            return False

        st.session_state["authenticated"] = True
        st.session_state["is_admin"] = False
        st.session_state["username"] = user_rec["username"]
        st.rerun()

    return False


if not check_login():
    st.stop()


# ==============================================================================
# АДМІН-ПАНЕЛЬ УПРАВЛІННЯ КЛІЄНТАМИ ТА ДОВІДНИКОМ КАТЕГОРІЙ
# ==============================================================================

def render_admin_panel():
    st.header("👑 Адмін-панель управління сервісом")

    conn = get_conn()
    cur = conn.cursor(cursor_factory=RealDictCursor)
    cur.execute("SELECT username, store_name, prefix, valid_until, is_active FROM clients ORDER BY created_at DESC")
    clients_list = cur.fetchall()

    cur.execute("SELECT COUNT(*) as cnt FROM sku_category_map")
    sku_cnt = cur.fetchone()["cnt"]
    cur.execute("SELECT COUNT(*) as cnt FROM group_fallback_map")
    grp_cnt = cur.fetchone()["cnt"]
    cur.execute("SELECT COUNT(*) as cnt FROM category_translations")
    tr_cnt = cur.fetchone()["cnt"]
    cur.close()
    conn.close()

    st.subheader("1. Загальна хмарна база категорій (UA + RU)")
    st.info(
        f"Зараз у хмарній базі: **{sku_cnt}** точних артикулів, "
        f"**{grp_cnt}** груп постачальника та **{tr_cnt}** перекладів категорій (UA -> RU)."
    )

    col_cat1, col_cat2 = st.columns(2)
    with col_cat1:
        if os.path.exists("category_map.xlsx"):
            if st.button("📥 Завантажити category_map.xlsx з репозиторію у хмару"):
                with st.spinner("Завантажуємо базу та переклади у Supabase..."):
                    s_c, g_c, t_c = import_category_map_to_cloud("category_map.xlsx")
                    st.success(f"Готово! Завантажено {s_c} артикулів, {g_c} груп та {t_c} перекладів (UA -> RU).")
                    st.rerun()
    with col_cat2:
        up_map = st.file_uploader("Оновити базу з нового файлу category_map.xlsx", type=["xlsx"])
        if up_map is not None:
            if st.button("🚀 Оновити базу категорій для всіх клієнтів"):
                with st.spinner("Оновлюємо хмарну базу..."):
                    s_c, g_c, t_c = import_category_map_to_cloud(up_map)
                    st.success(f"Базу успішно оновлено: {s_c} артикулів та {t_c} перекладів (UA -> RU)!")
                    st.rerun()

    st.divider()
    st.subheader("2. Додати нового клієнта")
    with st.form("add_client_form"):
        c1, c2, c3, c4, c5 = st.columns(5)
        new_u = c1.text_input("Логін клієнта (латиницею)")
        new_p = c2.text_input("Пароль")
        new_store = c3.text_input("Назва магазину")
        new_pref = c4.text_input("Префікс (напр. TG-)")
        new_valid = c5.date_input("Оплачено до", value=date.today() + timedelta(days=30))
        if st.form_submit_button("➕ Створити доступ клієнту", type="primary"):
            if new_u.strip() and new_p.strip() and new_store.strip():
                conn = get_conn()
                cur = conn.cursor()
                cur.execute(
                    """
                    INSERT INTO clients (username, password_hash, store_name, prefix, valid_until, is_active)
                    VALUES (%s, %s, %s, %s, %s, TRUE)
                    ON CONFLICT (username) DO UPDATE SET
                        password_hash = EXCLUDED.password_hash,
                        store_name = EXCLUDED.store_name,
                        prefix = EXCLUDED.prefix,
                        valid_until = EXCLUDED.valid_until,
                        is_active = TRUE
                    """,
                    (new_u.strip().lower(), hash_password(new_p), new_store.strip(), new_pref.strip(), new_valid)
                )
                conn.commit()
                cur.close()
                conn.close()
                st.success(f"Клієнта {new_u} створено! Доступ активний до {new_valid}.")
                st.rerun()
            else:
                st.warning("Заповніть логін, пароль та назву магазину.")

    st.subheader("3. Список клієнтів та управління підписками")
    if clients_list:
        df_cl = pd.DataFrame(clients_list)
        st.dataframe(df_cl, use_container_width=True, hide_index=True)

        m_col1, m_col2, m_col3, m_col4 = st.columns(4)
        target_user = m_col1.selectbox("Оберіть клієнта для дії", [r["username"] for r in clients_list])
        if m_col2.button("📅 Продовжити на +30 днів"):
            conn = get_conn()
            cur = conn.cursor()
            cur.execute(
                "UPDATE clients SET valid_until = GREATEST(valid_until, CURRENT_DATE) + INTERVAL '30 days', is_active = TRUE WHERE username = %s",
                (target_user,)
            )
            conn.commit()
            cur.close()
            conn.close()
            st.success(f"Підписку для {target_user} продовжено на 30 днів!")
            st.rerun()

        if m_col3.button("⛔ Заблокувати доступ"):
            conn = get_conn()
            cur = conn.cursor()
            cur.execute("UPDATE clients SET is_active = FALSE WHERE username = %s", (target_user,))
            conn.commit()
            cur.close()
            conn.close()
            st.warning(f"Доступ для {target_user} заблоковано.")
            st.rerun()

        if m_col4.button("✅ Розблокувати доступ"):
            conn = get_conn()
            cur = conn.cursor()
            cur.execute("UPDATE clients SET is_active = TRUE WHERE username = %s", (target_user,))
            conn.commit()
            cur.close()
            conn.close()
            st.success(f"Доступ для {target_user} відновлено.")
            st.rerun()


# ==============================================================================
# ШВИДКИЙ ФРАГМЕНТ ВИБОРУ КАТЕГОРІЙ ТА ФІЛЬТРІВ (БЕЗ ПЕРЕЗАВАНТАЖЕННЯ СТОРІНКИ)
# ==============================================================================

@st.fragment
def render_category_selector_fragment(df_sup: pd.DataFrame, saved_cfg: dict):
    st.subheader("Крок 2. Вибір категорій вітрини (до 2-го рівня) та фільтри")
    st.caption("Поставте галочку «Всі» зліва біля головної категорії, щоб миттєво обрати весь розділ, або розкрийте список для вибору окремих підкатегорій.")

    saved_l2_set = set(saved_cfg.get("selected_l2_paths", []))
    saved_unmapped = bool(saved_cfg.get("include_unmapped", False))

    mapped_df = df_sup[df_sup["is_mapped"]]
    unmapped_df = df_sup[~df_sup["is_mapped"]]

    l1_stats = (
        mapped_df.groupby("cat_l1")
        .agg(
            total_cnt=("raw_sku", "nunique"),
            stock_cnt=("raw_sku", lambda s: mapped_df.loc[s.index][mapped_df.loc[s.index, "in_stock"]]["raw_sku"].nunique())
        )
        .reset_index()
        .sort_values("stock_cnt", ascending=False)
    )

    chosen_l2_paths = []

    # Єдине компактне вікно з прокруткою для всіх категорій
    with st.container(height=420, border=True):
        for _, l1_row in l1_stats.iterrows():
            l1_name = l1_row["cat_l1"]
            l1_tot = int(l1_row["total_cnt"])
            l1_stk = int(l1_row["stock_cnt"])

            sub_df = mapped_df[mapped_df["cat_l1"] == l1_name]
            l2_stats = (
                sub_df.groupby("cat_l2")
                .agg(
                    total_cnt=("raw_sku", "nunique"),
                    stock_cnt=("raw_sku", lambda s: sub_df.loc[s.index][sub_df.loc[s.index, "in_stock"]]["raw_sku"].nunique())
                )
                .reset_index()
                .sort_values("stock_cnt", ascending=False)
            )

            l2_rows_list = list(l2_stats.itertuples())
            child_keys = [f"cb_l2_{r.cat_l2}" for r in l2_rows_list]
            master_key = f"cb_l1_all_{l1_name}"

            for r in l2_rows_list:
                ck = f"cb_l2_{r.cat_l2}"
                if ck not in st.session_state:
                    st.session_state[ck] = (r.cat_l2 in saved_l2_set)

            checked_count = sum(1 for ck in child_keys if st.session_state.get(ck, False))
            all_selected_now = (len(child_keys) > 0 and checked_count == len(child_keys))
            st.session_state[master_key] = all_selected_now

            badge = f" — обрано: {checked_count} з {len(child_keys)}" if checked_count > 0 else ""

            row_col_cb, row_col_exp = st.columns([0.10, 0.90])
            with row_col_cb:
                st.checkbox(
                    "Всі",
                    key=master_key,
                    on_change=toggle_all_subcategories,
                    args=(master_key, child_keys),
                    help=f"Обрати або зняти всі підгрупи розділу «{l1_name}»"
                )
            with row_col_exp:
                with st.expander(f"📁 {l1_name} (всього: {l1_tot} | в наявності: {l1_stk}){badge}", expanded=False):
                    cols_l2 = st.columns(2)
                    for idx_l2, l2_row in enumerate(l2_rows_list):
                        l2_full = l2_row.cat_l2
                        ck = f"cb_l2_{l2_full}"
                        l2_short = l2_full.split("/", 1)[1] if "/" in l2_full else f"{l2_full} (основний розділ)"
                        cb_label = f"{l2_short} (всього: {int(l2_row.total_cnt)} | в наявн.: {int(l2_row.stock_cnt)})"
                        is_checked = cols_l2[idx_l2 % 2].checkbox(
                            cb_label,
                            key=ck
                        )
                        if is_checked:
                            chosen_l2_paths.append(l2_full)

        # Окремий блок для нових нерозмічених товарів у кінці вікна
        unmapped_tot = int(unmapped_df["raw_sku"].nunique())
        unmapped_stk = int(unmapped_df[unmapped_df["in_stock"]]["raw_sku"].nunique()) if unmapped_tot > 0 else 0
        include_unmapped = False
        if unmapped_tot > 0:
            if "cb_include_unmapped" not in st.session_state:
                st.session_state["cb_include_unmapped"] = saved_unmapped
            u_col_cb, u_col_exp = st.columns([0.10, 0.90])
            with u_col_cb:
                include_unmapped = st.checkbox(
                    "Всі",
                    key="cb_include_unmapped",
                    help="Додати всі нові нерозмічені товари у файл №4"
                )
            with u_col_exp:
                with st.expander(f"⚠️ Нові товари без категорії в базі (всього: {unmapped_tot} | в наявності: {unmapped_stk})", expanded=False):
                    st.write(f"Нові позиції постачальника ({unmapped_tot} шт. / в наявності: {unmapped_stk}), яких ще немає в довіднику точних артикулів. При активації галочки «Всі» вони вивантажаться у файл №4.")

    st.write("")
    col_f1, col_f2, col_f3 = st.columns(3)
    with col_f1:
        hide_new_on_site = st.checkbox(
            "🙈 Для нових товарів ставити Отображать = Нет",
            value=bool(saved_cfg["hide_new_on_site"]),
            key="frag_hide_new"
        )
    with col_f2:
        only_in_stock = st.checkbox(
            "✅ Брати тільки товари в наявності",
            value=bool(saved_cfg["only_in_stock"]),
            key="frag_only_stock"
        )
    with col_f3:
        min_qty = st.number_input(
            "Мінімальний залишок у постачальника (шт.)",
            min_value=1, max_value=100, value=int(saved_cfg["min_qty"]),
            key="frag_min_qty"
        )

    col_pmin1, col_pmin2 = st.columns([2, 1])
    with col_pmin1:
        min_price_enabled = st.checkbox(
            "🚫 Не завантажувати товари дешевше вказаної ціни постачальника",
            value=bool(saved_cfg["min_price_enabled"]),
            key="frag_min_price_on"
        )
    with col_pmin2:
        min_price_val = st.number_input(
            "Мінімальна закупівельна ціна (грн)",
            min_value=1, max_value=100000, value=int(saved_cfg["min_price_val"]), step=50,
            disabled=not min_price_enabled,
            key="frag_min_price_val"
        )

    # Зберігаємо поточний вибір у session_state для передачі у кнопку збереження та експорту
    st.session_state["active_selection_state"] = {
        "chosen_l2_paths": chosen_l2_paths,
        "include_unmapped": include_unmapped,
        "hide_new_on_site": hide_new_on_site,
        "only_in_stock": only_in_stock,
        "min_qty": min_qty,
        "min_price_enabled": min_price_enabled,
        "min_price_val": min_price_val
    }

    cond_mapped = (df_sup["is_mapped"]) & (df_sup["cat_l2"].isin(chosen_l2_paths))
    cond_unmapped = (~df_sup["is_mapped"]) & include_unmapped
    selected_pool = df_sup[cond_mapped | cond_unmapped]

    if not selected_pool.empty:
        sel_total_sum = int(selected_pool["raw_sku"].nunique())
        sel_stock_sum = int(selected_pool[selected_pool["in_stock"]]["raw_sku"].nunique())

        preview_df = selected_pool
        if only_in_stock:
            preview_df = preview_df[(preview_df["in_stock"]) & (preview_df["qty"] >= min_qty)]
        if min_price_enabled:
            preview_df = preview_df[preview_df["price"] >= float(min_price_val)]
        unique_ready_cnt = int(preview_df["raw_sku"].nunique())

        st.info(
            f"📊 **Підсумок по обраних розділах ({len(chosen_l2_paths)} підкатегорій):** "
            f"Всього товарів: **{sel_total_sum}** | "
            f"В наявності: **{sel_stock_sum}** | "
            f"Після фільтрів (залишок і ціна) піде у вивантаження: **{unique_ready_cnt}** унікальних товарів."
        )
    else:
        st.caption("ℹ️ Позначте галочку «Всі» біля головної категорії або розкрийте її для вибору підрозділів 2-го рівня.")


# ==============================================================================
# РОБОЧИЙ КАБІНЕТ СИНХРОНІЗАЦІЇ (ДЛЯ КЛІЄНТІВ ТА АДМІНІСТРАТОРА)
# ==============================================================================

def render_workspace(active_username: str):
    render_user_guide()

    conn = get_conn()
    cur = conn.cursor(cursor_factory=RealDictCursor)
    cur.execute("SELECT * FROM clients WHERE username = %s", (active_username,))
    client_row = cur.fetchone()

    cur.execute("SELECT raw_sku, site_category FROM sku_category_map")
    sku_to_cat = {r["raw_sku"]: r["site_category"] for r in cur.fetchall()}

    cur.execute("SELECT supplier_group, site_category FROM group_fallback_map")
    group_to_cat = {r["supplier_group"]: r["site_category"] for r in cur.fetchall()}

    cur.execute("SELECT cat_ua, cat_ru FROM category_translations")
    ua_to_ru_cat = {r["cat_ua"]: r["cat_ru"] for r in cur.fetchall()}

    cur.execute("SELECT COUNT(*) as cnt FROM synced_products WHERE username = %s", (active_username,))
    current_synced = cur.fetchone()["cnt"]
    cur.close()
    conn.close()

    saved_cfg = load_client_settings(client_row.get("settings_json", "{}"))

    with st.sidebar:
        st.header("1. Профіль магазину")
        st.write(f"Магазин: **{client_row['store_name']}**")
        st.write(f"Підписка активна до: **{client_row['valid_until']}**")

        prefix_input = st.text_input("Префікс артикулу", value=client_row["prefix"] or "")
        st.caption(f"У базі магазину вже вивантажено товарів: **{current_synced}**")

        if st.button("🗑️ Очистити історію вивантажень"):
            conn = get_conn()
            cur = conn.cursor()
            cur.execute("DELETE FROM synced_products WHERE username = %s", (active_username,))
            cur.execute("UPDATE clients SET selected_groups = '' WHERE username = %s", (active_username,))
            conn.commit()
            cur.close()
            conn.close()
            st.session_state.pop("generated_files", None)
            st.success("Історію та галочки повністю очищено!")
            st.rerun()

        st.divider()
        st.info(f"Хмарний довідник категорій (UA): **{len(sku_to_cat)}** артикулів.")

        if st.button("🚪 Вийти з акаунту"):
            st.session_state.clear()
            st.rerun()

    st.subheader("Крок 1. Вибір джерела прайсу Opt-Drop (два режими)")
    source_mode = st.radio(
        "Звідки беремо товари постачальника?",
        ["🌐 Онлайн за XML-посиланням (автоматично)", "📁 Вручну з Excel-файлу постачальника (резерв)"],
        horizontal=True
    )

    xml_url_input = client_row["xml_url"] or "https://opt-drop.com/storage/xml/opt-drop-0.xml"
    if source_mode.startswith("🌐"):
        xml_url_input = st.text_input(
            "Пряме посилання на XML Opt-Drop",
            value=xml_url_input
        )
        if st.button("🔄 Завантажити та розібрати XML постачальника", type="primary"):
            with st.spinner("Завантажуємо та парсимо XML Opt-Drop..."):
                try:
                    df_raw = parse_optdrop_xml(xml_url_input)
                    # Попередньо розмічаємо ієрархію один раз при завантаженні прайсу
                    def map_item_hierarchy(row):
                        r_sku = row["raw_sku"]
                        exact_ua = sku_to_cat.get(r_sku)
                        if exact_ua:
                            h_full = format_horoshop_category(exact_ua)
                            l1, l2 = extract_two_levels(h_full)
                            return pd.Series([True, exact_ua, h_full, l1, l2])
                        fallback_ua = group_to_cat.get(row["supplier_group"], sanitize_category_path(row["supplier_group"]))
                        h_full = format_horoshop_category(fallback_ua)
                        return pd.Series([False, fallback_ua, h_full, "⚠️ Нові товари без категорії в базі", "__UNMAPPED__"])

                    df_raw[["is_mapped", "raw_site_cat", "horoshop_cat", "cat_l1", "cat_l2"]] = df_raw.apply(map_item_hierarchy, axis=1)
                    st.session_state["supplier_df"] = df_raw
                    st.session_state.pop("generated_files", None)
                    conn = get_conn()
                    cur = conn.cursor()
                    cur.execute(
                        "UPDATE clients SET prefix = %s, xml_url = %s WHERE username = %s",
                        (prefix_input, xml_url_input, active_username)
                    )
                    conn.commit()
                    cur.close()
                    conn.close()
                    st.success(f"Успішно завантажено товарів з XML: {len(df_raw)}")
                except Exception as e:
                    st.error(f"Помилка завантаження XML: {e}")
    else:
        supplier_xlsx = st.file_uploader("Завантажте Excel-вивантаження від Opt-Drop (.xlsx)", type=["xlsx"])
        if supplier_xlsx is not None:
            if st.button("🔄 Розібрати Excel постачальника", type="primary"):
                with st.spinner("Читаємо файл постачальника та згортаємо характеристики..."):
                    df_raw = parse_optdrop_excel(supplier_xlsx)
                    def map_item_hierarchy(row):
                        r_sku = row["raw_sku"]
                        exact_ua = sku_to_cat.get(r_sku)
                        if exact_ua:
                            h_full = format_horoshop_category(exact_ua)
                            l1, l2 = extract_two_levels(h_full)
                            return pd.Series([True, exact_ua, h_full, l1, l2])
                        fallback_ua = group_to_cat.get(row["supplier_group"], sanitize_category_path(row["supplier_group"]))
                        h_full = format_horoshop_category(fallback_ua)
                        return pd.Series([False, fallback_ua, h_full, "⚠️ Нові товари без категорії в базі", "__UNMAPPED__"])

                    df_raw[["is_mapped", "raw_site_cat", "horoshop_cat", "cat_l1", "cat_l2"]] = df_raw.apply(map_item_hierarchy, axis=1)
                    st.session_state["supplier_df"] = df_raw
                    st.session_state.pop("generated_files", None)
                    conn = get_conn()
                    cur = conn.cursor()
                    cur.execute("UPDATE clients SET prefix = %s WHERE username = %s", (prefix_input, active_username))
                    conn.commit()
                    cur.close()
                    conn.close()
                    st.success(f"Успішно розібрано унікальних товарів з Excel: {len(df_raw)}")

    if "supplier_df" in st.session_state:
        df_sup = st.session_state["supplier_df"]
        st.divider()

        # Швидкий фрагмент вибору категорій без перезавантаження всієї сторінки
        render_category_selector_fragment(df_sup, saved_cfg)

        sel_state = st.session_state.get("active_selection_state", {})
        chosen_l2_paths = sel_state.get("chosen_l2_paths", [])
        include_unmapped = sel_state.get("include_unmapped", False)
        hide_new_on_site = sel_state.get("hide_new_on_site", bool(saved_cfg["hide_new_on_site"]))
        only_in_stock = sel_state.get("only_in_stock", bool(saved_cfg["only_in_stock"]))
        min_qty = sel_state.get("min_qty", int(saved_cfg["min_qty"]))
        min_price_enabled = sel_state.get("min_price_enabled", bool(saved_cfg["min_price_enabled"]))
        min_price_val = sel_state.get("min_price_val", int(saved_cfg["min_price_val"]))

        st.subheader("Крок 3. Ступінчаста націнка та акційна стара ціна")
        c1, c2, c3, c4, c5 = st.columns(5)
        with c1:
            t1_on = st.checkbox("До 500 грн", value=bool(saved_cfg["t1_on"]))
            t1_pct = st.number_input("Націнка % (до 500)", value=int(saved_cfg["t1_pct"]), step=5)
        with c2:
            t2_on = st.checkbox("500 - 1000 грн", value=bool(saved_cfg["t2_on"]))
            t2_pct = st.number_input("Націнка % (500-1000)", value=int(saved_cfg["t2_pct"]), step=5)
        with c3:
            t3_on = st.checkbox("1000 - 2000 грн", value=bool(saved_cfg["t3_on"]))
            t3_pct = st.number_input("Націнка % (1000-2000)", value=int(saved_cfg["t3_pct"]), step=5)
        with c4:
            t4_on = st.checkbox("2000 - 3000 грн", value=bool(saved_cfg["t4_on"]))
            t4_pct = st.number_input("Націнка % (2000-3000)", value=int(saved_cfg["t4_pct"]), step=5)
        with c5:
            t5_on = st.checkbox("Понад 3000 грн", value=bool(saved_cfg["t5_on"]))
            t5_pct = st.number_input("Націнка % (3000+)", value=int(saved_cfg["t5_pct"]), step=5)

        tiers = [
            {"enabled": t1_on, "min": 0, "max": 500, "pct": t1_pct},
            {"enabled": t2_on, "min": 500.01, "max": 1000, "pct": t2_pct},
            {"enabled": t3_on, "min": 1000.01, "max": 2000, "pct": t3_pct},
            {"enabled": t4_on, "min": 2000.01, "max": 3000, "pct": t4_pct},
            {"enabled": t5_on, "min": 3000.01, "max": 9999999, "pct": t5_pct},
        ]

        p_col1, p_col2, p_col3 = st.columns(3)
        with p_col1:
            old_price_min = st.number_input(
                "Стара ціна: мін. накрутка %",
                min_value=5, max_value=80, value=int(saved_cfg["old_price_min"])
            )
        with p_col2:
            old_price_max = st.number_input(
                "Стара ціна: макс. накрутка %",
                min_value=5, max_value=90, value=int(saved_cfg["old_price_max"])
            )
        with p_col3:
            saved_days = [d for d in saved_cfg.get("promo_days_options", [4, 5]) if d in [3, 4, 5, 6, 7]]
            promo_days_options = st.multiselect(
                "Рандом днів до кінця акції",
                [3, 4, 5, 6, 7],
                default=saved_days or [4, 5]
            )

        current_settings_payload = json.dumps({
            "selected_l2_paths": chosen_l2_paths,
            "include_unmapped": include_unmapped,
            "hide_new_on_site": hide_new_on_site,
            "only_in_stock": only_in_stock,
            "min_qty": min_qty,
            "min_price_enabled": min_price_enabled,
            "min_price_val": min_price_val,
            "t1_on": t1_on, "t1_pct": t1_pct,
            "t2_on": t2_on, "t2_pct": t2_pct,
            "t3_on": t3_on, "t3_pct": t3_pct,
            "t4_on": t4_on, "t4_pct": t4_pct,
            "t5_on": t5_on, "t5_pct": t5_pct,
            "old_price_min": old_price_min,
            "old_price_max": old_price_max,
            "promo_days_options": promo_days_options
        }, ensure_ascii=False)

        st.divider()
        btn_col1, btn_col2 = st.columns([1, 2])
        with btn_col1:
            if st.button("💾 Зберегти мої налаштування", use_container_width=True):
                conn = get_conn()
                cur = conn.cursor()
                cur.execute(
                    """
                    UPDATE clients
                    SET prefix = %s, xml_url = %s, settings_json = %s
                    WHERE username = %s
                    """,
                    (prefix_input, xml_url_input, current_settings_payload, active_username)
                )
                conn.commit()
                cur.close()
                conn.close()
                st.success("✅ Налаштування (категорії, фільтри та націнки) збережено у вашому профілі!")

        with btn_col2:
            run_export_clicked = st.button(
                "🚀 Сформувати файли вивантаження для Хорошопа",
                type="primary",
                use_container_width=True
            )

        if run_export_clicked:
            if not chosen_l2_paths and not include_unmapped:
                st.warning("Позначте галочками хоча б одну категорію вище!")
            else:
                conn = get_conn()
                cur = conn.cursor(cursor_factory=RealDictCursor)
                cur.execute(
                    """
                    UPDATE clients
                    SET prefix = %s, xml_url = %s, settings_json = %s
                    WHERE username = %s
                    """,
                    (prefix_input, xml_url_input, current_settings_payload, active_username)
                )
                cur.execute("SELECT raw_sku, brand, site_category FROM synced_products WHERE username = %s", (active_username,))
                synced_rows = cur.fetchall()
                already_synced_skus = {r["raw_sku"] for r in synced_rows}
                known_brands = {r["brand"] for r in synced_rows if r["brand"]}
                known_cats = {format_horoshop_category(r["site_category"]) for r in synced_rows if r["site_category"]}

                cond_mapped = (df_sup["is_mapped"]) & (df_sup["cat_l2"].isin(chosen_l2_paths))
                cond_unmapped = (~df_sup["is_mapped"]) & include_unmapped
                filtered = df_sup[cond_mapped | cond_unmapped].copy()

                if only_in_stock:
                    filtered = filtered[(filtered["in_stock"]) & (filtered["qty"] >= min_qty)]
                if min_price_enabled:
                    filtered = filtered[filtered["price"] >= float(min_price_val)]

                new_products_rows = []
                update_rows = []
                uncategorized_horoshop_rows = []
                all_char_columns = set()
                uncat_char_columns = set()
                new_brands_found = set()
                new_cats_found = {}
                newly_synced_map = {}
                seen_skus_in_run = set()

                now_dt = datetime.now()
                display_flag = "Нет" if hide_new_on_site else "Да"
                store_label = client_row["store_name"]

                for _, item in filtered.iterrows():
                    raw_sku = item["raw_sku"]
                    if raw_sku in seen_skus_in_run:
                        continue
                    seen_skus_in_run.add(raw_sku)

                    full_sku = f"{prefix_input}{raw_sku}"
                    sup_grp = item["supplier_group"]
                    is_exact_mapped = bool(item["is_mapped"])
                    raw_site_cat = item["raw_site_cat"]
                    horoshop_cat = item["horoshop_cat"]

                    raw_ru_cat = ua_to_ru_cat.get(raw_site_cat, "")
                    horoshop_ru_cat = format_horoshop_category(raw_ru_cat) if raw_ru_cat else ""

                    retail_price = calculate_final_price(item["price"], tiers, round_to_int=True)
                    rand_old_pct = random.uniform(old_price_min, max(old_price_min, old_price_max))
                    old_price = int(round(retail_price * (1.0 + rand_old_pct / 100.0)))

                    days_add = random.choice(promo_days_options) if promo_days_options else 5
                    promo_end_str = (now_dt + timedelta(days=days_add)).strftime("%Y-%m-%d 23:59:59")
                    avail_str = "В наявності" if item["in_stock"] else "Немає в наявності"

                    brand_val = item["brand"]
                    if brand_val and brand_val not in known_brands:
                        new_brands_found.add(brand_val)
                    if horoshop_cat and horoshop_cat not in known_cats:
                        new_cats_found[horoshop_cat] = horoshop_ru_cat

                    if raw_sku in already_synced_skus:
                        update_rows.append({
                            "Артикул": full_sku,
                            "Цена": retail_price,
                            "Старая цена": old_price,
                            "Наличие": avail_str,
                            "Дата и время окончания акции": promo_end_str
                        })
                        continue

                    if not is_exact_mapped:
                        u_row = build_horoshop_row(
                            item, full_sku, horoshop_cat, retail_price, old_price,
                            avail_str, promo_end_str, display_flag, uncat_char_columns
                        )
                        u_row["Група постачальника (для перевірки)"] = sup_grp
                        uncategorized_horoshop_rows.append(u_row)
                        continue

                    row_dict = build_horoshop_row(
                        item, full_sku, horoshop_cat, retail_price, old_price,
                        avail_str, promo_end_str, display_flag, all_char_columns
                    )
                    new_products_rows.append(row_dict)
                    newly_synced_map[(active_username, raw_sku)] = (
                        active_username, raw_sku, full_sku, horoshop_cat, brand_val, now_dt, avail_str
                    )

                newly_synced_records = list(newly_synced_map.values())
                if newly_synced_records:
                    execute_values(
                        cur,
                        """
                        INSERT INTO synced_products (username, raw_sku, full_sku, site_category, brand, first_synced_at, last_status)
                        VALUES %s
                        ON CONFLICT (username, raw_sku) DO UPDATE SET
                            full_sku = EXCLUDED.full_sku,
                            last_status = EXCLUDED.last_status
                        """,
                        newly_synced_records,
                        page_size=1000
                    )
                conn.commit()
                cur.close()
                conn.close()

                gen_bundle = {
                    "new_count": len(new_products_rows),
                    "upd_count": len(update_rows),
                    "uncat_count": len(uncategorized_horoshop_rows),
                    "files": {}
                }

                if new_products_rows:
                    ordered_cols = HOROSHOP_BASE_COLUMNS + sorted(list(all_char_columns))
                    df_new_out = pd.DataFrame(new_products_rows).reindex(columns=ordered_cols).fillna("")
                    buf_new = io.BytesIO()
                    df_new_out.to_excel(buf_new, index=False)
                    gen_bundle["files"]["new"] = ("📥 1. Імпорт нових товарів (Хорошоп)", buf_new.getvalue(), f"{store_label}_1_horoshop_new.xlsx")

                if update_rows:
                    df_upd_out = pd.DataFrame(update_rows)
                    buf_upd = io.BytesIO()
                    df_upd_out.to_excel(buf_upd, index=False)
                    gen_bundle["files"]["upd"] = ("📥 2. Оновлення цін та наявності", buf_upd.getvalue(), f"{store_label}_2_horoshop_update.xlsx")

                if new_brands_found or new_cats_found:
                    buf_refs = io.BytesIO()
                    cats_table = [
                        {
                            "Нові розділи (UA)": c_ua,
                            "Нові розділи (RU)": new_cats_found[c_ua]
                        }
                        for c_ua in sorted(list(new_cats_found.keys()))
                    ]
                    with pd.ExcelWriter(buf_refs, engine="openpyxl") as writer:
                        pd.DataFrame(cats_table).to_excel(writer, sheet_name="Категорії", index=False)
                        pd.DataFrame({"Нові бренди": sorted(list(new_brands_found))}).to_excel(writer, sheet_name="Бренди", index=False)
                    gen_bundle["files"]["refs"] = ("📥 3. Довідник категорій та брендів", buf_refs.getvalue(), f"{store_label}_3_categories_brands.xlsx")

                if uncategorized_horoshop_rows:
                    ordered_uncat_cols = HOROSHOP_BASE_COLUMNS + sorted(list(uncat_char_columns)) + ["Група постачальника (для перевірки)"]
                    df_uncat = pd.DataFrame(uncategorized_horoshop_rows).reindex(columns=ordered_uncat_cols).fillna("")
                    buf_uncat = io.BytesIO()
                    df_uncat.to_excel(buf_uncat, index=False)
                    gen_bundle["files"]["uncat"] = ("📥 4. Нові товари без категорії (формат Хорошопа)", buf_uncat.getvalue(), f"{store_label}_4_new_for_gemini_horoshop.xlsx")

                st.session_state["generated_files"] = gen_bundle

        if "generated_files" in st.session_state:
            gb = st.session_state["generated_files"]
            st.success(
                f"Готово! Нових карток для імпорту: **{gb['new_count']}** | "
                f"Оновлень цін/залишків: **{gb['upd_count']}** | "
                f"Нових товарів без точної категорії: **{gb['uncat_count']}**"
            )
            files_dict = gb["files"]
            if files_dict:
                cols = st.columns(len(files_dict))
                for idx, (key, (label, data_bytes, file_name)) in enumerate(files_dict.items()):
                    cols[idx].download_button(
                        label=label,
                        data=data_bytes,
                        file_name=file_name,
                        key=f"dl_btn_{key}"
                    )


# ==============================================================================
# МАРШРУТИЗАЦІЯ ІНТЕРФЕЙСУ
# ==============================================================================

st.title("🛒 Opt-Drop -> Хорошоп Cloud")

if st.session_state.get("is_admin"):
    tab_admin, tab_work = st.tabs(["👑 Адмін-панель (клієнти та база)", "🛒 Робочий кабінет (MaxyTrends)"])
    with tab_admin:
        render_admin_panel()
    with tab_work:
        render_workspace("maxytrends")
else:
    render_workspace(st.session_state["username"])
