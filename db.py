# -*- coding: utf-8 -*-
"""
Слой доступа к данным магазина компьютерных комплектующих «PIXEL PARTS».

Здесь собраны ВСЕ SQL-запросы приложения к СУБД Microsoft Access
(файл Комплектующие.mdb). База содержит пять таблиц:

    Покупатель    (КодПокупателя, ФИО, Почта, Пароль, Телефон, ДатаРождения)
    Категория     (КодКатегории, Название, Описание)
    Товар         (КодТовара, КодКатегории, Название, Производитель,
                   Характеристики, Цена, Остаток)
    Заказ         (НомерЗаказа, КодПокупателя, ДатаЗаказа, СпособОплаты,
                   СуммаЗаказа, СтатусЗаказа)
    ПозицияЗаказа (КодПозиции, НомерЗаказа, КодТовара, Количество, ЦенаПозиции)

Модуль демонстрирует основные возможности SQL:
  - простые параметризованные выборки (WHERE ... = ?);
  - многотабличные соединения (INNER/LEFT JOIN);
  - агрегатные функции (COUNT, SUM, AVG, MIN, MAX);
  - группировки (GROUP BY ... HAVING ... ORDER BY);
  - топ-N выборки (в Access — TOP N в списке SELECT);
  - подзапросы в скобках (в т.ч. проверка целостности данных);
  - многошаговые операции с транзакцией (заказ + позиция заказа).

Приложение (app.py) не содержит SQL: оно вызывает функции этого модуля.
Так разделяются «что хранится в БД» (здесь) и «как это показывается»
(шаблоны Jinja2).
"""
import os
import pyodbc
from werkzeug.security import generate_password_hash, check_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "Комплектующие.mdb")
# Строка подключения к Access через ODBC-драйвер
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
    """Открыть соединение с базой Access."""
    return pyodbc.connect(CONN_STR)


def _fetch(sql, params=(), one=False):
    """Выполнить SELECT и вернуть список строк (или одну строку)."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute(sql, params)
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return (rows[0] if rows else None) if one else rows


def _fmt_date(value):
    """Дата из СУБД в вид ДД.ММ.ГГГГ (пустая строка, если даты нет)."""
    return value.strftime('%d.%m.%Y') if value else ""


def _fmt_money(value):
    """Сумма в вид «12 990.00 ₽»."""
    return f"{float(value or 0):,.2f} ₽"


# ---------------------------------------------------------------------------
# Выборки для витрины и формы заказа
# ---------------------------------------------------------------------------

def get_product_prices():
    """
    Цены товаров: словарь {код товара: цена}.

    Простая выборка из одной таблицы. Используется при оформлении заказа,
    чтобы сумма считалась по актуальной цене из СУБД, а не по данным клиента.
    """
    rows = _fetch("SELECT [КодТовара], [Цена] FROM [Товар]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_catalog():
    """
    Каталог комплектующих для витрины.

    Демонстрирует LEFT JOIN таблиц [Товар] и [Категория]: код категории
    заменяется её названием прямо в СУБД (LEFT — товар без категории
    всё равно попадёт в каталог). Дополнительно возвращаются
    производитель и текстовые характеристики товара.
    """
    sql = """
        SELECT t.[КодТовара], t.[Название], k.[Название] AS [Категория],
               t.[Производитель], t.[Характеристики],
               t.[Цена], t.[Остаток]
        FROM [Товар] t
        LEFT JOIN [Категория] k ON t.[КодКатегории] = k.[КодКатегории]
        ORDER BY t.[КодТовара]
    """
    rows = _fetch(sql)
    return [{
        "code": int(r[0]),
        "name": str(r[1]),
        "category": str(r[2]) if r[2] is not None else "—",
        "manufacturer": str(r[3]) if r[3] is not None else "—",
        "specs": str(r[4]) if r[4] is not None else "—",
        "price": float(r[5]) if r[5] is not None else 0.0,
        "stock": int(r[6]) if r[6] is not None else 0,
    } for r in rows]


# ---------------------------------------------------------------------------
# Сложные выборки: заказы и их состав
# ---------------------------------------------------------------------------

def get_all_orders():
    """
    Журнал всех заказов магазина.

    Демонстрирует INNER JOIN двух таблиц ([Заказ] + [Покупатель]):
    код покупателя заменяется его ФИО прямо в СУБД.
    """
    sql = """
        SELECT z.[НомерЗаказа], p.[ФИО], z.[ДатаЗаказа], z.[СпособОплаты],
               z.[СуммаЗаказа], z.[СтатусЗаказа]
        FROM [Заказ] z
        INNER JOIN [Покупатель] p ON z.[КодПокупателя] = p.[КодПокупателя]
        ORDER BY z.[НомерЗаказа]
    """
    rows = _fetch(sql)
    return [{
        "id": str(r[0]),
        "buyer_name": str(r[1]),
        "order_date": _fmt_date(r[2]),
        "payment": str(r[3] or ''),
        "total_price": _fmt_money(r[4]),
        "status": str(r[5] or ''),
    } for r in rows]


def get_order_items(order_id):
    """
    СОСТАВ одного заказа: какие комплектующие и в каком количестве куплены.

    Демонстрирует INNER JOIN таблиц [ПозицияЗаказа] + [Товар] с фильтром
    по параметру (?): коды товаров заменяются названиями прямо в СУБД.
    Результат используется для раскрытия состава заказа в личном кабинете.
    """
    sql = """
        SELECT p.[КодПозиции], t.[Название], k.[Название] AS [Категория],
               t.[Производитель], p.[Количество], p.[ЦенаПозиции]
        FROM ([ПозицияЗаказа] p
            INNER JOIN [Товар] t ON p.[КодТовара] = t.[КодТовара])
            LEFT JOIN [Категория] k ON t.[КодКатегории] = k.[КодКатегории]
        WHERE p.[НомерЗаказа] = ?
        ORDER BY p.[КодПозиции]
    """
    rows = _fetch(sql, (int(order_id),))
    return [{
        "position_id": int(r[0]),
        "product_name": str(r[1]),
        "category": str(r[2]) if r[2] is not None else "—",
        "manufacturer": str(r[3]) if r[3] is not None else "—",
        "quantity": int(r[4] or 0),
        "position_price": _fmt_money(r[5]),
    } for r in rows]


def get_buyer_id_by_email(email):
    """Найти код покупателя по почте. Параметризованный запрос (? — защита от инъекций)."""
    row = _fetch("SELECT [КодПокупателя] FROM [Покупатель] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_buyer_orders(buyer_id):
    """
    Заказы конкретного покупателя ВМЕСТЕ с составом каждого заказа.

    Основной запрос — параметризованная выборка из [Заказ]; для каждого
    заказа отдельным запросом (get_order_items) подтягивается его состав.
    Так в личном кабинете видно не только сумму, но и что именно куплено.
    """
    sql = """
        SELECT [НомерЗаказа], [ДатаЗаказа], [СпособОплаты],
               [СуммаЗаказа], [СтатусЗаказа]
        FROM [Заказ]
        WHERE [КодПокупателя] = ?
        ORDER BY [ДатаЗаказа] DESC
    """
    rows = _fetch(sql, (int(buyer_id),))
    orders = []
    for r in rows:
        order_id = int(r[0])
        orders.append({
            "id": str(order_id),
            "order_date": _fmt_date(r[1]),
            "payment": str(r[2] or ''),
            "total_price": _fmt_money(r[3]),
            "status": str(r[4] or ''),
            "composition": get_order_items(order_id),
        })
    return orders


# ---------------------------------------------------------------------------
# Авторизация и регистрация покупателя
# ---------------------------------------------------------------------------

def authenticate_buyer(email, password):
    """
    Проверка учётных данных покупателя. Возвращает (код, ФИО) или None.

    Пароль хранится как хеш (werkzeug, pbkdf2/scrypt + соль), поэтому
    сравнение идёт через check_password_hash, а не в SQL.
    """
    row = _fetch("SELECT [КодПокупателя], [ФИО], [Пароль] FROM [Покупатель] "
                 "WHERE [Почта] = ?", (str(email),), one=True)
    if not row:
        return None
    if not check_password_hash(str(row[2] or ''), str(password)):
        return None
    return (int(row[0]), str(row[1]))


def register_buyer(fio, email, password, phone, birthday):
    """
    Добавить нового покупателя (INSERT с параметрами).

    Пароль сохраняется как хеш; значения валидируются (аналог CHECK,
    т.к. Access не поддерживает CHECK в SQL).
    """
    if not fio or not email or not password:
        raise ValueError("ФИО, почта и пароль обязательны")
    email = str(email).strip()
    if '@' not in email:
        raise ValueError("Некорректный адрес почты")

    password_hash = generate_password_hash(str(password))

    conn = _connect()
    cur = conn.cursor()
    cur.execute("INSERT INTO [Покупатель] ([ФИО], [Почта], [Пароль], [Телефон], "
                "[ДатаРождения]) VALUES (?, ?, ?, ?, ?)",
                (str(fio), email, password_hash, str(phone), birthday))
    conn.commit()
    cur.close()
    conn.close()


# ---------------------------------------------------------------------------
# Оформление заказа (две таблицы в одной транзакции)
# ---------------------------------------------------------------------------

def create_order(buyer_id, product_id, quantity, pay_method):
    """
    Создать заказ, позицию И уменьшить склад — всё в ОДНОЙ транзакции.

    Порядок:
      1) читаем цену и остаток из [Товар] (клиенту доверять нельзя);
      2) валидация (аналог CHECK, т.к. Access не поддерживает CHECK в SQL):
         цена > 0, количество > 0, остаток достаточен;
      3) INSERT в [Заказ];
      4) номер заказа (MAX по покупателю);
      5) INSERT в [ПозицияЗаказа] (цена позиции = цена × количество);
      6) UPDATE [Товар] — списание проданного количества (отдельным курсором:
         после SELECT на исходном курсоре Access не применяет UPDATE);
      7) commit() — всё разом; при ошибке rollback.
    """
    product = _fetch("SELECT [Цена], [Остаток] FROM [Товар] WHERE [КодТовара] = ?",
                     (int(product_id),), one=True)
    if not product or product[0] is None:
        raise ValueError("Товар не найден")

    unit_price = float(product[0])
    stock = int(product[1] or 0)
    quantity = int(quantity)

    # --- Валидация (аналог CHECK: Цена>0, Остаток>=0, Количество>0) ---
    if unit_price <= 0:
        raise ValueError("Некорректная цена товара")
    if quantity <= 0:
        raise ValueError("Количество должно быть больше нуля")
    if quantity > stock:
        raise ValueError("Недостаточно товара на складе (доступно: %d)" % stock)

    total_sum = unit_price * quantity

    conn = _connect()
    try:
        cur = conn.cursor()
        # 1) Сам заказ
        cur.execute("""
            INSERT INTO [Заказ]
            ([КодПокупателя], [ДатаЗаказа], [СпособОплаты], [СуммаЗаказа], [СтатусЗаказа])
            VALUES (?, Date(), ?, ?, ?)
        """, (int(buyer_id), str(pay_method), total_sum, 'Оплачен'))

        # 2) Номер только что созданного заказа этого покупателя
        cur.execute("SELECT MAX([НомерЗаказа]) FROM [Заказ] WHERE [КодПокупателя] = ?",
                    (int(buyer_id),))
        order_id = int(cur.fetchone()[0])

        # 3) Позиция заказа: количество и цена позиции = цена товара × количество
        cur.execute("""
            INSERT INTO [ПозицияЗаказа]
            ([НомерЗаказа], [КодТовара], [Количество], [ЦенаПозиции])
            VALUES (?, ?, ?, ?)
        """, (order_id, int(product_id), quantity, total_sum))

        # 4) Движение склада: списание проданного количества (отдельный курсор)
        cur2 = conn.cursor()
        cur2.execute("UPDATE [Товар] SET [Остаток] = [Остаток] - ? WHERE [КодТовара] = ?",
                     (quantity, int(product_id)))
        cur2.close()

        # 5) Фиксируем все операции одной транзакцией
        conn.commit()
        return order_id
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# АНАЛИТИКА: агрегаты, группировки, топ-N и подзапросы
# ---------------------------------------------------------------------------

def analytics_summary():
    """
    Общие показатели магазина одним запросом с агрегатными функциями:
    количество заказов, общая выручка, средний чек, минимальная и
    максимальная сумма заказа.
    """
    row = _fetch("""
        SELECT COUNT(*), SUM([СуммаЗаказа]), AVG([СуммаЗаказа]),
               MIN([СуммаЗаказа]), MAX([СуммаЗаказа])
        FROM [Заказ]
    """, one=True)
    return {
        "total_orders": int(row[0] or 0),
        "total_revenue": float(row[1] or 0),
        "avg_check": float(row[2] or 0),
        "min_check": float(row[3] or 0),
        "max_check": float(row[4] or 0),
    }


def analytics_top_products(limit=5):
    """
    ТОП комплектующих по выручке: сколько штук продано и на какую сумму.

    Демонстрирует GROUP BY по товару + агрегаты SUM/COUNT + сортировку
    и ограничение вывода. В Access вместо LIMIT используется TOP N
    в списке SELECT.
    """
    sql = f"""
        SELECT TOP {int(limit)} t.[Название], t.[Производитель],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Название], t.[Производитель]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"product": str(r[0]), "manufacturer": str(r[1] or '—'),
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_by_category():
    """
    Продажи по категориям комплектующих (процессоры, видеокарты, память …).

    Демонстрирует соединение ТРЁХ таблиц ([Категория] + [Товар] +
    [ПозицияЗаказа]) и GROUP BY по названию категории: продажи товаров
    «свёртываются» до уровня категории.
    """
    sql = """
        SELECT k.[Название], COUNT(p.[КодПозиции]) AS [Позиций],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM ([Категория] k
            INNER JOIN [Товар] t ON k.[КодКатегории] = t.[КодКатегории])
            INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY k.[Название]
        HAVING SUM(p.[ЦенаПозиции]) > 0
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"category": str(r[0]), "positions": int(r[1] or 0),
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_by_manufacturer():
    """
    Выручка по производителям комплектующих (Intel, AMD, NVIDIA …).

    Демонстрирует GROUP BY по текстовому полю [Товар].[Производитель]
    с агрегатами и сортировкой по убыванию выручки.
    """
    sql = """
        SELECT t.[Производитель], COUNT(p.[КодПозиции]) AS [Позиций],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Производитель]
        ORDER BY SUM(p.[ЦенаПозиции]) DESC
    """
    rows = _fetch(sql)
    return [{"manufacturer": str(r[0] or '—'), "positions": int(r[1] or 0),
             "sold": int(r[2] or 0), "revenue": float(r[3] or 0)} for r in rows]


def analytics_top_buyers(limit=5):
    """
    Самые активные покупатели по сумме заказов.

    Демонстрирует GROUP BY по покупателю и ПОДЗАПРОС в скобках:
    в выборку попадают только те покупатели, чья сумма заказов выше
    средней по магазину (подзапрос считается по [Заказ]).
    """
    sql = f"""
        SELECT TOP {int(limit)} p.[ФИО], COUNT(z.[НомерЗаказа]) AS [Заказов],
               SUM(z.[СуммаЗаказа]) AS [Сумма]
        FROM [Покупатель] p
        INNER JOIN [Заказ] z ON p.[КодПокупателя] = z.[КодПокупателя]
        GROUP BY p.[ФИО]
        HAVING SUM(z.[СуммаЗаказа]) > (SELECT AVG([СуммаЗаказа]) FROM [Заказ])
        ORDER BY SUM(z.[СуммаЗаказа]) DESC
    """
    rows = _fetch(sql)
    return [{"buyer": str(r[0]), "orders": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_payment_methods():
    """
    Распределение заказов по способам оплаты.

    Демонстрирует GROUP BY по строковому полю + COUNT + SUM:
    видно, каким способом оплаты чаще платят и на какую сумму.
    """
    sql = """
        SELECT [СпособОплаты], COUNT(*) AS [Заказов], SUM([СуммаЗаказа]) AS [Сумма]
        FROM [Заказ]
        GROUP BY [СпособОплаты]
        ORDER BY COUNT(*) DESC
    """
    rows = _fetch(sql)
    return [{"method": str(r[0] or '—'), "count": int(r[1] or 0),
             "total": float(r[2] or 0)} for r in rows]


def analytics_low_stock(threshold=15):
    """
    Комплектующие с остатком ниже порога (складская аналитика).

    WHERE + ORDER BY — простая, но полезная выборка для магазина:
    показывает позиции, которые пора пополнять.
    """
    sql = """
        SELECT t.[Название], t.[Производитель], k.[Название] AS [Категория],
               t.[Остаток]
        FROM ([Товар] t
            LEFT JOIN [Категория] k ON t.[КодКатегории] = k.[КодКатегории])
        WHERE t.[Остаток] < ?
        ORDER BY t.[Остаток]
    """
    rows = _fetch(sql, (int(threshold),))
    return [{"name": str(r[0]), "manufacturer": str(r[1] or '—'),
             "category": str(r[2] or '—'), "stock": int(r[3] or 0)} for r in rows]


def analytics_stock_value():
    """
    Стоимость товарных остатков на складе (цена × остаток, всего).

    Агрегат SUM по вычисляемому выражению.
    """
    row = _fetch("SELECT SUM([Цена] * [Остаток]) FROM [Товар]", one=True)
    return float(row[0] or 0) if row else 0.0


def get_schema_version():
    """
    Версия схемы из служебной таблицы _SchemaInfo — «паспорт» базы,
    основа для будущих миграций.
    """
    try:
        row = _fetch("SELECT TOP 1 [Версия], [ДатаСоздания] FROM [_SchemaInfo]", one=True)
        if row:
            return {"version": str(row[0]), "created": str(row[1])}
    except Exception:
        pass
    return {"version": "не задана", "created": ""}


def cancel_order(order_id):
    """
    Отменить заказ: вернуть проданные позиции на склад (UPDATE) и удалить заказ.

    Всё — в одной транзакции. Позиции перебираем в Python и обновляем склад
    отдельным курсором (Access не применяет UPDATE на курсоре после SELECT).
    """
    conn = _connect()
    try:
        cur = conn.cursor()
        cur.execute("SELECT [КодТовара], [Количество] FROM [ПозицияЗаказа] "
                    "WHERE [НомерЗаказа] = ?", (int(order_id),))
        items = cur.fetchall()
        cur2 = conn.cursor()
        for code, qty in items:
            cur2.execute("UPDATE [Товар] SET [Остаток] = [Остаток] + ? "
                         "WHERE [КодТовара] = ?", (int(qty or 0), int(code)))
        cur2.close()
        cur.execute("DELETE FROM [ПозицияЗаказа] WHERE [НомерЗаказа] = ?", (int(order_id),))
        cur.execute("DELETE FROM [Заказ] WHERE [НомерЗаказа] = ?", (int(order_id),))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def analytics_stock_movement():
    """
    Движение склада: сколько каждой позиции продано (по позициям заказов).

    GROUP BY по товару из [ПозицияЗаказа] — реальное движение, а не
    статичный остаток.
    """
    sql = """
        SELECT t.[Название], t.[Остаток] AS [ОстатокСейчас],
               SUM(p.[Количество]) AS [Продано],
               SUM(p.[ЦенаПозиции]) AS [Выручка]
        FROM [Товар] t
        INNER JOIN [ПозицияЗаказа] p ON t.[КодТовара] = p.[КодТовара]
        GROUP BY t.[Название], t.[Остаток]
        ORDER BY SUM(p.[Количество]) DESC
    """
    rows = _fetch(sql)
    return [{"name": str(r[0]), "stock": int(r[1] or 0), "sold": int(r[2] or 0),
             "revenue": float(r[3] or 0)} for r in rows]


def check_order_integrity():
    """
    ПРОВЕРКА ЦЕЛОСТНОСТИ ДАННЫХ: заказы, у которых сумма в «шапке»
    не совпадает с суммой его позиций.

    Коррелированный подзапрос в WHERE: для каждого заказа отдельно
    считается SUM([ЦенаПозиции]) по [ПозицияЗаказа]. В согласованных
    данных результат пуст — это признак корректности базы.
    """
    sql = """
        SELECT z.[НомерЗаказа], z.[СуммаЗаказа],
               (SELECT SUM(p.[ЦенаПозиции]) FROM [ПозицияЗаказа] p
                WHERE p.[НомерЗаказа] = z.[НомерЗаказа]) AS [Сумма позиций]
        FROM [Заказ] z
        WHERE z.[СуммаЗаказа] <> (SELECT SUM(p.[ЦенаПозиции]) FROM [ПозицияЗаказа] p
                                  WHERE p.[НомерЗаказа] = z.[НомерЗаказа])
    """
    rows = _fetch(sql)
    return [{"id": str(r[0]), "order_sum": float(r[1] or 0),
             "items_sum": float(r[2] or 0)} for r in rows]


# ---------------------------------------------------------------------------
# КЭШ АНАЛИТИКИ (замена materialized view)
# ---------------------------------------------------------------------------

def _ensure_cache_table():
    """
    Создать служебную таблицу кэша агрегатов, если её ещё нет.

    В Access нет MATERIALIZED VIEW, поэтому роль материализованного
    представления играет обычная таблица _AnalyticsCache: в неё один раз
    пишется сводка, а отчёты читают готовые числа — без полного скана.
    """
    conn = _connect()
    cur = conn.cursor()
    try:
        cur.execute("SELECT TOP 1 [Показатель] FROM [_AnalyticsCache]")
    except Exception:
        conn.rollback()
        cur.execute("""
            CREATE TABLE [_AnalyticsCache] (
                [Показатель] TEXT(64),
                [Значение]   CURRENCY,
                [Обновлено]  DATETIME
            )
        """)
        conn.commit()
    cur.close()
    conn.close()


def refresh_analytics_cache():
    """
    Пересчитать сводку и записать её в кэш (аналог REFRESH MATERIALIZED VIEW).

    Тяжёлый агрегатный запрос выполняется один раз, результат кладётся
    в _AnalyticsCache; последующие отчёты читают кэш без полного скана.
    """
    _ensure_cache_table()
    s = analytics_summary()
    top = analytics_top_products(1)
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM [_AnalyticsCache]")
    for name, val in [("ВсегоЗаписей", s["total_orders"] if "total_orders" in s else s.get("total_bookings", 0)),
                      ("Выручка", s["total_revenue"]),
                      ("СреднийЧек", s["avg_check"]),
                      ("ТопЗначение", top[0]["revenue"] if top else 0)]:
        cur.execute("INSERT INTO [_AnalyticsCache] ([Показатель],[Значение],[Обновлено]) "
                    "VALUES (?,?,Now())", (name, float(val)))
    conn.commit()
    cur.close()
    conn.close()
    return {"refreshed": True}


def get_cached_summary():
    """
    Прочитать сводку из кэша (без пересчёта); если пусто — наполнить.
    """
    _ensure_cache_table()
    rows = _fetch("SELECT [Показатель], [Значение], [Обновлено] "
                  "FROM [_AnalyticsCache]")
    if not rows:
        refresh_analytics_cache()
        rows = _fetch("SELECT [Показатель], [Значение], [Обновлено] "
                      "FROM [_AnalyticsCache]")
    data = {str(r[0]): float(r[1] or 0) for r in rows}
    updated = str(rows[0][2]) if rows else ""
    return {"data": data, "updated": updated, "cached": True}
