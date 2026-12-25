# -*- coding: utf-8 -*-
"""
Слой доступа к данным магазина компьютерных комплектующих «PIXEL PARTS».

Здесь собраны все SQL-запросы приложения к Microsoft Access
(файл Комплектующие.mdb). В базе пять таблиц: Покупатель, Категория,
Товар, Заказ, ПозицияЗаказа.

Используются выборки с условиями, соединения таблиц, агрегаты и
группировки, топ-N, подзапросы, а оформление заказа идёт транзакцией
(заказ + позиция + списание остатка).

Ещё здесь проверка совместимости комплектующих: сокет процессора
сверяется с сокетом материнской платы.

Приложение (app.py) SQL не содержит — оно вызывает функции этого модуля.
"""
import pyodbc
from werkzeug.security import generate_password_hash, check_password_hash

import config

# Путь к базе берётся из конфигурации (.env / переменные среды)
DB_PATH = config.DB_PATH
CONN_STR = f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};"


def _connect():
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
    """Дата из базы в вид ДД.ММ.ГГГГ (пусто, если даты нет)."""
    return value.strftime('%d.%m.%Y') if value else ""


def _fmt_money(value):
    """Сумма в вид «12 990.00 ₽»."""
    return f"{float(value or 0):,.2f} ₽"


# ---------------------------------------------------------------------------
# Витрина и форма заказа
# ---------------------------------------------------------------------------

def get_product_prices():
    """
    Цены товаров: словарь {код товара: цена}.

    Нужен при оформлении заказа, чтобы сумма считалась по цене из базы,
    а не по данным клиента.
    """
    rows = _fetch("SELECT [КодТовара], [Цена] FROM [Товар]")
    return {int(r[0]): float(r[1]) for r in rows if r is not None}


def get_catalog():
    """Каталог комплектующих: LEFT JOIN [Товар] + [Категория]."""
    sql = """
        SELECT t.[КодТовара], t.[Название], k.[Название] AS [Категория],
               t.[Производитель], t.[Характеристики], t.[Сокет], t.[Чипсет],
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
        "socket": str(r[5]) if r[5] is not None else "",
        "chipset": str(r[6]) if r[6] is not None else "",
        "price": float(r[7]) if r[7] is not None else 0.0,
        "stock": int(r[8]) if r[8] is not None else 0,
    } for r in rows]


# ---------------------------------------------------------------------------
# Заказы и их состав
# ---------------------------------------------------------------------------

def get_all_orders():
    """Журнал всех заказов: INNER JOIN [Заказ] + [Покупатель]."""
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
    """Состав одного заказа: INNER JOIN [ПозицияЗаказа] + [Товар] по параметру."""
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
    """Код покупателя по почте. Параметризованный запрос (? — защита от инъекций)."""
    row = _fetch("SELECT [КодПокупателя] FROM [Покупатель] WHERE [Почта] = ?",
                 (str(email),), one=True)
    return int(row[0]) if row and row[0] is not None else None


def get_buyer_orders(buyer_id):
    """
    Заказы покупателя вместе с составом каждого.

    Основная выборка — из [Заказ]; для каждого заказа состав подтягивается
    отдельным запросом get_order_items.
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
# Проверка совместимости комплектующих
# ---------------------------------------------------------------------------

def check_compatibility(socket, chipset):
    """
    Совместимы ли процессор и материнская плата.

    Сверяем сокет процессора с сокетом платы: LGA1700 совместим только
    с LGA1700, AM5 — с AM5. В данных сокет процессора лежит в Товар.Сокет,
    сокет платы — в Товар.Чипсет.

    Возвращает словарь с полями compatible, socket, chipset и message.
    """
    cpu_socket = str(socket or '').strip().upper()
    board_chipset = str(chipset or '').strip().upper()

    if not cpu_socket or not board_chipset:
        return {"compatible": False, "socket": cpu_socket, "chipset": board_chipset,
                "message": "Не удалось определить сокет процессора или платы"}

    # Сокет платы может быть составным («LGA1700, DDR5») — берём первую часть
    board_socket = board_chipset.split(',')[0].strip()
    # Сокеты пишут то как «AM5», то как «Socket AM5»
    board_socket = board_socket.replace('SOCKET', '').strip()

    compatible = cpu_socket == board_socket
    if compatible:
        message = "Процессор и материнская плата совместимы (сокет %s)" % cpu_socket
    else:
        message = ("Несовместимо: процессор %s не подходит к плате %s"
                   % (cpu_socket, board_socket or board_chipset))
    return {"compatible": compatible, "socket": cpu_socket,
            "chipset": board_socket or board_chipset, "message": message}


def check_build_compatibility(buyer_id):
    """
    Проверить совместимость по всем заказам покупателя.

    В каждом заказе ищем процессор и материнскую плату и сверяем их сокеты.
    Возвращает список заказов с найденными парами и вердиктом.
    """
    orders = get_buyer_orders(buyer_id)
    report = []
    for order in orders:
        cpu = next((i for i in order["composition"]
                    if i["category"] == "Процессоры"), None)
        board = next((i for i in order["composition"]
                      if i["category"] == "Материнские платы"), None)
        if not cpu or not board:
            continue
        cpu_row = _fetch("SELECT [Сокет] FROM [Товар] WHERE [Название] = ?",
                         (cpu["product_name"],), one=True)
        board_row = _fetch("SELECT [Чипсет] FROM [Товар] WHERE [Название] = ?",
                           (board["product_name"],), one=True)
        result = check_compatibility(cpu_row[0] if cpu_row else '',
                                     board_row[0] if board_row else '')
        report.append({
            "order_id": order["id"],
            "cpu": cpu["product_name"],
            "board": board["product_name"],
            "compatible": result["compatible"],
            "message": result["message"],
        })
    return report


# ---------------------------------------------------------------------------
# Авторизация и регистрация покупателя
# ---------------------------------------------------------------------------

def authenticate_buyer(email, password):
    """
    Проверка учётных данных покупателя. Возвращает (код, ФИО) или None.

    Пароль лежит хешем (werkzeug, с солью), поэтому сравниваем через
    check_password_hash, а не в SQL.
    """
    row = _fetch("SELECT [КодПокупателя], [ФИО], [Пароль] FROM [Покупатель] "
                 "WHERE [Почта] = ?", (str(email),), one=True)
    if not row:
        return None
    if not check_password_hash(str(row[2] or ''), str(password)):
        return None
    return (int(row[0]), str(row[1]))


def register_buyer(fio, email, password, phone, birthday):
    """Добавить покупателя. Пароль сохраняется хешем, почта проверяется."""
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
# Оформление заказа
# ---------------------------------------------------------------------------

def create_order(buyer_id, product_id, quantity, pay_method):
    """
    Создать заказ, его позицию и списать остаток — в одной транзакции.

    Цену и остаток читаем из [Товар] (клиенту не доверяем), затем
    проверяем значения и выполняем INSERT в [Заказ], INSERT в
    [ПозицияЗаказа] и UPDATE остатка. При ошибке — rollback.
    """
    product = _fetch("SELECT [Цена], [Остаток] FROM [Товар] WHERE [КодТовара] = ?",
                     (int(product_id),), one=True)
    if not product or product[0] is None:
        raise ValueError("Товар не найден")

    unit_price = float(product[0])
    stock = int(product[1] or 0)
    quantity = int(quantity)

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
        cur.execute("""
            INSERT INTO [Заказ]
            ([КодПокупателя], [ДатаЗаказа], [СпособОплаты], [СуммаЗаказа], [СтатусЗаказа])
            VALUES (?, Date(), ?, ?, ?)
        """, (int(buyer_id), str(pay_method), total_sum, 'Оплачен'))

        # Номер только что созданного заказа этого покупателя
        cur.execute("SELECT MAX([НомерЗаказа]) FROM [Заказ] WHERE [КодПокупателя] = ?",
                    (int(buyer_id),))
        order_id = int(cur.fetchone()[0])

        cur.execute("""
            INSERT INTO [ПозицияЗаказа]
            ([НомерЗаказа], [КодТовара], [Количество], [ЦенаПозиции])
            VALUES (?, ?, ?, ?)
        """, (order_id, int(product_id), quantity, total_sum))

        # Списание остатка — отдельным курсором: на исходном после SELECT
        # Access не применяет UPDATE
        cur2 = conn.cursor()
        cur2.execute("UPDATE [Товар] SET [Остаток] = [Остаток] - ? WHERE [КодТовара] = ?",
                     (quantity, int(product_id)))
        cur2.close()

        conn.commit()
        return order_id
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def cancel_order(order_id):
    """
    Отменить заказ: вернуть проданные позиции на склад и удалить заказ.

    Всё в одной транзакции. Остаток обновляем отдельным курсором — Access
    не применяет UPDATE на курсоре после SELECT.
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


# ---------------------------------------------------------------------------
# Аналитика: агрегаты, группировки, топ-N, подзапросы
# ---------------------------------------------------------------------------

def analytics_summary():
    """Общие показатели магазина: число заказов, выручка, средний, мин. и макс. чек."""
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
    """Топ товаров по выручке: продано штук и на какую сумму (GROUP BY + TOP N)."""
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
    """Продажи по категориям (JOIN трёх таблиц + GROUP BY по категории)."""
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
    """Выручка по производителям (GROUP BY по текстовому полю + агрегаты)."""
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
    """Покупатели с суммой заказов выше средней (подзапрос + GROUP BY)."""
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
    """Распределение заказов по способам оплаты (GROUP BY + COUNT + SUM)."""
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
    """Позиции с остатком ниже порога — что пора пополнять (WHERE + ORDER BY)."""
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
    """Стоимость товарных остатков на складе (SUM по цене × остатку)."""
    row = _fetch("SELECT SUM([Цена] * [Остаток]) FROM [Товар]", one=True)
    return float(row[0] or 0) if row else 0.0


def analytics_stock_movement():
    """Движение склада: сколько каждой позиции продано (GROUP BY по товару)."""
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
    Заказы, у которых сумма в шапке не совпадает с суммой позиций.

    Коррелированный подзапрос в WHERE: для каждого заказа отдельно считается
    SUM([ЦенаПозиции]) по [ПозицияЗаказа]. На согласованных данных список пуст.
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


def get_schema_version():
    """Версия схемы из служебной таблицы _SchemaInfo."""
    try:
        row = _fetch("SELECT TOP 1 [Версия], [ДатаСоздания] FROM [_SchemaInfo]", one=True)
        if row:
            return {"version": str(row[0]), "created": str(row[1])}
    except Exception:
        pass
    return {"version": "не задана", "created": ""}


# ---------------------------------------------------------------------------
# Кэш аналитики
# ---------------------------------------------------------------------------

def _ensure_cache_table():
    """Создать таблицу кэша агрегатов, если её ещё нет."""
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
    """Пересчитать сводку и записать её в кэш."""
    _ensure_cache_table()
    s = analytics_summary()
    top = analytics_top_products(1)
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM [_AnalyticsCache]")
    for name, val in [("ВсегоЗаписей", s["total_orders"]),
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
    """Прочитать сводку из кэша; если пусто — наполнить."""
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
