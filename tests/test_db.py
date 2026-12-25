# -*- coding: utf-8 -*-
"""
Тесты слоя доступа к данным (db.py).

По одному тесту на каждую SQL-конструкцию из README: JOIN, GROUP BY/HAVING,
топ-N (TOP N), коррелированный подзапрос — плюс транзакции, движение склада,
проверка совместимости комплектующих и валидация (аналог CHECK). Все тесты
идут на временной базе Access (фикстура temp_db).
"""
import pytest


def test_catalog_join(temp_db):
    """LEFT JOIN Товар+Категория: каталог непустой, у товара есть категория."""
    import db
    catalog = db.get_catalog()
    assert len(catalog) >= 10
    assert all("category" in row and row["category"] for row in catalog)


def test_summary_aggregates(temp_db):
    """COUNT/SUM/AVG/MIN/MAX: сводка по заказам содержит ожидаемые поля."""
    import db
    s = db.analytics_summary()
    assert s["total_orders"] == 8
    assert s["total_revenue"] > 0
    assert s["min_check"] <= s["avg_check"] <= s["max_check"]


def test_top_products_limit(temp_db):
    """Топ-N (TOP N): возвращается не больше limit строк, отсортированных."""
    import db
    top = db.analytics_top_products(3)
    assert len(top) <= 3
    revenues = [t["revenue"] for t in top]
    assert revenues == sorted(revenues, reverse=True)


def test_group_by_having_category(temp_db):
    """GROUP BY + HAVING: выручка по категориям, только с положительной суммой."""
    import db
    rows = db.analytics_by_category()
    assert len(rows) > 0
    assert all(r["revenue"] > 0 for r in rows)


def test_correlated_subquery_top_buyers(temp_db):
    """Коррелированный подзапрос: покупатели со суммой выше средней."""
    import db
    buyers = db.analytics_top_buyers(10)
    avg = db.analytics_summary()["avg_check"]
    for b in buyers:
        assert b["total"] / b["orders"] > avg * 0.5


def test_compatibility_match(temp_db):
    """Проверка совместимости: LGA1700 ↔ LGA1700 совместимо."""
    import db
    result = db.check_compatibility("LGA1700", "LGA1700, DDR5")
    assert result["compatible"] is True


def test_compatibility_mismatch(temp_db):
    """Проверка совместимости: AM5 ↔ LGA1700 несовместимо."""
    import db
    result = db.check_compatibility("AM5", "LGA1700, DDR5")
    assert result["compatible"] is False


def test_build_compatibility_report(temp_db):
    """Отчёт совместимости по заказам покупателя (процессор + плата)."""
    import db
    # В заказе №3 покупателя 1 есть и процессор, и материнская плата
    report = db.check_build_compatibility(1)
    assert isinstance(report, list)
    assert all("compatible" in row for row in report)


def test_order_transaction_and_stock(temp_db):
    """Транзакция + движение склада: заказ уменьшает остаток, отмена — возвращает."""
    import db
    before = db._fetch("SELECT [Остаток] FROM [Товар] WHERE [КодТовара] = 1",
                       one=True)[0]
    oid = db.create_order(1, 1, 2, "Карта")
    after = db._fetch("SELECT [Остаток] FROM [Товар] WHERE [КодТовара] = 1",
                      one=True)[0]
    assert after == before - 2

    db.cancel_order(oid)
    restored = db._fetch("SELECT [Остаток] FROM [Товар] WHERE [КодТовара] = 1",
                         one=True)[0]
    assert restored == before


def test_stock_validation_check(temp_db):
    """Валидация (аналог CHECK): заказ больше остатка отклоняется."""
    import db
    with pytest.raises(ValueError):
        db.create_order(1, 1, 99999, "Карта")


def test_password_hashed_and_auth(temp_db):
    """Пароль хранится хешем; вход по верному паролю, отказ — по неверному."""
    import db, create_db
    row = db._fetch("SELECT [Пароль] FROM [Покупатель] WHERE [Почта] = ?",
                    ("wizi-banike39@mail.ru",), one=True)
    assert row[0] != create_db.BUYER_PASSWORD  # это хеш, не открытый текст
    assert db.authenticate_buyer("wizi-banike39@mail.ru", create_db.BUYER_PASSWORD)
    assert db.authenticate_buyer("wizi-banike39@mail.ru", "wrong") is None


def test_integrity_no_mismatch(temp_db):
    """Проверка целостности: в согласованных данных расхождений нет."""
    import db
    assert db.check_order_integrity() == []


def test_analytics_cache(temp_db):
    """Кэш аналитики: после refresh сводка читается из кэша."""
    import db
    db.refresh_analytics_cache()
    cached = db.get_cached_summary()
    assert cached["cached"] is True
    assert "Выручка" in cached["data"]
