# -*- coding: utf-8 -*-
"""
Общие фикстуры pytest.

Тесты работают на временной базе Access (.mdb), а не на боевой: фикстура
собирает базу во временной папке (tmp_path) тем же описанием схемы, что и
create_db.py, и подменяет db.DB_PATH и db.CONN_STR на временный файл.
Так тесты не портят рабочие данные и не зависят от уже сделанных вручную
изменений.
"""
import os
import sys

import pytest

# Корень проекта — в sys.path, чтобы импортировать app/db/config
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import create_db as cd  # noqa: E402  (нужны TABLES и функции сборки)
import db as dbmod  # noqa: E402


@pytest.fixture()
def temp_db(tmp_path, monkeypatch):
    """
    Собрать временную базу тем же описанием схемы, что и боевая.

    База создаётся во временной папке (tmp_path) из TABLES модуля
    create_db — поэтому демо-пароль, сгенерированный при импорте, совпадает
    с хешем в тестовой базе, а боевой .mdb не трогается.
    """
    db_file = str(tmp_path / "test.mdb")

    from db_builder import build_database, write_schema_version
    build_database(db_file, cd.TABLES)
    write_schema_version(db_file)

    # Подменяем и путь, и строку подключения на временный файл
    monkeypatch.setattr(dbmod, "DB_PATH", db_file)
    monkeypatch.setattr(
        dbmod, "CONN_STR",
        f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={db_file};")
    yield db_file


@pytest.fixture()
def client(temp_db, monkeypatch):
    """Flask-клиент поверх временной базы."""
    import app as appmod
    appmod.app.config["TESTING"] = True
    # Подставляем временную базу в слой данных
    monkeypatch.setattr(appmod.db, "DB_PATH", temp_db)
    monkeypatch.setattr(
        appmod.db, "CONN_STR",
        f"Driver={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={temp_db};")
    return appmod.app.test_client()
