# -*- coding: utf-8 -*-
"""
Создание базы данных Access для магазина компьютерных комплектующих
«PIXEL PARTS».

Запуск:  python create_db.py
Результат: файл Комплектующие.mdb рядом со скриптом.

Демо-пароль покупателей генерируется случайно и печатается в консоль —
в открытом виде он нигде в репозитории не хранится (сохраняется только хеш).
SECRET_KEY и доступ администратора пишутся в .env (не коммитится).
"""
import os
import secrets
import string
import sys

# Подключаем общий генератор баз (лежит на уровень выше, в sites\)
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from db_builder import (
    build_database, write_schema_version, dump_schema,
    counter, text, integer, currency, datetime_,
)
from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "Комплектующие.mdb")


def random_password(n=10):
    """Случайный демо-пароль (не «222» и не «admin777»)."""
    alphabet = string.ascii_letters + string.digits
    return "".join(secrets.choice(alphabet) for _ in range(n))


# Демо-пароли генерируются при каждом создании базы
BUYER_PASSWORD = random_password()
ADMIN_PASSWORD = random_password()
BUYER_HASH = generate_password_hash(BUYER_PASSWORD)


# Описание таблиц предмета «Магазин компьютерных комплектующих».
# Порядок важен: родительские таблицы создаются раньше дочерних.
TABLES = [
    # Покупатели магазина
    {
        "name": "Покупатель",
        "columns": [
            counter("КодПокупателя"),
            text("ФИО"),
            text("Почта"),
            text("Пароль"),
            text("Телефон"),
            datetime_("ДатаРождения"),
        ],
        "primary_key": "КодПокупателя",
        "indexes": [
            {"columns": ["Почта"], "unique": True, "name": "uq_pochta"},
        ],
        "rows": [
            ("Тимофеев Демьян Маркович", "wizi-banike39@mail.ru", BUYER_HASH,
             "+7 (912) 341-22-10", "1996-05-14 00:00:00"),
            ("Зайцев Матвей Савельевич", "goc-ubapayu23@mail.ru", BUYER_HASH,
             "+7 (923) 118-90-77", "1994-11-03 00:00:00"),
            ("Чумакова Ева Александровна", "kibite_wobe20@mail.ru", BUYER_HASH,
             "+7 (905) 774-31-55", "2000-02-27 00:00:00"),
            ("Абрамов Максим Максимович", "papifet-uya95@mail.ru", BUYER_HASH,
             "+7 (916) 502-66-84", "1992-09-18 00:00:00"),
            ("Орлов Егор Иванович", "jecet_ejihu55@mail.ru", BUYER_HASH,
             "+7 (964) 887-12-39", "1995-12-01 00:00:00"),
            ("Ершов Семён Маркович", "caluzo-buhu86@mail.ru", BUYER_HASH,
             "+7 (999) 233-45-61", "1998-03-09 00:00:00"),
            ("Егорова Валерия Львовна", "hive-koyago7@mail.ru", BUYER_HASH,
             "+7 (926) 401-78-23", "1997-06-25 00:00:00"),
            ("Харитонов Георгий Кириллович", "lapavas_uta91@mail.ru", BUYER_HASH,
             "+7 (903) 665-90-14", "1993-08-30 00:00:00"),
        ],
    },
    # Категории комплектующих
    {
        "name": "Категория",
        "columns": [
            counter("КодКатегории"),
            text("Название"),
            text("Описание"),
        ],
        "primary_key": "КодКатегории",
        "indexes": [
            {"columns": ["Название"], "unique": True, "name": "uq_kategoriya"},
        ],
        "rows": [
            ("Процессоры", "CPU для настольных ПК, сокеты Intel и AMD"),
            ("Видеокарты", "Дискретные GPU для игр и работы"),
            ("Материнские платы", "Платформы под разные сокеты"),
            ("Оперативная память", "Модули DDR4 и DDR5"),
            ("Накопители", "SSD и HDD для хранения данных"),
            ("Блоки питания", "БП разной мощности и сертификатов"),
            ("Охлаждение", "Кулеры и системы жидкостного охлаждения"),
        ],
    },
    # Товары (комплектующие)
    {
        "name": "Товар",
        "columns": [
            counter("КодТовара"),
            integer("КодКатегории"),
            text("Название"),
            text("Производитель"),
            text("Характеристики"),
            text("Сокет"),
            text("Чипсет"),
            currency("Цена"),
            integer("Остаток"),
        ],
        "primary_key": "КодТовара",
        "foreign_keys": [
            {"column": "КодКатегории", "ref_table": "Категория", "ref_column": "КодКатегории"},
        ],
        "indexes": [
            {"columns": ["КодКатегории"], "name": "ix_tovar_kategoriya"},
            {"columns": ["Сокет"], "name": "ix_tovar_socket"},
        ],
        # Сокет — у процессоров, Чипсет — у материнских плат.
        # Эти поля нужны проверке совместимости.
        "rows": [
            (1, "Intel Core i5-14600KF", "Intel", "14 ядер, 5.3 ГГц, LGA1700",
             "LGA1700", "", 27990.0, 18),
            (1, "AMD Ryzen 7 7800X3D", "AMD", "8 ядер, 5.0 ГГц, AM5, 3D V-Cache",
             "AM5", "", 44990.0, 12),
            (2, "GeForce RTX 4070 Super", "NVIDIA", "12 ГБ GDDR6X, 192 бит",
             "", "", 69990.0, 9),
            (2, "Radeon RX 7800 XT", "AMD", "16 ГБ GDDR6, 256 бит",
             "", "", 58990.0, 7),
            (3, "ASUS TUF B650-PLUS", "ASUS", "AM5, DDR5, PCIe 5.0",
             "", "AM5", 18990.0, 15),
            (3, "MSI MAG B760 Tomahawk", "MSI", "LGA1700, DDR5",
             "", "LGA1700", 17490.0, 14),
            (4, "Kingston Fury 32GB DDR5", "Kingston", "2x16 ГБ, 6000 МГц, CL36",
             "", "", 12990.0, 22),
            (4, "G.Skill Trident 16GB DDR4", "G.Skill", "2x8 ГБ, 3600 МГц, CL16",
             "", "", 6990.0, 30),
            (5, "Samsung 990 Pro 1TB", "Samsung", "NVMe PCIe 4.0, 7450 МБ/с",
             "", "", 14990.0, 20),
            (5, "WD Blue SN580 2TB", "WD", "NVMe PCIe 4.0, 4150 МБ/с",
             "", "", 12990.0, 16),
            (6, "be quiet! Pure Power 750W", "be quiet!", "750 Вт, 80+ Gold, модульный",
             "", "", 9990.0, 13),
            (7, "DeepCool AK620", "DeepCool", "Двухбашенный кулер, до 260 Вт",
             "", "", 6990.0, 25),
        ],
    },
    # Заказы покупателей
    {
        "name": "Заказ",
        "columns": [
            counter("НомерЗаказа"),
            integer("КодПокупателя"),
            datetime_("ДатаЗаказа"),
            text("СпособОплаты"),
            currency("СуммаЗаказа"),
            text("СтатусЗаказа"),
        ],
        "primary_key": "НомерЗаказа",
        "foreign_keys": [
            {"column": "КодПокупателя", "ref_table": "Покупатель", "ref_column": "КодПокупателя"},
        ],
        "indexes": [
            {"columns": ["КодПокупателя"], "name": "ix_order_buyer"},
            {"columns": ["ДатаЗаказа"], "name": "ix_order_date"},
        ],
        "rows": [
            (1, "2026-05-10 00:00:00", "Карта", 97980.0, "Оплачен"),
            (2, "2026-05-12 00:00:00", "Наличные", 18990.0, "Оплачен"),
            (3, "2026-06-01 00:00:00", "Карта", 69960.0, "Доставлен"),
            (4, "2026-06-15 00:00:00", "СБП", 32970.0, "Оплачен"),
            (5, "2026-07-02 00:00:00", "Карта", 44990.0, "Доставлен"),
            (1, "2026-08-05 00:00:00", "Наличные", 27990.0, "Оплачен"),
            (6, "2026-08-20 00:00:00", "Карта", 25980.0, "Доставлен"),
            (7, "2026-09-01 00:00:00", "СБП", 58990.0, "Оплачен"),
        ],
    },
    # Позиции заказов (состав заказа)
    {
        "name": "ПозицияЗаказа",
        "columns": [
            counter("КодПозиции"),
            integer("НомерЗаказа"),
            integer("КодТовара"),
            integer("Количество"),
            currency("ЦенаПозиции"),
        ],
        "primary_key": "КодПозиции",
        "foreign_keys": [
            {"column": "НомерЗаказа", "ref_table": "Заказ", "ref_column": "НомерЗаказа"},
            {"column": "КодТовара", "ref_table": "Товар", "ref_column": "КодТовара"},
        ],
        "indexes": [
            {"columns": ["НомерЗаказа"], "name": "ix_item_order"},
            {"columns": ["КодТовара"], "name": "ix_item_product"},
        ],
        "rows": [
            (1, 1, 1, 27990.0),
            (1, 3, 1, 69990.0),
            (2, 5, 1, 18990.0),
            (3, 1, 1, 27990.0),
            (3, 5, 1, 18990.0),
            (3, 7, 1, 12990.0),
            (3, 11, 1, 9990.0),
            (4, 5, 1, 18990.0),
            (4, 8, 1, 6990.0),
            (4, 12, 1, 6990.0),
            (5, 2, 1, 44990.0),
            (6, 1, 1, 27990.0),
            (7, 5, 1, 18990.0),
            (7, 12, 1, 6990.0),
            (8, 4, 1, 58990.0),
        ],
    },
]


if __name__ == "__main__":
    build_database(DB_PATH, TABLES)
    # Версия схемы — в служебной таблице _SchemaInfo
    write_schema_version(DB_PATH)
    # Снимок схемы (таблицы, колонки, индексы, число строк)
    dump_schema(DB_PATH, os.path.join(BASE_DIR, "schema_report.txt"))

    # Демо-доступы показываем в консоли, в репозитории их нет
    print("База создана:", DB_PATH)
    print("-" * 50)
    print("ДЕМО-ДОСТУПЫ (сохраните, больше не покажутся):")
    print("  Покупатель : wizi-banike39@mail.ru /", BUYER_PASSWORD)
    print("  Админ      : admin@pixelparts.ru  /", ADMIN_PASSWORD)
    print("-" * 50)

    # Записываем конфигурацию в .env (локально, не коммитится)
    env_path = os.path.join(BASE_DIR, ".env")
    with open(env_path, "w", encoding="utf-8", newline="\n") as f:
        f.write("# Локальная конфигурация (не коммитится). Сгенерировано create_db.py\n")
        f.write("SECRET_KEY=" + secrets.token_hex(16) + "\n")
        f.write("ADMIN_EMAIL=admin@pixelparts.ru\n")
        f.write("ADMIN_PASSWORD=" + ADMIN_PASSWORD + "\n")
        f.write("DB_PATH=Комплектующие.mdb\n")
    print("Конфигурация записана в .env (не коммитится)")
