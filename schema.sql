-- ============================================================================
-- PIXEL PARTS — эталонная схема БД (PostgreSQL)
--
-- Проект работает на Microsoft Access (файл Комплектующие.mdb); эта схема
-- показывает ту же модель в продакшн-СУБД с CHECK, UNIQUE и индексами,
-- которых не хватает в Access-версии.
--
-- Версия схемы: 1.0.0
-- ============================================================================

CREATE TABLE Покупатель (
    КодПокупателя  SERIAL       PRIMARY KEY,
    ФИО            VARCHAR(255) NOT NULL,
    Почта          VARCHAR(255) NOT NULL UNIQUE,       -- уникальность
    Пароль         VARCHAR(255) NOT NULL,              -- хранится ХЕШ
    Телефон        VARCHAR(32),
    ДатаРождения   DATE
);

CREATE TABLE Категория (
    КодКатегории  SERIAL       PRIMARY KEY,
    Название      VARCHAR(100) NOT NULL UNIQUE,
    Описание      VARCHAR(500)
);

CREATE TABLE Товар (
    КодТовара      SERIAL        PRIMARY KEY,
    КодКатегории   INTEGER       NOT NULL REFERENCES Категория(КодКатегории),
    Название       VARCHAR(255)  NOT NULL,
    Производитель  VARCHAR(100),
    Характеристики VARCHAR(500),
    Цена           NUMERIC(12,2) NOT NULL CHECK (Цена > 0),      -- CHECK
    Остаток        INTEGER       NOT NULL CHECK (Остаток >= 0)   -- CHECK
);

CREATE TABLE Заказ (
    НомерЗаказа    SERIAL        PRIMARY KEY,
    КодПокупателя  INTEGER       NOT NULL REFERENCES Покупатель(КодПокупателя),
    ДатаЗаказа     DATE          NOT NULL DEFAULT CURRENT_DATE,
    СпособОплаты   VARCHAR(50),
    СуммаЗаказа    NUMERIC(12,2) NOT NULL CHECK (СуммаЗаказа >= 0),
    СтатусЗаказа   VARCHAR(50)
);

CREATE TABLE ПозицияЗаказа (
    КодПозиции   SERIAL        PRIMARY KEY,
    НомерЗаказа  INTEGER       NOT NULL REFERENCES Заказ(НомерЗаказа) ON DELETE CASCADE,
    КодТовара    INTEGER       NOT NULL REFERENCES Товар(КодТовара),
    Количество   INTEGER       NOT NULL CHECK (Количество > 0),
    ЦенаПозиции  NUMERIC(12,2) NOT NULL CHECK (ЦенаПозиции >= 0)
);

CREATE INDEX ix_order_buyer       ON Заказ(КодПокупателя);
CREATE INDEX ix_order_date        ON Заказ(ДатаЗаказа);
CREATE INDEX ix_item_order        ON ПозицияЗаказа(НомерЗаказа);
CREATE INDEX ix_item_product      ON ПозицияЗаказа(КодТовара);
CREATE INDEX ix_tovar_kategoriya  ON Товар(КодКатегории);
CREATE INDEX ix_tovar_vendor      ON Товар(Производитель);

-- Что даёт эталон против Access-версии:
--   • CHECK (Цена>0, Остаток>=0, Количество>0) — в самой схеме;
--   • UNIQUE (Почта, Название категории);
--   • SERIAL/NUMERIC вместо COUNTER/CURRENCY; ON DELETE CASCADE;
--   • серверные транзакции, права пользователей БД, репликация, бэкапы.
