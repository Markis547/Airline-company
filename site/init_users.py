"""Миграция таблицы Пользователи и заполнение начальных учётных записей."""
import os
from datetime import datetime
import pyodbc
from werkzeug.security import generate_password_hash

# Путь к базе данных Access
DB_PATH = os.path.abspath(
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "Авиакомпания.accdb")
)

# Начальные учётные записи:
# (логин, пароль, email, роль, фамилия, имя, отчество, телефон)
SEED_USERS = [
    ("admin", "Admin2026", "admin@volga-avia.ru", "Администратор", "Белов", "Андрей", "Николаевич", "+7 (846) 277-00-01"),
    ("user",  "User2026",  "user@mail.ru",        "Пользователь",  "Петров", "Алексей", "Игоревич",  "+7 (927) 555-12-34"),
]

EXTRA_COLUMNS = [
    ("Фамилия", "TEXT(50)"),
    ("Имя", "TEXT(50)"),
    ("Отчество", "TEXT(50)"),
    ("Телефон", "TEXT(20)"),
    ("КодПассажира", "INTEGER"),
]


def main():
    conn_str = (
        "DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={DB_PATH};"
    )
    conn = pyodbc.connect(conn_str, autocommit=True)
    try:
        cursor = conn.cursor()

        # 1. Создаём таблицу, если её ещё нет (через перебор tableType='TABLE' для надёжной работы с кириллицей)
        all_tables = {t.table_name for t in cursor.tables(tableType="TABLE")}
        if "Пользователи" not in all_tables:
            cursor.execute(
                """
                CREATE TABLE Пользователи (
                    КодПользователя COUNTER CONSTRAINT PK_Пользователи PRIMARY KEY,
                    Логин TEXT(50) NOT NULL CONSTRAINT UQ_Логин UNIQUE,
                    Email TEXT(100) NOT NULL CONSTRAINT UQ_Email UNIQUE,
                    ПарольХеш TEXT(255) NOT NULL,
                    Роль TEXT(20) NOT NULL,
                    ДатаРегистрации DATETIME NOT NULL
                )
                """
            )
            print("Создана таблица: Пользователи")
        else:
            print("Таблица Пользователи уже существует")

        # 2. Добавляем недостающие колонки (список колонок берём из SELECT TOP 1)
        cursor.execute("SELECT TOP 1 * FROM Пользователи")
        existing_cols = {col[0] for col in cursor.description}
        cursor.fetchall()
        for col_name, col_type in EXTRA_COLUMNS:
            if col_name not in existing_cols:
                cursor.execute(f"ALTER TABLE Пользователи ADD COLUMN {col_name} {col_type}")
                print(f"Добавлена колонка: {col_name} ({col_type})")
            else:
                print(f"Колонка уже есть: {col_name}")

        # 3. Заполняем/обновляем начальные учётные записи (пароль у существующих не меняем)
        for login, password, email, role, last_name, first_name, middle_name, phone in SEED_USERS:
            cursor.execute(
                "SELECT КодПользователя FROM Пользователи WHERE Логин = ?",
                (login,),
            )
            row = cursor.fetchone()
            if row is None:
                pwd_hash = generate_password_hash(password)
                if len(pwd_hash) > 255:
                    pwd_hash = generate_password_hash(password, method="pbkdf2:sha256")
                cursor.execute(
                    """
                    INSERT INTO Пользователи
                        (Логин, Email, ПарольХеш, Роль, ДатаРегистрации, Фамилия, Имя, Отчество, Телефон, КодПассажира)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)
                    """,
                    (login, email.lower(), pwd_hash, role, datetime.now(), last_name, first_name, middle_name, phone),
                )
                print(f"Добавлен пользователь: {login} ({role}), тел. {phone}")
            else:
                cursor.execute(
                    """
                    UPDATE Пользователи
                    SET Фамилия = ?, Имя = ?, Отчество = ?, Телефон = ?
                    WHERE Логин = ?
                    """,
                    (last_name, first_name, middle_name, phone, login),
                )
                print(f"Обновлены ФИО и телефон пользователя: {login} ({phone})")

        # 4. Уникальный индекс по Телефону
        try:
            cursor.execute("CREATE UNIQUE INDEX UQ_Телефон ON Пользователи (Телефон)")
            print("Создан уникальный индекс: UQ_Телефон")
        except pyodbc.Error as e:
            msg = str(e)
            if "already exists" in msg.lower() or "уже существует" in msg.lower() or "duplicate" in msg.lower():
                print("Индекс UQ_Телефон уже существует")
            else:
                raise

        # 5. Внешний ключ на таблицу Пассажиры
        try:
            cursor.execute(
                """
                ALTER TABLE Пользователи
                ADD CONSTRAINT FK_Пользователи_Пассажир
                FOREIGN KEY (КодПассажира) REFERENCES Пассажиры (КодПассажира)
                """
            )
            print("Создана связь FK_Пользователи_Пассажир -> Пассажиры")
        except pyodbc.Error as e:
            msg = str(e)
            if "already exists" in msg.lower() or "уже существует" in msg.lower():
                print("Связь FK_Пользователи_Пассажир уже существует")
            else:
                raise

        print("Миграция завершена успешно.")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
