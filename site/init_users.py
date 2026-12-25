import os
from datetime import datetime
import pyodbc
from werkzeug.security import generate_password_hash

DB_PATH = os.path.abspath(
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "Авиакомпания.accdb")
)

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
    conn = pyodbc.connect(f"DRIVER={{Microsoft Access Driver (*.mdb, *.accdb)}};DBQ={DB_PATH};", autocommit=True)
    try:
        cursor = conn.cursor()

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

        # добавляем недостающие колонки если таблица уже была
        cursor.execute("SELECT TOP 1 * FROM Пользователи")
        existing_cols = {col[0] for col in cursor.description}
        cursor.fetchall()
        for col_name, col_type in EXTRA_COLUMNS:
            if col_name not in existing_cols:
                cursor.execute(f"ALTER TABLE Пользователи ADD COLUMN {col_name} {col_type}")
                print("Добавлена колонка:", col_name)

        for login, password, email, role, last_name, first_name, middle_name, phone in SEED_USERS:
            cursor.execute(
                "SELECT КодПользователя FROM Пользователи WHERE Логин = ?",
                (login,),
            )
            if cursor.fetchone() is None:
                pwd_hash = generate_password_hash(password)
                cursor.execute(
                    """
                    INSERT INTO Пользователи
                        (Логин, Email, ПарольХеш, Роль, ДатаРегистрации, Фамилия, Имя, Отчество, Телефон, КодПассажира)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, NULL)
                    """,
                    (login, email.lower(), pwd_hash, role, datetime.now(), last_name, first_name, middle_name, phone),
                )
                print("Добавлен:", login)
            else:
                cursor.execute(
                    """
                    UPDATE Пользователи
                    SET Фамилия = ?, Имя = ?, Отчество = ?, Телефон = ?
                    WHERE Логин = ?
                    """,
                    (last_name, first_name, middle_name, phone, login),
                )
                print("Обновлен:", login)

        try:
            cursor.execute("CREATE UNIQUE INDEX UQ_Телефон ON Пользователи (Телефон)")
        except pyodbc.Error:
            pass

        try:
            cursor.execute(
                """
                ALTER TABLE Пользователи
                ADD CONSTRAINT FK_Пользователи_Пассажир
                FOREIGN KEY (КодПассажира) REFERENCES Пассажиры (КодПассажира)
                """
            )
        except pyodbc.Error:
            pass

        print("Готово.")
    finally:
        conn.close()


if __name__ == "__main__":
    main()
