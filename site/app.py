import atexit
import math
import os
import re
import threading
from datetime import datetime, date, timedelta
from functools import wraps

import pyodbc
from flask import Flask, render_template, request, abort, session, redirect, url_for, flash
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "volga-avia-student-project-secret-key-2026")

# Путь к базе данных Access (лежит на уровень выше папки site)
DB_PATH = os.path.abspath(
    os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "Авиакомпания.accdb")
)

# Одно общее подключение к БД ускоряет работу сайта:
# драйвер MS Access долго освобождает соединение при каждом закрытии.
_conn = None
_db_lock = threading.Lock()

LOGIN_RE = re.compile(r"^[A-Za-z0-9_]+$")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
LETTER_RE = re.compile(r"[A-Za-zА-Яа-яЁё]")
DIGIT_RE = re.compile(r"\d")
NAME_RE = re.compile(r"^[А-Яа-яЁё]+(-[А-Яа-яЁё]+)?$")
PASS_SERIES_RE = re.compile(r"^\d{4}$")
PASS_NUMBER_RE = re.compile(r"^\d{6}$")


def get_connection():
    """Возвращает открытое соединение с базой данных Microsoft Access."""
    global _conn
    if _conn is None:
        conn_str = (
            "DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
            f"DBQ={DB_PATH};"
        )
        _conn = pyodbc.connect(conn_str)
    return _conn


def close_connection():
    """Закрывает соединение с базой при остановке сервера."""
    global _conn
    if _conn is not None:
        try:
            _conn.close()
        except Exception:
            pass
        _conn = None


atexit.register(close_connection)


def query(sql, params=()):
    """Выполняет SELECT-запрос и возвращает список словарей (по строкам)."""
    with _db_lock:
        for attempt in range(2):
            try:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute(sql, params)
                columns = [col[0] for col in cursor.description]
                rows = [dict(zip(columns, row)) for row in cursor.fetchall()]
                cursor.close()
                return rows
            except pyodbc.Error:
                close_connection()
                if attempt == 1:
                    raise


def execute(sql, params=()):
    """Выполняет запрос на изменение данных (INSERT/UPDATE/DELETE)."""
    with _db_lock:
        for attempt in range(2):
            try:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute(sql, params)
                conn.commit()
                cursor.close()
                return
            except pyodbc.Error:
                close_connection()
                if attempt == 1:
                    raise


def execute_insert(sql, params=()):
    """Выполняет INSERT и возвращает сгенерированный ID (COUNTER) новой записи."""
    with _db_lock:
        for attempt in range(2):
            try:
                conn = get_connection()
                cursor = conn.cursor()
                cursor.execute(sql, params)
                cursor.execute("SELECT @@IDENTITY")
                new_id = cursor.fetchone()[0]
                conn.commit()
                cursor.close()
                return int(new_id)
            except pyodbc.Error:
                close_connection()
                if attempt == 1:
                    raise


def hash_password(password):
    """Хэширует пароль для безопасного хранения в БД."""
    pwd_hash = generate_password_hash(password)
    if len(pwd_hash) > 255:
        pwd_hash = generate_password_hash(password, method="pbkdf2:sha256")
    return pwd_hash


def normalize_phone(raw, mobile_only=True):
    """Приводит российский номер телефона к формату +7 (XXX) XXX-XX-XX.
    При регистрации (mobile_only=True) разрешены только мобильные номера (79...).
    При входе (mobile_only=False) допускаются и городские номера (например, +7 (846)...).
    """
    digits = re.sub(r"\D", "", raw or "")
    if len(digits) == 11 and digits[0] == "8":
        digits = "7" + digits[1:]
    elif len(digits) == 10 and digits[0] == "9":
        digits = "7" + digits
    if len(digits) == 11 and digits[0] == "7":
        if mobile_only and not digits.startswith("79"):
            return None
        return f"+7 ({digits[1:4]}) {digits[4:7]}-{digits[7:9]}-{digits[9:11]}"
    return None


def safe_next_url(value):
    """Разрешает перенаправление только на внутренние пути сайта."""
    if value and value.startswith("/") and not value.startswith("//"):
        return value
    return ""


def is_purchasable(flight):
    """Проверяет, открыта ли продажа билетов на рейс."""
    if not flight:
        return False
    dep = flight.get("ДатаВылета")
    return flight.get("Статус") == "По расписанию" and dep is not None and dep > datetime.now()


def can_cancel_ticket(ticket):
    """Проверяет, можно ли отменить билет (статус «Оплачен», рейс не завершён/не отменён и до вылета >= 48 часов)."""
    if not ticket or ticket.get("Статус") != "Оплачен":
        return False
    if ticket.get("СтатусРейса") in ("Выполнен", "Отменён"):
        return False
    dep = ticket.get("ДатаВылета")
    if dep is None:
        return False
    return (dep - datetime.now()) >= timedelta(hours=48)


def is_past_flight(ticket):
    """Проверяет, наступило ли уже время вылета."""
    dep = ticket.get("ДатаВылета") if ticket else None
    return dep is not None and dep <= datetime.now()


def compute_prices(base_price):
    """Возвращает цены для классов Эконом и Бизнес (округлены до 10 руб.)."""
    base = float(base_price)
    economy = int(round(base / 10.0) * 10)
    business = int(round((base * 2.5) / 10.0) * 10)
    return {"Эконом": economy, "Бизнес": business}


def build_seats(total_seats, biz_seats, taken_seats):
    """Формирует списки свободных мест и множества всех мест по классам."""
    biz_all = []
    biz_rows = math.ceil(biz_seats / 4) if biz_seats > 0 else 0
    for row in range(1, biz_rows + 1):
        for letter in ("A", "C", "D", "F"):
            if len(biz_all) >= biz_seats:
                break
            biz_all.append(f"{row}{letter}")

    eco_count = max(0, total_seats - biz_seats)
    eco_all = []
    row = 4
    while len(eco_all) < eco_count:
        for letter in ("A", "B", "C", "D", "E", "F"):
            if len(eco_all) >= eco_count:
                break
            eco_all.append(f"{row}{letter}")
        row += 1

    biz_free = [s for s in biz_all if s not in taken_seats]
    eco_free = [s for s in eco_all if s not in taken_seats]
    return biz_free, eco_free, set(biz_all), set(eco_all)


def validate_registration(last_name, first_name, middle_name, phone_raw, email, login, password, password2):
    """Проверяет данные формы регистрации и возвращает (errors, normalized_phone)."""
    errors = {}

    # Проверка фамилии
    if not last_name:
        errors["last_name"] = "Введите фамилию."
    elif len(last_name) < 2 or len(last_name) > 50:
        errors["last_name"] = "Фамилия должна быть длиной от 2 до 50 символов."
    elif not NAME_RE.match(last_name):
        errors["last_name"] = "Используйте только русские буквы."

    # Проверка имени
    if not first_name:
        errors["first_name"] = "Введите имя."
    elif len(first_name) < 2 or len(first_name) > 50:
        errors["first_name"] = "Имя должно быть длиной от 2 до 50 символов."
    elif not NAME_RE.match(first_name):
        errors["first_name"] = "Используйте только русские буквы."

    # Проверка отчества (необязательное поле)
    if middle_name:
        if len(middle_name) < 2 or len(middle_name) > 50:
            errors["middle_name"] = "Отчество должно быть длиной от 2 до 50 символов."
        elif not NAME_RE.match(middle_name):
            errors["middle_name"] = "Используйте только русские буквы."

    # Проверка номера телефона
    norm_phone = None
    if not phone_raw:
        errors["phone"] = "Введите номер телефона."
    else:
        norm_phone = normalize_phone(phone_raw)
        if not norm_phone:
            errors["phone"] = "Введите номер в формате +7 (9XX) XXX-XX-XX."
        else:
            existing = query("SELECT КодПользователя FROM Пользователи WHERE Телефон = ?", (norm_phone,))
            if existing:
                errors["phone"] = "Пользователь с таким номером уже зарегистрирован."

    # Проверка логина
    if not login:
        errors["login"] = "Введите логин."
    elif len(login) < 3 or len(login) > 20:
        errors["login"] = "Логин должен быть длиной от 3 до 20 символов."
    elif not LOGIN_RE.match(login):
        errors["login"] = "Логин может содержать только латинские буквы, цифры и знак _."
    else:
        existing = query("SELECT КодПользователя FROM Пользователи WHERE Логин = ?", (login,))
        if existing:
            errors["login"] = "Этот логин уже занят."

    # Проверка email
    if not email:
        errors["email"] = "Введите email."
    elif len(email) > 100:
        errors["email"] = "Email не должен быть длиннее 100 символов."
    elif not EMAIL_RE.match(email):
        errors["email"] = "Укажите корректный адрес email."
    else:
        existing = query("SELECT КодПользователя FROM Пользователи WHERE Email = ?", (email,))
        if existing:
            errors["email"] = "Этот email уже занят."

    # Проверка пароля
    if not password:
        errors["password"] = "Введите пароль."
    elif len(password) < 8 or len(password) > 64:
        errors["password"] = "Пароль должен быть длиной от 8 до 64 символов."
    elif not LETTER_RE.search(password) or not DIGIT_RE.search(password):
        errors["password"] = "Пароль должен содержать хотя бы одну букву и одну цифру."

    # Проверка подтверждения пароля
    if not password2:
        errors["password2"] = "Повторите пароль."
    elif password != password2:
        errors["password2"] = "Пароли не совпадают."

    return errors, norm_phone


# Декораторы для проверки прав доступа
def login_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            flash("Войдите, чтобы открыть эту страницу.", "error")
            return redirect(url_for("login", next=request.path))
        return view_func(*args, **kwargs)
    return wrapped


def admin_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            flash("Войдите, чтобы открыть эту страницу.", "error")
            return redirect(url_for("login", next=request.path))
        if session.get("role") != "Администратор":
            abort(403)
        return view_func(*args, **kwargs)
    return wrapped


# Передаём данные текущего пользователя во все шаблоны
@app.context_processor
def inject_user():
    if "user_id" in session:
        current_user = {
            "login": session.get("login"),
            "role": session.get("role"),
        }
        is_admin = current_user["role"] == "Администратор"
    else:
        current_user = None
        is_admin = False
    return {"current_user": current_user, "is_admin": is_admin}


# Фильтры для аккуратного вывода данных в шаблонах
@app.template_filter("date")
def format_date(value):
    if value is None:
        return ""
    return value.strftime("%d.%m.%Y %H:%M")


@app.template_filter("money")
def format_money(value):
    if value is None:
        return "—"
    return "{:,.0f}".format(float(value)).replace(",", " ") + " ₽"


@app.template_filter("minutes")
def format_minutes(value):
    if value is None:
        return "—"
    total = int(value)
    hours = total // 60
    mins = total % 60
    if hours and mins:
        return f"{hours} ч {mins} мин"
    if hours:
        return f"{hours} ч"
    return f"{mins} мин"


def get_cities():
    """Возвращает списки городов вылета и прилёта для выпадающих списков."""
    from_rows = query("SELECT DISTINCT ГородВылета FROM Расписание_рейсов ORDER BY ГородВылета")
    to_rows = query("SELECT DISTINCT ГородПрилета FROM Расписание_рейсов ORDER BY ГородПрилета")
    from_cities = [row["ГородВылета"] for row in from_rows]
    to_cities = [row["ГородПрилета"] for row in to_rows]
    return from_cities, to_cities


def status_class(status):
    """Возвращает имя CSS-класса для статуса рейса."""
    mapping = {
        "Выполнен": "status-done",
        "Задержан": "status-delayed",
        "Отменён": "status-cancelled",
        "По расписанию": "status-scheduled",
    }
    return mapping.get(status, "")


# Делаем вспомогательные функции доступными во всех шаблонах
app.jinja_env.globals["status_class"] = status_class
app.jinja_env.globals["is_purchasable"] = is_purchasable
app.jinja_env.globals["can_cancel_ticket"] = can_cancel_ticket
app.jinja_env.globals["is_past_flight"] = is_past_flight


@app.route("/")
def index():
    from_cities, to_cities = get_cities()
    upcoming = query(
        "SELECT TOP 3 * FROM Расписание_рейсов WHERE ДатаВылета >= Now() ORDER BY ДатаВылета"
    )
    return render_template(
        "index.html",
        from_cities=from_cities,
        to_cities=to_cities,
        upcoming=upcoming,
    )


@app.route("/schedule")
def schedule():
    from_city = request.args.get("from", "").strip()
    to_city = request.args.get("to", "").strip()
    from_cities, to_cities = get_cities()

    sql = "SELECT * FROM Расписание_рейсов"
    conditions = []
    params = []

    if from_city:
        conditions.append("ГородВылета = ?")
        params.append(from_city)
    if to_city:
        conditions.append("ГородПрилета = ?")
        params.append(to_city)

    if conditions:
        sql += " WHERE " + " AND ".join(conditions)
    sql += " ORDER BY ДатаВылета"

    flights = query(sql, params)
    return render_template(
        "schedule.html",
        flights=flights,
        from_cities=from_cities,
        to_cities=to_cities,
        selected_from=from_city,
        selected_to=to_city,
    )


@app.route("/flight/<int:flight_id>")
def flight_detail(flight_id):
    rows = query("SELECT * FROM Расписание_рейсов WHERE КодРейса = ?", (flight_id,))
    if not rows:
        abort(404)
    flight = rows[0]

    is_admin = session.get("role") == "Администратор"
    if is_admin:
        passengers = query(
            "SELECT * FROM Билеты_пассажиров WHERE КодРейса = ? ORDER BY НомерМеста",
            (flight_id,),
        )
        crew = query(
            "SELECT * FROM Экипаж_рейсов WHERE КодРейса = ?",
            (flight_id,),
        )
    else:
        passengers = []
        crew = []

    return render_template(
        "flight.html",
        flight=flight,
        passengers=passengers,
        crew=crew,
        is_admin=is_admin,
    )


@app.route("/buy/<int:flight_id>", methods=["GET", "POST"])
def buy_ticket(flight_id):
    # Гостя сразу отправляем на регистрацию по номеру телефона
    if "user_id" not in session:
        flash(
            "Чтобы купить билет, необходимо зарегистрироваться по номеру телефона или войти в аккаунт.",
            "error",
        )
        return redirect(url_for("register", next=request.path))

    flight_rows = query("SELECT * FROM Расписание_рейсов WHERE КодРейса = ?", (flight_id,))
    if not flight_rows:
        abort(404)
    flight = flight_rows[0]

    if not is_purchasable(flight):
        flash("Продажа билетов на этот рейс закрыта.", "error")
        return redirect(url_for("flight_detail", flight_id=flight_id))

    user_rows = query(
        "SELECT Фамилия, Имя, Отчество, Телефон, Email, КодПассажира FROM Пользователи WHERE КодПользователя = ?",
        (session["user_id"],),
    )
    if not user_rows:
        session.clear()
        flash("Учётная запись не найдена. Войдите снова.", "error")
        return redirect(url_for("login", next=request.path))
    user = user_rows[0]

    plane_rows = query(
        """
        SELECT с.КоличествоМест, с.МестБизнес
        FROM Рейсы AS р INNER JOIN Самолеты AS с ON р.КодСамолета = с.КодСамолета
        WHERE р.КодРейса = ?
        """,
        (flight_id,),
    )
    total_seats = int(plane_rows[0]["КоличествоМест"])
    biz_seats = int(plane_rows[0]["МестБизнес"])

    taken_rows = query("SELECT НомерМеста FROM Билеты WHERE КодРейса = ?", (flight_id,))
    taken_seats = {r["НомерМеста"] for r in taken_rows}
    biz_free, eco_free, biz_all, eco_all = build_seats(total_seats, biz_seats, taken_seats)
    prices = compute_prices(flight["БазоваяЦена"])

    needs_passport = user["КодПассажира"] is None
    errors = {}
    form_data = {
        "cls": "Эконом",
        "seat": eco_free[0] if eco_free else (biz_free[0] if biz_free else ""),
        "pass_series": "",
        "pass_number": "",
        "birth_date": "",
        "gender": "",
        "agree": False,
    }

    if request.method == "POST":
        cls_val = request.form.get("cls", "").strip()
        seat_val = request.form.get("seat", "").strip().upper()
        pass_series = request.form.get("pass_series", "").strip()
        pass_number = request.form.get("pass_number", "").strip()
        birth_str = request.form.get("birth_date", "").strip()
        gender_val = request.form.get("gender", "").strip()
        agree_val = request.form.get("agree") == "on"

        form_data = {
            "cls": cls_val,
            "seat": seat_val,
            "pass_series": pass_series,
            "pass_number": pass_number,
            "birth_date": birth_str,
            "gender": gender_val,
            "agree": agree_val,
        }

        # Проверка, нет ли уже оплаченного билета у этого пассажира на этот рейс
        if not needs_passport:
            existing_ticket = query(
                "SELECT КодБилета FROM Билеты WHERE КодРейса = ? AND КодПассажира = ? AND Статус = 'Оплачен'",
                (flight_id, user["КодПассажира"]),
            )
            if existing_ticket:
                errors["common"] = "У вас уже есть билет на этот рейс."

        # Проверка класса обслуживания
        if cls_val not in ("Эконом", "Бизнес"):
            errors["cls"] = "Выберите корректный класс обслуживания."

        # Проверка места
        if not seat_val:
            errors["seat"] = "Выберите место."
        elif seat_val in taken_seats:
            errors["seat"] = "Выбранное место уже занято."
        elif cls_val == "Бизнес" and seat_val not in biz_all:
            errors["seat"] = "Выбранное место не соответствует классу."
        elif cls_val == "Эконом" and seat_val not in eco_all:
            errors["seat"] = "Выбранное место не соответствует классу."

        # Проверка согласия с правилами
        if not agree_val:
            errors["agree"] = "Необходимо согласиться с правилами перевозки."

        # Проверка паспортных данных (если заполняются впервые)
        birth_dt = None
        if needs_passport:
            if not PASS_SERIES_RE.match(pass_series):
                errors["pass_series"] = "Серия паспорта должна состоять из 4 цифр."
            if not PASS_NUMBER_RE.match(pass_number):
                errors["pass_number"] = "Номер паспорта должен состоять из 6 цифр."
            if "pass_series" not in errors and "pass_number" not in errors:
                dup = query(
                    "SELECT КодПассажира FROM Пассажиры WHERE СерияПаспорта = ? AND НомерПаспорта = ?",
                    (pass_series, pass_number),
                )
                if dup:
                    errors["pass_number"] = "Пассажир с таким паспортом уже существует в базе."

            if not birth_str:
                errors["birth_date"] = "Укажите дату рождения."
            else:
                try:
                    birth_dt = datetime.strptime(birth_str, "%Y-%m-%d")
                    today = date.today()
                    bday = birth_dt.date()
                    if bday > today:
                        errors["birth_date"] = "Дата рождения не может быть в будущем."
                    else:
                        age = today.year - bday.year - ((today.month, today.day) < (bday.month, bday.day))
                        if age < 14 or age > 110:
                            errors["birth_date"] = "Возраст пассажира должен быть от 14 до 110 лет."
                except ValueError:
                    errors["birth_date"] = "Неверный формат даты рождения."

            if gender_val not in ("М", "Ж"):
                errors["gender"] = "Выберите пол."

        if not errors:
            passenger_id = user["КодПассажира"]
            if needs_passport:
                passenger_id = execute_insert(
                    """
                    INSERT INTO Пассажиры
                        (Фамилия, Имя, Отчество, ДатаРождения, Пол, СерияПаспорта, НомерПаспорта, Телефон, Email)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        user["Фамилия"],
                        user["Имя"],
                        user["Отчество"] or None,
                        birth_dt,
                        gender_val,
                        pass_series,
                        pass_number,
                        user["Телефон"],
                        user["Email"],
                    ),
                )
                execute(
                    "UPDATE Пользователи SET КодПассажира = ? WHERE КодПользователя = ?",
                    (passenger_id, session["user_id"]),
                )

            ticket_price = prices[cls_val]
            execute(
                """
                INSERT INTO Билеты
                    (КодРейса, КодПассажира, НомерМеста, Класс, Цена, ДатаПокупки, Статус)
                VALUES (?, ?, ?, ?, ?, ?, 'Оплачен')
                """,
                (flight_id, passenger_id, seat_val, cls_val, ticket_price, datetime.now()),
            )
            flash(
                f"Билет успешно оплачен! Рейс {flight['НомерРейса']}, место {seat_val}.",
                "success",
            )
            return redirect(url_for("my_tickets"))

    return render_template(
        "buy.html",
        flight=flight,
        user=user,
        needs_passport=needs_passport,
        biz_free=biz_free,
        eco_free=eco_free,
        prices=prices,
        errors=errors,
        form_data=form_data,
    )


@app.route("/my-tickets")
@login_required
def my_tickets():
    user_rows = query(
        "SELECT КодПассажира FROM Пользователи WHERE КодПользователя = ?",
        (session["user_id"],),
    )
    if not user_rows:
        session.clear()
        flash("Учётная запись не найдена. Войдите снова.", "error")
        return redirect(url_for("login"))

    passenger_id = user_rows[0]["КодПассажира"]
    if passenger_id is None:
        tickets = []
    else:
        tickets = query(
            """
            SELECT бп.*, р.Статус AS СтатусРейса
            FROM Билеты_пассажиров AS бп INNER JOIN Рейсы AS р ON бп.КодРейса = р.КодРейса
            WHERE бп.КодБилета IN (SELECT КодБилета FROM Билеты WHERE КодПассажира = ?)
            ORDER BY бп.ДатаВылета DESC
            """,
            (passenger_id,),
        )
    return render_template("my_tickets.html", tickets=tickets)


@app.route("/my-tickets/<int:ticket_id>/cancel", methods=["POST"])
@login_required
def cancel_ticket(ticket_id):
    """Отмена (возврат) билета пользователем, если до вылета осталось >= 48 часов."""
    user_rows = query(
        "SELECT КодПассажира FROM Пользователи WHERE КодПользователя = ?",
        (session["user_id"],),
    )
    if not user_rows:
        session.clear()
        flash("Учётная запись не найдена. Войдите снова.", "error")
        return redirect(url_for("login"))

    passenger_id = user_rows[0]["КодПассажира"]
    if passenger_id is None:
        abort(403)

    rows = query(
        """
        SELECT б.КодБилета, б.КодПассажира, б.Статус, б.НомерМеста,
               р.ДатаВылета, р.Статус AS СтатусРейса, м.НомерРейса
        FROM (Билеты AS б INNER JOIN Рейсы AS р ON б.КодРейса = р.КодРейса)
        INNER JOIN Маршруты AS м ON р.КодМаршрута = м.КодМаршрута
        WHERE б.КодБилета = ?
        """,
        (ticket_id,),
    )
    if not rows:
        abort(404)

    ticket = rows[0]
    if ticket["КодПассажира"] != passenger_id:
        abort(403)

    if ticket["Статус"] != "Оплачен":
        flash("Этот билет уже отменён (возврат оформлен).", "error")
        return redirect(url_for("my_tickets"))

    if ticket["СтатусРейса"] in ("Выполнен", "Отменён"):
        flash("Отменить билет на этот рейс нельзя.", "error")
        return redirect(url_for("my_tickets"))

    if (ticket["ДатаВылета"] - datetime.now()) < timedelta(hours=48):
        flash("Отменить билет нельзя: до вылета осталось менее 48 часов.", "error")
        return redirect(url_for("my_tickets"))

    execute("UPDATE Билеты SET Статус = 'Возврат' WHERE КодБилета = ?", (ticket_id,))
    flash(
        f"Билет на рейс {ticket['НомерРейса']} (место {ticket['НомерМеста']}) отменён. Оформлен возврат.",
        "success",
    )
    return redirect(url_for("my_tickets"))


@app.route("/fleet")
def fleet():
    planes = query("SELECT * FROM Флот_и_рейсы")
    return render_template("fleet.html", planes=planes)


@app.route("/stats")
@admin_required
def stats():
    rows = query("SELECT * FROM Выручка_по_маршрутам")
    total_tickets = sum(int(row["ПроданоБилетов"]) for row in rows)
    total_revenue = sum(float(row["Выручка"]) for row in rows)
    return render_template(
        "stats.html",
        rows=rows,
        total_tickets=total_tickets,
        total_revenue=total_revenue,
    )


@app.route("/register", methods=["GET", "POST"])
def register():
    if "user_id" in session:
        return redirect(url_for("index"))

    errors = {}
    next_url = safe_next_url(request.args.get("next", "") or request.form.get("next", ""))
    form_data = {
        "last_name": "",
        "first_name": "",
        "middle_name": "",
        "phone": "",
        "email": "",
        "login": "",
    }

    if request.method == "POST":
        last_name = request.form.get("last_name", "").strip()
        first_name = request.form.get("first_name", "").strip()
        middle_name = request.form.get("middle_name", "").strip()
        phone_raw = request.form.get("phone", "").strip()
        email_val = request.form.get("email", "").strip().lower()
        login_val = request.form.get("login", "").strip()
        password = request.form.get("password", "")
        password2 = request.form.get("password2", "")

        form_data = {
            "last_name": last_name,
            "first_name": first_name,
            "middle_name": middle_name,
            "phone": phone_raw,
            "email": email_val,
            "login": login_val,
        }

        errors, norm_phone = validate_registration(
            last_name, first_name, middle_name, phone_raw, email_val, login_val, password, password2
        )
        if not errors:
            user_id = execute_insert(
                """
                INSERT INTO Пользователи
                    (Логин, Email, ПарольХеш, Роль, ДатаРегистрации, Фамилия, Имя, Отчество, Телефон, КодПассажира)
                VALUES (?, ?, ?, 'Пользователь', ?, ?, ?, ?, ?, NULL)
                """,
                (
                    login_val,
                    email_val,
                    hash_password(password),
                    datetime.now(),
                    last_name,
                    first_name,
                    middle_name or None,
                    norm_phone,
                ),
            )
            session.clear()
            session["user_id"] = user_id
            session["login"] = login_val
            session["role"] = "Пользователь"
            flash(f"Регистрация прошла успешно. Добро пожаловать, {first_name}!", "success")
            return redirect(next_url or url_for("index"))

    return render_template(
        "register.html",
        errors=errors,
        form_data=form_data,
        next_url=next_url,
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    if "user_id" in session:
        return redirect(url_for("index"))

    error = None
    login_val = ""
    next_url = safe_next_url(request.args.get("next", "") or request.form.get("next", ""))

    if request.method == "POST":
        login_val = request.form.get("login", "").strip()
        password = request.form.get("password", "")

        if not login_val or not password:
            error = "Введите логин или номер телефона и пароль."
        else:
            rows = query(
                "SELECT КодПользователя, Логин, ПарольХеш, Роль FROM Пользователи WHERE Логин = ?",
                (login_val,),
            )
            if not rows:
                norm_phone = normalize_phone(login_val, mobile_only=False)
                if norm_phone:
                    rows = query(
                        "SELECT КодПользователя, Логин, ПарольХеш, Роль FROM Пользователи WHERE Телефон = ?",
                        (norm_phone,),
                    )

            if not rows or not check_password_hash(rows[0]["ПарольХеш"], password):
                error = "Неверный логин/телефон или пароль."
            else:
                user = rows[0]
                session.clear()
                session["user_id"] = user["КодПользователя"]
                session["login"] = user["Логин"]
                session["role"] = user["Роль"]
                flash(f"Добро пожаловать, {user['Логин']}!", "success")
                return redirect(next_url or url_for("index"))

    return render_template(
        "login.html",
        error=error,
        login_val=login_val,
        next_url=next_url,
    )


@app.route("/logout")
def logout():
    session.clear()
    flash("Вы вышли из аккаунта.", "success")
    return redirect(url_for("index"))


@app.route("/profile")
@login_required
def profile():
    rows = query(
        """
        SELECT Логин, Email, Роль, ДатаРегистрации, Фамилия, Имя, Отчество, Телефон, КодПассажира
        FROM Пользователи
        WHERE КодПользователя = ?
        """,
        (session["user_id"],),
    )
    if not rows:
        session.clear()
        flash("Учётная запись не найдена. Войдите снова.", "error")
        return redirect(url_for("login"))
    return render_template("profile.html", user=rows[0])


@app.route("/admin/users")
@admin_required
def admin_users():
    users = query(
        """
        SELECT КодПользователя, Логин, Фамилия, Имя, Отчество, Телефон, Email, Роль, ДатаРегистрации
        FROM Пользователи
        ORDER BY КодПользователя
        """
    )
    return render_template("admin_users.html", users=users)


@app.errorhandler(403)
def forbidden(error):
    return render_template("403.html"), 403


@app.errorhandler(404)
def page_not_found(error):
    return render_template("404.html"), 404


if __name__ == "__main__":
    app.run(debug=False, port=5000, threaded=False)
