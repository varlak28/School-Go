"""
School-Go - обновлённая версия 01
"""

from flask import Flask, render_template, request, redirect, url_for, session
import pandas as pd
from openpyxl import load_workbook
import os
import getpass
import datetime

app = Flask(__name__)
app.secret_key = "schoolgo216_secret_key"

USERS_DB = "users.xlsx"
SCHEDULE_DB = "schedule.xlsx"


# -----------------------------------
# ИНИЦИАЛИЗАЦИЯ БАЗ


def init_users_db():
    if not os.path.exists(USERS_DB):
        df = pd.DataFrame(columns=["login", "fio", "role"])
        df.to_excel(USERS_DB, index=False)


def init_schedule_db():
    if not os.path.exists(SCHEDULE_DB):
        df = pd.DataFrame(columns=[
            "Дата", "День недели", "Смена",
            "Время с", "Время до",
            "Учитель", "Цель", "Уровень",
            "Забронировал"
        ])
        df.to_excel(SCHEDULE_DB, index=False)


init_users_db()
init_schedule_db()


# -----------------------------------
# ПРОВЕРКИ


def login_required():
    return "user" in session


def is_admin():
    return session.get("role") == "admin"


def time_intersects(a1, a2, b1, b2):
    return a1 < b2 and a2 > b1


# -----------------------------------
# АВТО-LOGIN ЧЕРЕЗ WINDOWS


@app.route("/login")
def login():
    windows_user = getpass.getuser().lower()

    users = pd.read_excel(USERS_DB)
    found = users[users["login"].str.lower() == windows_user]

    if found.empty:
        return render_template("unknown_user.html", username=windows_user)

    session["user"] = found.iloc[0]["fio"]
    session["login"] = windows_user
    session["role"] = found.iloc[0]["role"]

    return redirect(url_for("index"))


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# -----------------------------------
# ГЛАВНАЯ (ПОКАЗ ТОЛЬКО БУДУЩИХ)


@app.route("/")
def index():
    if not login_required():
        return redirect(url_for("login"))

    df = pd.read_excel(SCHEDULE_DB)

    # Сегодня
    today = datetime.date.today()

    # Оставляем только записи с датой >= сегодня
    df["Дата"] = pd.to_datetime(df["Дата"]).dt.date
    df = df[df["Дата"] >= today]

    records = df.to_dict(orient="records")

    return render_template(
        "index.html",
        records=records,
        user=session["user"],
        role=session["role"]
    )


# -----------------------------------
# СОЗДАНИЕ ЗАПИСИ


@app.route("/add", methods=["GET", "POST"])
def add_record():
    if not login_required():
        return redirect(url_for("login"))

    error = None

    if request.method == "POST":

        date = request.form["date"]
        shift = request.form["shift"]
        time_from = request.form["time_from"]
        time_to = request.form["time_to"]
        purpose = request.form["purpose"]
        level = request.form["level"]


        booked_by = request.form.get("booked_by", "").strip()

        selected_date = datetime.datetime.strptime(date, "%Y-%m-%d").date()
        today = datetime.date.today()

        if selected_date < today:
            error = "Нельзя создавать запись на прошедшую дату."

        now_time = datetime.datetime.now().time()
        if selected_date == today and time_to <= now_time.strftime("%H:%M"):
            error = "Нельзя создать запись на прошедшее время."

        # автоматический день недели
        weekday = ["Понедельник","Вторник","Среда","Четверг","Пятница","Суббота","Воскресенье"][selected_date.weekday()]

        df = pd.read_excel(SCHEDULE_DB)

        # ВАЖНО: приводим даты в единый формат
        df["Дата"] = pd.to_datetime(df["Дата"]).dt.date
        same_day = df[df["Дата"] == selected_date]

        # проверка пересечений
        for _, row in same_day.iterrows():
            if str(row["Смена"]) != str(shift):
                continue

            if time_intersects(time_from, time_to, row["Время с"], row["Время до"]):
                if row["Уровень"] == "Административное":
                    error = "Время занято административным мероприятием."
                else:
                    error = "На это время уже существует запись."
                break

        if level == "Административное" and not is_admin():
            error = "Недостаточно прав для создания административного мероприятия."

        if not booked_by:
            error = "Поле 'Бронирует' не может быть пустым."

        if error is None:
            wb = load_workbook(SCHEDULE_DB)
            ws = wb.active

            ws.append([
                date, weekday, shift,
                time_from, time_to,
                 booked_by, purpose, level
            ])

            wb.save(SCHEDULE_DB)
            return redirect(url_for("index"))

    return render_template("add.html", error=error, user=session["user"])

# -----------------------------------
# HISTORY - все записи


@app.route("/history")
def history():
    if not login_required():
        return redirect(url_for("login"))

    df = pd.read_excel(SCHEDULE_DB)

    # Преобразуем в удобный формат
    records = df.to_dict(orient="records")

    return render_template(
        "history.html",
        records=records,
        user=session["user"],
        role=session["role"]
    )


# -----------------------------------
# УДАЛЕНИЕ


@app.route("/delete/<int:row_id>")
def delete_record(row_id):
    if not login_required():
        return redirect(url_for("login"))

    df = pd.read_excel(SCHEDULE_DB)
    record = df.iloc[row_id]

    if record["Уровень"] == "Административное" and not is_admin():
        return redirect(url_for("index"))

    df = df.drop(row_id)
    df.to_excel(SCHEDULE_DB, index=False)

    return redirect(url_for("index"))


# -----------------------------------
# ЗАПУСК

if __name__ == "__main__":
    app.run(debug=True)
