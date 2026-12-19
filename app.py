import os
import csv
import io
from zoneinfo import ZoneInfo
from datetime import datetime, date, timedelta
from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, Response
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook

app = Flask(__name__)
app.config["SECRET_KEY"] = "change-this-to-something-random-later"
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///worktracker.db"

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"

TZ = ZoneInfo("Europe/Oslo")

def now():
    """Current time in Oslo, regardless of where the server runs."""
    return datetime.now(TZ).replace(tzinfo=None)


# ---------- Database model ----------
class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password_hash = db.Column(db.String(200), nullable=False)

class WorkSession(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    check_in = db.Column(db.DateTime, nullable=False)
    check_out = db.Column(db.DateTime, nullable=True)

@login_manager.user_loader
def load_user(user_id):
    return db.session.get(User, int(user_id))


# ---------- Routes ----------
@app.route("/")
def home():
    if current_user.is_authenticated:
        return redirect(url_for("profile"))
    return redirect(url_for("login"))


@app.route("/register", methods=["GET", "POST"])
def register():
    if current_user.is_authenticated:
        return redirect(url_for("profile"))
    
    if request.method == "POST":
        username = request.form["username"].strip()
        password = request.form["password"]

        if not username or not password:
            flash("Please fill in both fields.")
        elif User.query.filter_by(username=username).first():
            flash("That username is already taken.")
        else:
            user = User(username=username, password_hash=generate_password_hash(password))
            db.session.add(user)
            db.session.commit()
            flash("Account created! Please log in.")
            return redirect(url_for("login"))

    return render_template("register.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        return redirect(url_for("profile"))

    if request.method == "POST":
        username = request.form["username"].strip()
        password = request.form["password"]
        user = User.query.filter_by(username=username).first()

        if user and check_password_hash(user.password_hash, password):
            login_user(user)
            return redirect(url_for("profile"))
        flash("Wrong username or password.")

    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("home"))


@app.route("/profile")
@login_required
def profile():
    open_session = WorkSession.query.filter_by(user_id=current_user.id, check_out=None).first()
    elapsed = 0
    if open_session:
        elapsed = int((now() - open_session.check_in).total_seconds())
    return render_template("profile.html", checked_in=open_session is not None, elapsed=elapsed)


@app.route("/api/check-in", methods=["POST"])
@login_required
def check_in():
    already_open = WorkSession.query.filter_by(user_id=current_user.id, check_out=None).first()
    if already_open:
        return jsonify({"error": "You are already checked in."}), 400

    session = WorkSession(user_id=current_user.id, check_in=now())
    db.session.add(session)
    db.session.commit()
    return jsonify({"message": "Checked in!", "time": session.check_in.strftime("%H:%M")})


@app.route("/api/check-out", methods=["POST"])
@login_required
def check_out():
    open_session = WorkSession.query.filter_by(user_id=current_user.id, check_out=None).first()
    if not open_session:
        return jsonify({"error": "You are not checked in."}), 400

    open_session.check_out = now()
    db.session.commit()
    hours = (open_session.check_out - open_session.check_in).total_seconds() / 3600
    return jsonify({"message": "Checked out!", "hours": round(hours, 2)})


@app.route("/api/sessions")
@login_required
def sessions():
    rows = WorkSession.query.filter_by(user_id=current_user.id).all()
    return jsonify([
        {
            "start": r.check_in.isoformat(),
            "end": r.check_out.isoformat() if r.check_out else None,
        }
        for r in rows
    ])

@app.route("/export")
@login_required
def export():
    fmt = request.args.get("format", "xlsx")
    period = request.args.get("range", "month")
    today = now().date()

    # Work out the start and end date for the chosen period
    if period == "day":
        start, end = today, today
    elif period == "week":
        start = today - timedelta(days=today.weekday())  # Monday
        end = start + timedelta(days=6)                  # Sunday
    elif period == "month":
        start = today.replace(day=1)
        next_month = (start.replace(day=28) + timedelta(days=4)).replace(day=1)
        end = next_month - timedelta(days=1)
    elif period == "custom":
        try:
            start = date.fromisoformat(request.args["start"])
            end = date.fromisoformat(request.args["end"])
        except (KeyError, ValueError):
            return "Please choose both a start and an end date.", 400
        if end < start:
            return "The end date must be after the start date.", 400
    else:
        return "Invalid period.", 400

    # Fetch this user's sessions inside that range
    range_start = datetime.combine(start, datetime.min.time())
    range_end = datetime.combine(end + timedelta(days=1), datetime.min.time())
    rows = (
        WorkSession.query
        .filter(
            WorkSession.user_id == current_user.id,
            WorkSession.check_in >= range_start,
            WorkSession.check_in < range_end,
        )
        .order_by(WorkSession.check_in)
        .all()
    )

    # Turn them into a simple table
    header = ["Date", "Check in", "Check out", "Hours"]
    table = []
    for r in rows:
        if r.check_out:
            hours = round((r.check_out - r.check_in).total_seconds() / 3600, 2)
            check_out = r.check_out.strftime("%H:%M")
        else:
            hours, check_out = "", ""
        table.append([r.check_in.strftime("%Y-%m-%d"), r.check_in.strftime("%H:%M"), check_out, hours])

    filename = f"worktime_{start}_{end}"

    if fmt == "csv":
        buffer = io.StringIO()
        writer = csv.writer(buffer)
        writer.writerow(header)
        writer.writerows(table)
        return Response(
            "\ufeff" + buffer.getvalue(),  # BOM so Excel reads special characters correctly
            mimetype="text/csv",
            headers={"Content-Disposition": f"attachment; filename={filename}.csv"},
        )

    wb = Workbook()
    ws = wb.active
    ws.title = "Work hours"
    ws.append(header)
    for row in table:
        ws.append(row)
    buffer = io.BytesIO()
    wb.save(buffer)
    return Response(
        buffer.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}.xlsx"},
    )

if __name__ == "__main__":
    with app.app_context():
        db.create_all()
    app.run(debug=True)