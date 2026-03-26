import os
import json
import subprocess
from flask import Flask, render_template, request, redirect, url_for, session

app = Flask(__name__)
app.secret_key = "asl-demo-secret"

_WEB_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_DIR = os.path.dirname(_WEB_DIR)
_USERS_FILE = os.path.join(_WEB_DIR, "users.json")
_DEMO_SCRIPT = os.path.join(_PROJECT_DIR, "src", "asl_live_demo.py")


def load_users():
    if not os.path.exists(_USERS_FILE):
        return {}
    with open(_USERS_FILE) as f:
        return json.load(f)


def save_users(users):
    with open(_USERS_FILE, "w") as f:
        json.dump(users, f)


@app.route("/", methods=["GET", "POST"])
def login():
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        users = load_users()
        if users.get(username) == password:
            session["user"] = username
            return redirect(url_for("launch"))
        error = "Invalid username or password."
    return render_template("login.html", error=error)


@app.route("/register", methods=["GET", "POST"])
def register():
    error = None
    success = None
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        confirm = request.form.get("confirm", "")
        users = load_users()
        if not username or not password:
            error = "Username and password are required."
        elif username in users:
            error = "Username already exists."
        elif password != confirm:
            error = "Passwords do not match."
        else:
            users[username] = password
            save_users(users)
            session["user"] = username
            return redirect(url_for("launch"))
    return render_template("register.html", error=error)


@app.route("/launch")
def launch():
    if "user" not in session:
        return redirect(url_for("login"))
    cam = request.args.get("cam", "0")
    subprocess.Popen(
        ["python", _DEMO_SCRIPT, "--cam", cam],
        creationflags=subprocess.CREATE_NEW_CONSOLE
    )
    return render_template("launch.html", username=session["user"])


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


if __name__ == "__main__":
    app.run(debug=True)
