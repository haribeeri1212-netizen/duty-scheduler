from flask import Flask, render_template, request, send_file
from collections import deque
from openpyxl import Workbook
import json
import io
import os

app = Flask(__name__)

DATA_FILE = "employees.json"

# ======================================================
# Helpers
# ======================================================

def parse_people(text):
    people = []

    for item in text.split(","):
        item = item.strip()
        if not item:
            continue

        name = item[:-3].strip()
        gender = item[-2]

        people.append((name, gender))

    return deque(people)


# ======================================================
# Save + Load employees
# ======================================================

def save_employees(form_data):
    with open(DATA_FILE, "w") as f:
        json.dump(form_data, f)


def load_employees():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE) as f:
            return json.load(f)
    return {}


# ======================================================
# Scheduler
# ======================================================

class Scheduler:

    def __init__(self, data):

        self.data = data
        self.depts = list(data.keys())

        self.dept_index = 0
        self.used = {d: set() for d in self.depts}

        self.block_sat = set()
        self.block_sun = set()

    # --------------------------------------------------

    def current_dept(self):
        return self.depts[self.dept_index]

    # --------------------------------------------------

    def pick(self, queue, gender, dept, block):

        for _ in range(len(queue)):
            p = queue.popleft()
            queue.append(p)

            name, g = p

            if g == gender and name not in block and name not in self.used[dept]:
                self.used[dept].add(name)
                return name

        return "NA"

    # --------------------------------------------------

    def saturday(self):

        dept = self.current_dept()

        chosen = []
        result = {}

        for cat in ["Cat1", "Cat2", "Cat3"]:
            name = self.pick(self.data[dept][cat], "F", dept, self.block_sat)
            result[cat] = name
            chosen.append(name)

        self.block_sat = set(chosen)

        return dept, result

    # --------------------------------------------------

    def sunday(self):

        dept = self.current_dept()

        name = self.pick(self.data[dept]["Cat3"], "M", dept, self.block_sun)

        self.block_sun = {name}

        return name

    # --------------------------------------------------

    def finish_check(self):

        dept = self.current_dept()

        total = []
        for cat in self.data[dept]:
            total += [p[0] for p in self.data[dept][cat]]

        if set(total) == self.used[dept]:
            self.used[dept] = set()
            self.dept_index = (self.dept_index + 1) % len(self.depts)


# ======================================================
# Build data from form
# ======================================================

def build_data(form):
    return {
        f"Dept{i}": {
            "Cat1": parse_people(form[f"d{i}c1"]),
            "Cat2": parse_people(form[f"d{i}c2"]),
            "Cat3": parse_people(form[f"d{i}c3"])
        }
        for i in range(1, 5)
    }


# ======================================================
# Routes
# ======================================================

@app.route("/", methods=["GET", "POST"])
def index():

    rows = []
    saved = load_employees()

    if request.method == "POST":

        weeks = int(request.form["weeks"])

        # Save employees permanently
        save_employees(request.form)

        data = build_data(request.form)
        scheduler = Scheduler(data)

        for w in range(1, weeks + 1):

            dept, sat = scheduler.saturday()
            sun = scheduler.sunday()

            rows.append([w, dept, sat["Cat1"], sat["Cat2"], sat["Cat3"], sun])

            scheduler.finish_check()

        saved = request.form

    return render_template("index.html", rows=rows, saved=saved)


# ======================================================
# Excel Download
# ======================================================

@app.route("/download", methods=["POST"])
def download():

    weeks = int(request.form["weeks"])

    data = build_data(request.form)
    scheduler = Scheduler(data)

    wb = Workbook()
    ws = wb.active

    ws.append(["Week", "Department", "Sat Cat1", "Sat Cat2", "Sat Cat3", "Sunday"])

    for w in range(1, weeks + 1):

        dept, sat = scheduler.saturday()
        sun = scheduler.sunday()

        ws.append([w, dept, sat["Cat1"], sat["Cat2"], sat["Cat3"], sun])

        scheduler.finish_check()

    file = io.BytesIO()
    wb.save(file)
    file.seek(0)

    return send_file(file, download_name="duty_roster.xlsx", as_attachment=True)


# ======================================================

if __name__ == "__main__":
    app.run(debug=True)
