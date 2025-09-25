import threading
import json
import os
import pandas as pd
from datetime import datetime, timedelta
from flask import Flask, render_template, request, jsonify
from ChapterLinks_finder import extract_chapter_links
from integrated_code1 import run_main_with_chapter_range
from flask_cors import CORS
app = Flask(__name__)
CORS(app)

EXCEL_PATH = r"C:\Users\vectra\Desktop\chapter\Redhat_Automation_Final\users.xlsx"
WEEK_LOG_FILE = "week_log.json"

def load_week_log():
    if not os.path.exists(WEEK_LOG_FILE):
        return {f"week{i}": None for i in range(1, 6)}
    with open(WEEK_LOG_FILE, "r") as f:
        return json.load(f)

def save_week_log(log_data):
    with open(WEEK_LOG_FILE, "w") as f:
        json.dump(log_data, f, indent=2)

def can_run_week(week_num):
    logs = load_week_log()
    first_week_run = logs.get("week1")
    if not first_week_run:
        return (week_num == 1), f"Week {week_num} is only allowed if Week 1 hasn't been done."

    base_date = datetime.strptime(first_week_run, "%Y-%m-%d").date()
    current_date = datetime.now().date()
    expected_start_date = base_date + timedelta(days=(week_num - 1) * 7)

    last_run_str = logs.get(f"week{week_num}")
    if last_run_str:
        last_run_date = datetime.strptime(last_run_str, "%Y-%m-%d").date()
        if current_date <= last_run_date + timedelta(days=6):
            return False, f"🔒 Week {week_num} already run this week on {last_run_date}."

    if current_date < expected_start_date:
        return False, f"⏳ Week {week_num} not allowed until {expected_start_date}."

    return True, ""

@app.route("/")
def home():
    return render_template("index.html")

@app.route("/chapter-ranges", methods=["GET"])
def chapter_ranges():
    custom_ranges = get_custom_weekly_ranges(EXCEL_PATH)
    return jsonify({i + 1: list(r) for i, r in enumerate(custom_ranges)})

# Replace previous range logic with this
def get_custom_weekly_ranges(file_path):
    try:
        df = pd.read_excel(file_path, sheet_name="Sheet2", usecols="A", engine="openpyxl")
        df = df.dropna()
        total_chapters = len(df)

        # Week-wise overlapping chapter ranges
        chapter_ranges = [
            (1, 3),                      # Week 1
            (3, 6),                      # Week 2
            (6, 9),                      # Week 3
            (9, 12),                     # Week 4
            (12, total_chapters)        # Week 5
        ]
        return chapter_ranges
    except Exception as e:
        print(f"❌ Error loading custom chapter ranges: {e}")
        return []


@app.route('/run-script', methods=['POST'])
def run_script():
    try:
        data = request.get_json()
        start = int(data.get('start_chapter'))
        end = int(data.get('end_chapter'))

        # Match the chapter range to a week
        custom_ranges = get_custom_weekly_ranges(EXCEL_PATH)
        week = None
        for i, (s, e) in enumerate(custom_ranges, start=1):
            if s == start and e == end:
                week = i
                break

        # Weekly lock
        if week:
            allowed, msg = can_run_week(week)
            if not allowed:
                return jsonify({"message": msg}), 403

        # Run the actual automation
        run_main_with_chapter_range(start, end)

        # Save the weekly log
        if week:
            logs = load_week_log()
            logs[f"week{week}"] = datetime.now().strftime("%Y-%m-%d")
            save_week_log(logs)

        return jsonify({"message": f"✅ Automation completed from Chapter {start} to {end}."}), 200

    except Exception as e:
        return jsonify({"message": f"❌ Error: {str(e)}"}), 500

@app.route('/chapterfind', methods=['POST'])
def chapter_find():
    data = request.get_json()
    email = data.get("email")
    password = data.get("password")
    course_url = data.get("course_url")
    if not email or not password or not course_url:
        return jsonify({"message": "❌ Missing fields."}), 400
    result = extract_chapter_links(data)
    return jsonify({"message": result}), 200


if __name__ == "__main__":
    app.run(debug=True)
