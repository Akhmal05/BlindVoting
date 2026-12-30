import os
import random
import hmac
from pathlib import Path
from io import BytesIO
from datetime import datetime
from urllib.parse import quote

from dotenv import load_dotenv
from supabase import create_client
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from flask import (
    Flask, render_template, request, redirect,
    url_for, session, abort, flash, send_file
)

load_dotenv(Path(__file__).parent / ".env", override=True)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY")

SUPABASE_URL = os.environ.get("SUPABASE_URL")
SUPABASE_KEY = os.environ.get("SUPABASE_KEY")
ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD")

if not app.secret_key:
    raise RuntimeError("SECRET_KEY is missing from .env")
if not SUPABASE_URL or not SUPABASE_KEY:
    raise RuntimeError("Supabase credentials are missing from .env")
if not ADMIN_USERNAME or not ADMIN_PASSWORD:
    raise RuntimeError("Admin credentials are missing from .env")

supabase = create_client(SUPABASE_URL, SUPABASE_KEY)

STORAGE_BUCKET = "models"
TOTAL_PAIRS = 10


def get_storage_model_files():
    """Return the ten matching GLB filenames in old/ and new/."""
    storage = supabase.storage.from_(STORAGE_BUCKET)

    def list_glb(folder):
        response = storage.list(folder)
        return {
            item["name"]
            for item in (response or [])
            if item.get("name", "").lower().endswith(".glb")
        }

    old_files = list_glb("old")
    new_files = list_glb("new")
    matching = sorted(old_files.intersection(new_files))

    if len(matching) != TOTAL_PAIRS:
        raise ValueError(
            f"Expected {TOTAL_PAIRS} matching OLD/NEW model filenames; "
            f"found {len(matching)}. Check the old and new folders."
        )
    return matching


def get_model_public_url(folder, filename):
    encoded_path = quote(f"{folder}/{filename}", safe="/")
    return (
        f"{SUPABASE_URL.rstrip('/')}/storage/v1/object/public/"
        f"{STORAGE_BUCKET}/{encoded_path}"
    )


def fetch_all_votes():
    all_votes = []
    page_size = 1000
    offset = 0
    while True:
        response = (
            supabase.table("votes")
            .select("*")
            .order("created_at", desc=True)
            .range(offset, offset + page_size - 1)
            .execute()
        )
        page = response.data or []
        all_votes.extend(page)
        if len(page) < page_size:
            break
        offset += page_size
    return all_votes


def get_model_category(filename):
    name = (filename or "").lower()
    categories = {
        "Animals": [
            "animal", "dog", "cat", "bird", "horse", "lion",
            "tiger", "elephant", "fish", "human", "character",
            "humanoid", "creature"
        ],
        "Vehicles": [
            "car", "vehicle", "bike", "motorcycle", "truck",
            "bus", "plane", "aircraft", "boat", "train"
        ],
        "Furniture": [
            "chair", "table", "sofa", "bed", "desk",
            "cabinet", "furniture", "shelf"
        ],
        "Architecture": [
            "building", "house", "room", "door", "window",
            "wall", "architecture"
        ],
        "Nature": [
            "tree", "plant", "flower", "rock", "mountain",
            "nature", "grass"
        ],
        "Electronics": [
            "phone", "computer", "laptop", "camera",
            "keyboard", "electronic", "monitor"
        ]
    }
    for category, keywords in categories.items():
        if any(keyword in name for keyword in keywords):
            return category
    return "Other"


def calculate_analytics(votes):
    model_counts = {}
    category_counts = {}
    for vote in votes:
        filename = vote.get("selected_file")
        if not filename:
            continue
        model_counts[filename] = model_counts.get(filename, 0) + 1
        category = get_model_category(filename)
        category_counts[category] = category_counts.get(category, 0) + 1

    model_analytics = [
        {
            "filename": filename,
            "votes": count,
            "percentage": round(count / len(votes) * 100, 2) if votes else 0
        }
        for filename, count in model_counts.items()
    ]
    model_analytics.sort(key=lambda item: item["votes"], reverse=True)

    category_analytics = [
        {
            "category": category,
            "votes": count,
            "percentage": round(count / len(votes) * 100, 2) if votes else 0
        }
        for category, count in category_counts.items()
    ]
    category_analytics.sort(key=lambda item: item["votes"], reverse=True)
    return model_analytics, category_analytics


def calculate_version_analytics(votes):
    """Calculate OLD/NEW selections using rows with a recorded selected_version."""
    valid_votes = [
        vote for vote in votes
        if vote.get("selected_version") in ("old", "new")
    ]
    total = len(valid_votes)
    old_count = sum(
        1 for vote in valid_votes if vote.get("selected_version") == "old"
    )
    new_count = sum(
        1 for vote in valid_votes if vote.get("selected_version") == "new"
    )
    return {
        "old_votes": old_count,
        "new_votes": new_count,
        "total": total,
        "old_percentage": round(old_count / total * 100, 2) if total else 0,
        "new_percentage": round(new_count / total * 100, 2) if total else 0
    }


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/vote", methods=["POST"])
def start_voting():
    name = request.form.get("name", "").strip()
    email = request.form.get("email", "").strip()
    if not name or not email:
        return redirect(url_for("home"))

    try:
        model_files = get_storage_model_files()
    except Exception as error:
        app.logger.exception("Could not load matching OLD/NEW models")
        return f"Could not load matching OLD/NEW models: {error}", 500

    pairs = []
    for filename in model_files:
        versions = ["old", "new"]
        random.shuffle(versions)
        pairs.append({
            "model_name": Path(filename).stem,
            "filename": filename,
            "model_a_version": versions[0],
            "model_b_version": versions[1],
            "model_a_path": f"{versions[0]}/{filename}",
            "model_b_path": f"{versions[1]}/{filename}"
        })
    random.shuffle(pairs)

    session.clear()
    session["employee_name"] = name
    session["employee_email"] = email
    session["pairs"] = pairs
    session["current_pair"] = 0
    return redirect(url_for("show_voting"))


@app.route("/vote")
def show_voting():
    if "employee_name" not in session:
        return redirect(url_for("home"))

    current = session["current_pair"]
    pairs = session["pairs"]
    if current >= TOTAL_PAIRS:
        return render_template(
            "voting.html",
            is_complete=True,
            employee_name=session["employee_name"]
        )

    return render_template(
        "voting.html",
        is_complete=False,
        employee_name=session["employee_name"],
        employee_email=session["employee_email"],
        pair_number=current + 1,
        total_pairs=TOTAL_PAIRS,
        model_a_url=get_model_public_url(
            pairs[current]["model_a_version"], pairs[current]["filename"]
        ),
        model_b_url=get_model_public_url(
            pairs[current]["model_b_version"], pairs[current]["filename"]
        )
    )


@app.route("/submit-vote", methods=["POST"])
def submit_vote():
    if "employee_name" not in session:
        return redirect(url_for("home"))

    choice = request.form.get("choice")
    if choice not in ["A", "B"]:
        abort(400)

    current = session["current_pair"]
    pairs = session["pairs"]
    if current >= len(pairs):
        abort(400)

    pair = pairs[current]
    selected_version = (
        pair["model_a_version"] if choice == "A"
        else pair["model_b_version"]
    )

    vote_record = {
        "employee_name": session["employee_name"],
        "employee_email": session["employee_email"],
        "pair_number": current + 1,
        "model_a": pair["model_a_path"],
        "model_b": pair["model_b_path"],
        "selected_model": choice,
        "selected_file": pair["filename"],
        "model_name": pair["model_name"],
        "model_a_version": pair["model_a_version"],
        "model_b_version": pair["model_b_version"],
        "selected_version": selected_version
    }

    try:
        supabase.table("votes").insert(vote_record).execute()
    except Exception:
        app.logger.exception("Failed to save vote to Supabase")
        return (
            "Your vote could not be saved. Please try again. "
            "Your current pair has not advanced."
        ), 500

    session["current_pair"] = current + 1
    return redirect(url_for("show_voting"))


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if session.get("admin_authenticated"):
        return redirect(url_for("admin_dashboard"))

    if request.method == "POST":
        username = request.form.get("username", "")
        password = request.form.get("password", "")
        username_valid = hmac.compare_digest(
            username.encode("utf-8"), ADMIN_USERNAME.encode("utf-8")
        )
        password_valid = hmac.compare_digest(
            password.encode("utf-8"), ADMIN_PASSWORD.encode("utf-8")
        )
        if username_valid and password_valid:
            session.clear()
            session["admin_authenticated"] = True
            return redirect(url_for("admin_dashboard"))
        flash("Invalid username or password.")
    return render_template("admin_login.html")


@app.route("/admin")
def admin_dashboard():
    if not session.get("admin_authenticated"):
        return redirect(url_for("admin_login"))

    try:
        votes = fetch_all_votes()
    except Exception:
        app.logger.exception("Could not load admin vote data")
        return "Could not load voting data. Check the Supabase connection.", 500

    employees = {
        vote["employee_email"] for vote in votes if vote.get("employee_email")
    }
    model_analytics, category_analytics = calculate_analytics(votes)
    version_analytics = calculate_version_analytics(votes)

    return render_template(
        "admin.html",
        votes=votes,
        total_votes=len(votes),
        total_employees=len(employees),
        model_analytics=model_analytics,
        category_analytics=category_analytics,
        version_analytics=version_analytics
    )


@app.route("/admin/delete-employee", methods=["POST"])
def delete_employee():
    if not session.get("admin_authenticated"):
        return redirect(url_for("admin_login"))

    email = request.form.get("employee_email", "").strip()
    if not email:
        flash("Enter an employee email address.")
        return redirect(url_for("admin_dashboard"))

    try:
        supabase.table("votes").delete().eq("employee_email", email).execute()
        flash(f"Deleted all saved voting records for {email}.")
    except Exception:
        app.logger.exception("Could not delete employee voting data")
        flash("Could not delete employee data. Check the server logs.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/delete-all-votes", methods=["POST"])
def delete_all_votes():
    if not session.get("admin_authenticated"):
        return redirect(url_for("admin_login"))

    try:
        # The not-is-null condition makes this a valid filtered DELETE.
        supabase.table("votes").delete().not_.is_("id", "null").execute()
        flash("All voting records have been deleted.")
    except Exception:
        app.logger.exception("Could not delete all voting data")
        flash("Could not delete all votes. Check the server logs.")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/export")
def export_votes():
    if not session.get("admin_authenticated"):
        return redirect(url_for("admin_login"))

    try:
        votes = fetch_all_votes()
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Voting Results"
        headers = [
            "Vote ID", "Employee Name", "Employee Email", "Pair Number",
            "Model A", "Model B", "Selected Model", "Selected Filename",
            "Model Name", "Model A Version", "Model B Version",
            "Selected Version", "Created At"
        ]
        sheet.append(headers)

        for vote in votes:
            sheet.append([
                vote.get("id"), vote.get("employee_name"),
                vote.get("employee_email"), vote.get("pair_number"),
                vote.get("model_a"), vote.get("model_b"),
                vote.get("selected_model"), vote.get("selected_file"),
                vote.get("model_name"), vote.get("model_a_version"),
                vote.get("model_b_version"), vote.get("selected_version"),
                vote.get("created_at")
            ])

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(fill_type="solid", fgColor="203864")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for column_cells in sheet.columns:
            column_letter = column_cells[0].column_letter
            max_length = max(
                len(str(cell.value or "")) for cell in column_cells
            )
            sheet.column_dimensions[column_letter].width = min(max_length + 4, 45)

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        output = BytesIO()
        workbook.save(output)
        output.seek(0)
        filename = "voting_results_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".xlsx"

        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )
    except Exception:
        app.logger.exception("Excel export failed")
        return "Excel export failed. Please check the server logs.", 500


@app.route("/admin/logout")
def admin_logout():
    session.pop("admin_authenticated", None)
    return redirect(url_for("admin_login"))


if __name__ == "__main__":
    app.run(debug=True)
