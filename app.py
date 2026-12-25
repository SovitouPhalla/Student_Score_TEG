"""
app.py
------
Student Term Report Portal  —  Class-Specific Terms + ClassLabel Edition
Flask + pandas/openpyxl (Excel as database)

Schema (grades.xlsx)
--------------------
  Sheet "Students":
    StudentID | Name | ClassLabel | ParentPassword

  Sheet "Grades":
    StudentID | Term | Midterm | Final | Participation |
    Homework  | Behavior | FinalReport

  Each student has exactly one row in Students.
  Each student has up to 5 rows in Grades (one per term).
  Name and ParentPassword live only in Students.

Routes
------
GET  /                  → redirect to /login
GET  /login             → parent login form
POST /login             → authenticate, redirect to /report
GET  /report            → class-specific term summary report card (session-protected)
GET  /logout            → clear session, redirect to /login
GET  /update            → teacher: search form
POST /update/search     → teacher: look up student + term, show score form
POST /update/save       → teacher: validate, calculate, upsert row
"""

import glob
import json
import os
import re
from datetime import datetime
from decimal import Decimal, ROUND_CEILING
import pandas as pd
from openpyxl import load_workbook
from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    session,
    flash,
)
from werkzeug.utils import secure_filename
from translations import TRANSLATIONS

# ── App setup ──────────────────────────────────────────────────────────────────
app = Flask(__name__)

# Read secret key from environment variable.
# On PythonAnywhere set this in the WSGI file:
#   os.environ['SECRET_KEY'] = 'your-random-secret-here'
# Generate a good value once with: python -c "import secrets; print(secrets.token_hex(32))"
app.secret_key = os.environ.get("SECRET_KEY", "change-me-before-deploying")


@app.after_request
def prevent_report_caching(response):
    if request.path.endswith("/report") or request.path.endswith("/report/"):
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"
    return response

# Reject overly large uploads outright, before they touch disk (5 MB covers a photo).
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024

# ── i18n: dict-based translation system ───────────────────────────────────────
SUPPORTED_LANGUAGES = ("en", "km")


@app.context_processor
def inject_translator():
    """
    Inject a ``_()`` helper into every Jinja2 template.

    Usage in templates:
        {{ _('Student Name') }}
        {{ _('Passing threshold: %(pct)s%%', pct=threshold|int) }}

    Behaviour:
    - Looks up the current session language (default 'en').
    - Falls back to the English entry if the key is missing in 'km'.
    - Falls back to the raw key string if the key is absent from both locales.
    - Supports printf-style named placeholders via **kwargs
      (e.g. %(pct)s → str(pct)), matching Babel's gettext signature.
    """
    lang = session.get("language", "en")
    if lang not in SUPPORTED_LANGUAGES:
        lang = "en"
    locale_dict = TRANSLATIONS.get(lang, TRANSLATIONS["en"])
    en_dict     = TRANSLATIONS["en"]

    def _(key: str, **kwargs) -> str:
        text = locale_dict.get(key) or en_dict.get(key) or key
        if kwargs:
            try:
                return text % kwargs
            except (KeyError, TypeError, ValueError):
                return text
        return text

    return {"_": _}

BASE_DIR   = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(BASE_DIR, "grades.xlsx")
CLASS_TEACHERS_PATH = os.path.join(BASE_DIR, "class_teachers.json")
CHINESE_TEACHER_SIGNATURES = {
    "limmuykim": "signatures/LimMuykim.png",
    "jianglisha": "signatures/JiangLisha.png",
    "kongfeifan": "signatures/KongFeifan.png",
    "yangna": "signatures/YangNa.png",
    "yujunyi": "signatures/YuJunyi.png",
}

# ── Student photos (stored as static/photos/{StudentID}.<ext>) ────────────────
PHOTOS_ENABLED     = False
PHOTOS_DIR         = os.path.join(BASE_DIR, "static", "photos")
ALLOWED_PHOTO_EXTS = {".jpg", ".jpeg", ".png", ".webp"}
os.makedirs(PHOTOS_DIR, exist_ok=True)
app.jinja_env.globals["photos_enabled"] = PHOTOS_ENABLED


def _photo_path_for(student_id: str) -> str | None:
    """Return the existing photo file path for a StudentID, or None if none exists."""
    if not PHOTOS_ENABLED:
        return None
    student_id = str(student_id).strip()
    if not student_id or student_id == "nan":
        return None
    for ext in ALLOWED_PHOTO_EXTS:
        candidate = os.path.join(PHOTOS_DIR, secure_filename(student_id) + ext)
        if os.path.isfile(candidate):
            return candidate
    return None


def get_student_photo_url(student_id: str) -> str | None:
    """Return the static URL for a student's photo, or None if none is on file."""
    path = _photo_path_for(student_id)
    if path is None:
        return None
    return url_for("static", filename=f"photos/{os.path.basename(path)}")


def teacher_signature_filename(teacher_name: str) -> str | None:
    """Return the transparent signature asset for a known Chinese teacher."""
    normalized_name = re.sub(r"[^a-z0-9]+", "", str(teacher_name).casefold())
    return CHINESE_TEACHER_SIGNATURES.get(normalized_name)


app.jinja_env.globals["teacher_signature_filename"] = teacher_signature_filename


def load_class_teachers() -> dict:
    """Load class-teacher assignments without touching the Excel data files."""
    if not os.path.exists(CLASS_TEACHERS_PATH):
        return {"en": {}, "cn": {}}
    try:
        with open(CLASS_TEACHERS_PATH, "r", encoding="utf-8") as handle:
            saved = json.load(handle)
        if not isinstance(saved, dict):
            raise ValueError("Expected a JSON object.")
        return {
            "en": dict(saved.get("en") or {}),
            "cn": dict(saved.get("cn") or {}),
        }
    except (OSError, json.JSONDecodeError, TypeError, ValueError) as exc:
        raise OSError(f"Cannot read class teacher assignments: {exc}")


def get_class_teacher(dept: str, class_label: str) -> str:
    """Return the assigned teacher name for a class."""
    assignments = load_class_teachers()
    class_label = str(class_label).strip()
    department_assignments = assignments.get(dept, {})
    exact = str(department_assignments.get(class_label, "")).strip()
    if exact:
        return format_class_teacher_name(exact)

    target_parts = _class_assignment_parts(class_label)
    if target_parts:
        matches = [
            str(teacher).strip()
            for assigned_class, teacher in department_assignments.items()
            if _class_assignment_parts(assigned_class) == target_parts
            and str(teacher).strip()
        ]
        if len(set(matches)) == 1 and len(matches) == 1:
            return format_class_teacher_name(matches[0])
    return ""


def format_class_teacher_name(teacher_name: str) -> str:
    """Apply report-only titles without changing login usernames."""
    return str(teacher_name).strip()


def _class_assignment_parts(class_label: str) -> tuple[str, str] | None:
    """Normalize current and historical labels enough to link unambiguous classes."""
    normalized = str(class_label).strip().lower()
    session_match = re.search(r"\b(morning|afternoon|evening)\b", normalized)
    if not session_match:
        return None
    session_name = session_match.group(1)
    level_match = re.search(r"\b(?:level\s*|l)(\d+)\b", normalized)
    if level_match:
        return f"level-{level_match.group(1)}", session_name
    if "ielts" in normalized:
        return "ielts", session_name
    return None


def available_class_teachers(teachers_df: pd.DataFrame, dept: str) -> list[str]:
    """Return teacher names that can be assigned to a class."""
    names = (
        teachers_df.get("Username", pd.Series(dtype=str))
        .fillna("")
        .astype(str)
        .str.strip()
    )
    excluded = INACTIVE_EN_CLASS_TEACHERS if dept == "en" else set()
    available = {
        EN_CLASS_TEACHER_DISPLAY_NAMES.get(name, name)
        for name in names.tolist()
        if name and name not in excluded
    }
    return sorted(available)


def save_class_teacher(dept: str, class_label: str, teacher_name: str) -> None:
    """Create, update, or clear one class-teacher assignment atomically."""
    if dept not in ("en", "cn"):
        raise ValueError("Department must be English or Chinese.")
    class_label = str(class_label).strip()
    if not class_label:
        raise ValueError("Class is required.")

    assignments = load_class_teachers()
    teacher_name = str(teacher_name).strip()
    if teacher_name:
        assignments[dept][class_label] = teacher_name
    else:
        assignments[dept].pop(class_label, None)

    temporary_path = CLASS_TEACHERS_PATH + ".tmp"
    try:
        with open(temporary_path, "w", encoding="utf-8") as handle:
            json.dump(assignments, handle, ensure_ascii=False, indent=2)
            handle.write("\n")
        os.replace(temporary_path, CLASS_TEACHERS_PATH)
    except OSError as exc:
        try:
            os.remove(temporary_path)
        except OSError:
            pass
        raise OSError(f"Cannot save class teacher assignments: {exc}")


def save_student_photo(student_id: str, file_storage) -> bool:
    """
    Save an uploaded photo for a StudentID, replacing any previous one.
    Returns True on success, False if the file was rejected (missing/bad extension).
    Filename is derived solely from the trusted StudentID, never from user input.
    """
    if not PHOTOS_ENABLED:
        return False
    student_id = str(student_id).strip()
    if not student_id or not file_storage or not file_storage.filename:
        return False
    ext = os.path.splitext(secure_filename(file_storage.filename))[1].lower()
    if ext not in ALLOWED_PHOTO_EXTS:
        return False
    delete_student_photo(student_id)
    file_storage.save(os.path.join(PHOTOS_DIR, secure_filename(student_id) + ext))
    return True


def delete_student_photo(student_id: str) -> None:
    """Remove any stored photo file for a StudentID (no-op if none exists)."""
    if not PHOTOS_ENABLED:
        return
    for path in glob.glob(os.path.join(PHOTOS_DIR, secure_filename(str(student_id).strip()) + ".*")):
        try:
            os.remove(path)
        except OSError:
            pass


def rename_student_photo(old_id: str, new_id: str) -> None:
    """Move a student's photo file to match a new StudentID, if one exists."""
    if not PHOTOS_ENABLED:
        return
    old_path = _photo_path_for(old_id)
    if old_path is None:
        return
    ext = os.path.splitext(old_path)[1]
    new_path = os.path.join(PHOTOS_DIR, secure_filename(str(new_id).strip()) + ext)
    os.replace(old_path, new_path)


def report_generated_date(path: str) -> str:
    """Date the given data file was last saved — used as the 'Report Generated' date."""
    try:
        mtime = os.path.getmtime(path)
    except OSError:
        mtime = datetime.now().timestamp()
    return datetime.fromtimestamp(mtime).strftime("%B %d, %Y")


SCORE_COLS = ["Conduct", "CP", "HW_ASS", "QUIZ", "MidTerm", "Final"]

# Weights must sum to 1.0
# Conduct 5% | CP 5% | HW/Assignments 15% | Quiz 15% | MidTerm 25% | Final 35%
SCORE_WEIGHTS = {
    "Conduct": 0.05,
    "CP":      0.05,
    "HW_ASS":  0.15,
    "QUIZ":    0.15,
    "MidTerm": 0.25,
    "Final":   0.35,
}

VALID_TERMS    = (1, 2, 3, 4)
CURRENT_ACADEMIC_YEAR = "2025-2026"
PASS_THRESHOLD = 50.0


def round_score_up(score: float) -> int:
    """Round a score upward to the whole number shown on report cards."""
    return int(Decimal(str(score)).to_integral_value(rounding=ROUND_CEILING))


def en_letter_grade(score: float) -> str:
    """
    Return the letter grade for an English-department Final Report score.
    A: 85-100 | B: 70-84 | C: 60-69 | D: PASS_THRESHOLD-59 | F: below PASS_THRESHOLD
    """
    score = round_score_up(score)
    if score >= 85:
        return "A"
    if score >= 70:
        return "B"
    if score >= 60:
        return "C"
    if score >= PASS_THRESHOLD:
        return "D"
    return "F"


app.jinja_env.globals["en_letter_grade"] = en_letter_grade
app.jinja_env.globals["round_score_up"] = round_score_up


def ceiling_contribution(score, weight) -> int:
    """Round a weighted contribution upward without binary float artifacts."""
    contribution = Decimal(str(score)) * Decimal(str(weight))
    return int(contribution.to_integral_value(rounding=ROUND_CEILING))


def rounded_contribution_total(scores, score_columns, weights) -> int:
    """Sum the individually ceiling-rounded contributions for display."""
    return sum(
        ceiling_contribution(scores[column], weights[column])
        for column in score_columns
    )


app.jinja_env.globals["ceiling_contribution"] = ceiling_contribution
app.jinja_env.globals["rounded_contribution_total"] = rounded_contribution_total

# ── Chinese Department constants ──────────────────────────────────────────────
CN_EXCEL_PATH    = os.path.join(BASE_DIR, "chinese_grades.xlsx")
CN_SCORE_COLS    = ["Behavior", "CP", "Homework", "Quiz", "MidTerm", "FinalTest"]
INACTIVE_EN_CLASS_TEACHERS = {"Teacher Jenne", "Teacher Norak"}
EN_CLASS_TEACHER_DISPLAY_NAMES = {
    "Teacher Red": "Rayje Lynn M. Felicano",
    "Teacher Ruby": "Ruby Arquillano",
    "Teacher Ann": "Joyce Ann F. Masbate",
    "Teacher Vitou": "Phalla Sovitou",
    "Teacher Chamroeun": "Sea Sokchamroeun",
    "Teacher Neth": "Yem Sreyneth",
    "Teacher Chea Vitou": "Chea Vitou",
    "Teacher Vitou Chea": "Chea Vitou",
    "Teacher Phumint": "Visal Phumint",
}
CN_SCORE_WEIGHTS = {
    "Behavior":  0.05,
    "CP":        0.05,
    "Homework":  0.15,
    "Quiz":      0.15,
    "MidTerm":   0.25,
    "FinalTest": 0.35,
}
CN_PASS_THRESHOLD = PASS_THRESHOLD
CN_VALID_TERMS    = (1, 2, 3, 4)
CN_STUDENT_COLUMNS = [
    "StudentID",
    "Name in Chinese",
    "Name in English",
    "ClassLabel",
    "ParentPassword",
]


def valid_terms_for_class(class_label: str, dept: str = "en") -> tuple:
    """Return the available terms for a class in the selected department."""
    if dept == "cn":
        return CN_VALID_TERMS

    normalized_class = str(class_label or "").strip().casefold()
    if normalized_class.startswith("ielts"):
        return tuple(range(1, 10))
    if normalized_class in {
        "l1 morning",
        "l1 afternoon",
        "l6 evening",
        "l9 afternoon",
        "level 9 term 5 afternoon",
        "level 4 term 5 afternoon",
        "l2 morning",
    }:
        return tuple(range(1, 6))
    return VALID_TERMS


def next_academic_year(academic_year: str) -> str | None:
    match = re.fullmatch(r"\s*(\d{4})-(\d{4})\s*", str(academic_year or ""))
    if not match:
        return None
    start, end = map(int, match.groups())
    if end != start + 1:
        return None
    return f"{start + 1}-{end + 1}"


def next_level_class_label(class_label: str) -> str | None:
    match = re.fullmatch(r"\s*L(\d+)(\s+(?:Morning|Afternoon|Evening))\s*", str(class_label or ""), re.IGNORECASE)
    if not match:
        return None
    return f"L{int(match.group(1)) + 1}{match.group(2)}"

# ── Helpers: I/O ───────────────────────────────────────────────────────────────

def load_sheets():
    """
    Load Students and Grades sheets from grades.xlsx.
    Returns (students_df, grades_df).
    Raises FileNotFoundError or OSError (file locked / wrong format).
    """
    if not os.path.exists(EXCEL_PATH):
        raise FileNotFoundError(
            "grades.xlsx not found. Please run init_project.py first."
        )
    try:
        students_df = pd.read_excel(
            EXCEL_PATH,
            sheet_name="Students",
            engine="openpyxl",
            dtype={"StudentID": str, "ClassLabel": str, "ParentPassword": str},
        )
        grades_df = pd.read_excel(
            EXCEL_PATH,
            sheet_name="Grades",
            engine="openpyxl",
            dtype={"StudentID": str},
        )
        if "AcademicYear" not in students_df:
            students_df["AcademicYear"] = CURRENT_ACADEMIC_YEAR
        students_df["AcademicYear"] = (
            students_df["AcademicYear"].fillna("").astype(str).str.strip()
            .replace("", CURRENT_ACADEMIC_YEAR)
        )
        student_ids = students_df["StudentID"].astype(str).str.strip()
        year_by_id = dict(zip(student_ids, students_df["AcademicYear"]))
        class_by_id = dict(zip(student_ids, students_df["ClassLabel"].fillna("")))
        if "AcademicYear" not in grades_df:
            grades_df["AcademicYear"] = grades_df["StudentID"].astype(str).str.strip().map(year_by_id)
        missing_year = grades_df["AcademicYear"].isna() | grades_df["AcademicYear"].astype(str).str.strip().eq("")
        grades_df.loc[missing_year, "AcademicYear"] = (
            grades_df.loc[missing_year, "StudentID"].astype(str).str.strip()
            .map(year_by_id)
        )
        grades_df["AcademicYear"] = grades_df["AcademicYear"].fillna(CURRENT_ACADEMIC_YEAR)
        if "ClassLabel" not in grades_df:
            grades_df["ClassLabel"] = grades_df["StudentID"].astype(str).str.strip().map(class_by_id)
        missing_class = grades_df["ClassLabel"].isna() | grades_df["ClassLabel"].astype(str).str.strip().eq("")
        grades_df.loc[missing_class, "ClassLabel"] = (
            grades_df.loc[missing_class, "StudentID"].astype(str).str.strip()
            .map(class_by_id)
        )
        grades_df["ClassLabel"] = grades_df["ClassLabel"].fillna("")
        return students_df, grades_df
    except PermissionError:
        raise OSError(
            "grades.xlsx appears to be open in another program (e.g. Excel). "
            "Please close it and try again."
        )
    except ValueError:
        raise OSError(
            "grades.xlsx is using the old single-sheet format. "
            "Please delete grades.xlsx and run init_project.py again to "
            "create the updated two-sheet version."
        )


def load_teachers() -> pd.DataFrame:
    """
    Load only the Teachers sheet.
    Returns a DataFrame with columns Username, Password, and Role.
    Returns an empty DataFrame if the sheet is missing (graceful fallback).
    """
    if not os.path.exists(EXCEL_PATH):
        return pd.DataFrame(columns=["Username", "Password", "Role"])
    try:
        return pd.read_excel(
            EXCEL_PATH,
            sheet_name="Teachers",
            engine="openpyxl",
            dtype={"Username": str, "Password": str, "Role": str},
        )
    except (ValueError, PermissionError):
        return pd.DataFrame(columns=["Username", "Password", "Role"])


def load_cn_teachers() -> pd.DataFrame:
    """Load the Teachers sheet from chinese_grades.xlsx. Returns empty DataFrame if missing."""
    if not os.path.exists(CN_EXCEL_PATH):
        return pd.DataFrame(columns=["Username", "Password", "Role"])
    try:
        return pd.read_excel(
            CN_EXCEL_PATH,
            sheet_name="Teachers",
            engine="openpyxl",
            dtype={"Username": str, "Password": str, "Role": str},
        )
    except (ValueError, PermissionError):
        return pd.DataFrame(columns=["Username", "Password", "Role"])


def load_admins() -> pd.DataFrame:
    """Load only the Admins sheet. Returns empty DataFrame if missing."""
    if not os.path.exists(EXCEL_PATH):
        return pd.DataFrame(columns=["Username", "Password"])
    try:
        return pd.read_excel(
            EXCEL_PATH,
            sheet_name="Admins",
            engine="openpyxl",
            dtype={"Username": str, "Password": str},
        )
    except (ValueError, PermissionError):
        return pd.DataFrame(columns=["Username", "Password"])


def load_approval() -> pd.DataFrame:
    """
    Load the ApprovalStatus sheet.
    Columns: StudentID (str) | Term (int) | Approved (bool) | RequestNote (str)
    Migration: old schema used ClassLabel — returns empty DataFrame so it is
    rebuilt on the next save_approval() call.
    Returns an empty DataFrame if the sheet is missing.
    """
    if not os.path.exists(EXCEL_PATH):
        return pd.DataFrame(columns=["StudentID", "Term", "Approved", "RequestNote"])
    try:
        df = pd.read_excel(
            EXCEL_PATH,
            sheet_name="ApprovalStatus",
            engine="openpyxl",
            dtype={"StudentID": str, "RequestNote": str},
        )
        # Migration guard: discard old ClassLabel-keyed data
        if "StudentID" not in df.columns:
            return pd.DataFrame(columns=["StudentID", "Term", "Approved", "RequestNote"])
        if "RequestNote" not in df.columns:
            df["RequestNote"] = ""
        df["RequestNote"] = df["RequestNote"].fillna("")
        if "AcademicYear" not in df.columns:
            df["AcademicYear"] = CURRENT_ACADEMIC_YEAR
        df["AcademicYear"] = (
            df["AcademicYear"].fillna("").astype(str).str.strip()
            .replace("", CURRENT_ACADEMIC_YEAR)
        )
        return df
    except (ValueError, PermissionError):
        return pd.DataFrame(columns=["StudentID", "Term", "Approved", "RequestNote"])


def is_approved(approval_df: pd.DataFrame, student_id: str, term: int,
                academic_year: str = CURRENT_ACADEMIC_YEAR) -> bool:
    """Return True only if the student, term, and academic-year row is approved."""
    try:
        years = (
            approval_df["AcademicYear"].astype(str).str.strip()
            if "AcademicYear" in approval_df
            else pd.Series(CURRENT_ACADEMIC_YEAR, index=approval_df.index)
        )
        mask = (
            (approval_df["StudentID"].astype(str).str.strip() == str(student_id).strip()) &
            (approval_df["Term"].astype(int) == int(term)) &
            (years == str(academic_year).strip())
        )
    except (KeyError, ValueError):
        return False
    match = approval_df[mask]
    if match.empty:
        return False
    return bool(match.iloc[0]["Approved"])


def get_approval_row(approval_df: pd.DataFrame, student_id: str, term: int,
                     academic_year: str = CURRENT_ACADEMIC_YEAR):
    """
    Return the full approval row as a dict for a StudentID+Term, or None.
    Guarantees RequestNote is always a stripped string (never NaN).
    """
    try:
        years = (
            approval_df["AcademicYear"].astype(str).str.strip()
            if "AcademicYear" in approval_df
            else pd.Series(CURRENT_ACADEMIC_YEAR, index=approval_df.index)
        )
        mask = (
            (approval_df["StudentID"].astype(str).str.strip() == str(student_id).strip()) &
            (approval_df["Term"].astype(int) == int(term)) &
            (years == str(academic_year).strip())
        )
    except (KeyError, ValueError):
        return None
    match = approval_df[mask]
    if match.empty:
        return None
    row = match.iloc[0].to_dict()
    row["RequestNote"] = str(row.get("RequestNote", "") or "").strip()
    return row


def term_review_status(approval_df: pd.DataFrame, student_id: str, term: int,
                       academic_year: str = CURRENT_ACADEMIC_YEAR) -> str:
    """
    Returns the review status string for a StudentID+Term:
      'approved'           — Approved == True
      'changes_requested'  — Approved == False and RequestNote is non-empty
      'pending'            — everything else (no row, or row with no note)
    """
    row = get_approval_row(approval_df, student_id, term, academic_year)
    if row is None:
        return "pending"
    if bool(row.get("Approved")):
        return "approved"
    if row.get("RequestNote", "").strip():
        return "changes_requested"
    return "pending"


def _upsert_approval(approval_df: pd.DataFrame, student_id: str, term: int,
                     approved: bool, note: str,
                     academic_year: str = CURRENT_ACADEMIC_YEAR) -> pd.DataFrame:
    """
    Insert or update a single StudentID+Term row in approval_df.
    Returns the modified DataFrame.
    """
    if "AcademicYear" not in approval_df:
        approval_df = approval_df.copy()
        approval_df["AcademicYear"] = CURRENT_ACADEMIC_YEAR
    try:
        mask = (
            (approval_df["StudentID"].astype(str).str.strip() == str(student_id).strip()) &
            (approval_df["Term"].astype(int) == int(term)) &
            (approval_df["AcademicYear"].astype(str).str.strip() == str(academic_year).strip())
        )
    except (KeyError, ValueError):
        mask = pd.Series([], dtype=bool)

    if approval_df[mask].empty:
        new_row = pd.DataFrame([{
            "StudentID":   str(student_id),
            "Term":        int(term),
            "AcademicYear": str(academic_year),
            "Approved":    approved,
            "RequestNote": note,
        }])
        approval_df = pd.concat([approval_df, new_row], ignore_index=True)
    else:
        approval_df.loc[mask, "Approved"]    = approved
        approval_df.loc[mask, "RequestNote"] = note
    return approval_df


def save_sheets(students_df: pd.DataFrame, grades_df: pd.DataFrame,
                approval_df: pd.DataFrame | None = None) -> None:
    """
    Persist Students and Grades back to grades.xlsx.
    Teachers, Admins, and ApprovalStatus sheets are loaded first and re-written unchanged.
    """
    teachers_df  = load_teachers()
    admins_df    = load_admins()
    if approval_df is None:
        approval_df = load_approval()
    try:
        with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
            students_df.to_excel(writer,  sheet_name="Students",       index=False)
            grades_df.to_excel(writer,    sheet_name="Grades",         index=False)
            teachers_df.to_excel(writer,  sheet_name="Teachers",       index=False)
            admins_df.to_excel(writer,    sheet_name="Admins",         index=False)
            approval_df.to_excel(writer,  sheet_name="ApprovalStatus", index=False)
    except PermissionError:
        raise OSError(
            "Cannot save grades.xlsx — the file is open in another program. "
            "Please close it and try again."
        )


def save_approval(approval_df: pd.DataFrame) -> None:
    """
    Persist only the ApprovalStatus sheet, preserving all other sheets unchanged.
    Raises OSError if the file is locked.
    """
    try:
        students_df, grades_df = load_sheets()
    except (FileNotFoundError, OSError):
        students_df = pd.DataFrame(columns=["StudentID", "Name", "ClassLabel", "ParentPassword", "AcademicYear"])
        grades_df   = pd.DataFrame(columns=["StudentID", "Term", "Conduct", "CP",
                            "HW_ASS", "QUIZ", "MidTerm", "Final", "FinalReport",
                            "AcademicYear", "ClassLabel"])
    teachers_df = load_teachers()
    admins_df   = load_admins()
    try:
        with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
            students_df.to_excel(writer,  sheet_name="Students",       index=False)
            grades_df.to_excel(writer,    sheet_name="Grades",         index=False)
            teachers_df.to_excel(writer,  sheet_name="Teachers",       index=False)
            admins_df.to_excel(writer,    sheet_name="Admins",         index=False)
            approval_df.to_excel(writer,  sheet_name="ApprovalStatus", index=False)
    except PermissionError:
        raise OSError(
            "Cannot save grades.xlsx — the file is open in another program. "
            "Please close it and try again."
        )


# ── Helpers: calculations ──────────────────────────────────────────────────────

def calc_final(row: pd.Series) -> float:
    """
    Weighted final grade:
      Conduct 5% | CP 5% | HW_ASS 15% | QUIZ 15% | MidTerm 25% | Final 35%
    """
    return round(
        sum(float(row[col]) * weight for col, weight in SCORE_WEIGHTS.items()),
        2,
    )


# ── Helpers: Students sheet ────────────────────────────────────────────────────

def get_class_labels(students_df: pd.DataFrame) -> list:
    """Return a sorted list of unique ClassLabel strings."""
    labels = students_df["ClassLabel"].dropna().astype(str).str.strip()
    labels = labels[labels != ""].unique().tolist()
    return sorted(labels)


def get_students_by_class(students_df: pd.DataFrame, class_label: str) -> list:
    """
    Return student dicts for a given ClassLabel.
    ClassLabel comparison is always string-based (safe with parens like 'L6T2(2)').
    """
    mask = (
        students_df["ClassLabel"].astype(str).str.strip()
        == str(class_label).strip()
    )
    columns = ["StudentID", "Name"]
    if "Name in Chinese" in students_df.columns:
        columns.append("Name in Chinese")
    if "AcademicYear" in students_df.columns:
        columns.append("AcademicYear")
    subset = students_df[mask][columns].copy()
    return subset.to_dict(orient="records")


def get_student_info(students_df: pd.DataFrame, student_id: str):
    """
    Return the Students sheet row for a given StudentID as a dict, or None.
    Also accepts '__row:{idx}' for students with blank StudentIDs.
    """
    student_id_str = str(student_id).strip()
    if student_id_str.startswith("__row:"):
        try:
            row_idx = int(student_id_str.split(":")[1])
            if row_idx in students_df.index:
                return students_df.loc[row_idx].to_dict()
        except (ValueError, IndexError):
            pass
        return None
    mask = students_df["StudentID"].astype(str).str.strip() == str(student_id).strip()
    match = students_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def get_students_by_name(students_df: pd.DataFrame, name: str) -> list:
    """
    Search for students by name with case-insensitive, whitespace-tolerant matching.
    Returns a list of dicts (one or more matches), or empty list if no match.
    CRITICAL: Uses .str.strip() and .str.lower() for robust matching.
    """
    sanitized_name = name.strip().lower()
    mask = students_df["Name"].astype(str).str.strip().str.lower() == sanitized_name
    matches = students_df[mask]
    if matches.empty:
        return []
    return matches.reset_index().rename(columns={"index": "_row_idx"}).to_dict(orient="records")


def get_student_by_name_and_class(students_df: pd.DataFrame, name: str, class_label: str):
    """
    Search for a specific student by both name AND class label (to disambiguate duplicates).
    Returns a single dict, or None if not found.
    """
    sanitized_name = name.strip().lower()
    mask = (
        (students_df["Name"].astype(str).str.strip().str.lower() == sanitized_name) &
        (students_df["ClassLabel"].astype(str).str.strip() == class_label.strip())
    )
    match = students_df[mask]
    if match.empty:
        return None
    return match.reset_index().rename(columns={"index": "_row_idx"}).iloc[0].to_dict()


def get_teacher(username: str):
    """
    Return the Teachers sheet row for a given username as a dict, or None.
    Username comparison is case-insensitive.
    """
    teachers_df = load_teachers()
    mask = teachers_df["Username"].astype(str).str.strip().str.lower() == username.strip().lower()
    match = teachers_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def get_cn_teacher(username: str):
    """
    Return the CN Teachers row for a given username as a dict, or None.
    Username comparison is case-insensitive.
    """
    teachers_df = load_cn_teachers()
    mask = teachers_df["Username"].astype(str).str.strip().str.lower() == username.strip().lower()
    match = teachers_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def get_admin(username: str):
    """
    Return the Admins sheet row for a given username as a dict, or None.
    Username comparison is case-insensitive.
    """
    admins_df = load_admins()
    mask = admins_df["Username"].astype(str).str.strip().str.lower() == username.strip().lower()
    match = admins_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def _admin_required():
    """Return a redirect Response if user is not an admin, else None."""
    if session.get("role") != "admin":
        flash("Admin access required. Please log in.", "warning")
        return redirect(url_for("admin_login"))
    return None


def _hod_required():
    """Return a redirect Response if user is not an HOD teacher, else None."""
    if session.get("is_hod") != True:
        flash("HOD access required. Please log in with an HOD account.", "warning")
        dept = session.get("teacher_dept", "en")
        return redirect(url_for("teacher_login", dept=dept))
    return None


# ── Helpers: Grades sheet ──────────────────────────────────────────────────────

def get_student_term(grades_df: pd.DataFrame, student_id: str, term: int,
                     academic_year: str = CURRENT_ACADEMIC_YEAR):
    """Return the row matching student, term, and academic year, or None."""
    try:
        years = (
            grades_df["AcademicYear"].astype(str).str.strip()
            if "AcademicYear" in grades_df
            else pd.Series(CURRENT_ACADEMIC_YEAR, index=grades_df.index)
        )
        mask = (
            (grades_df["StudentID"].astype(str).str.strip() == student_id.strip()) &
            (grades_df["Term"].astype(int) == int(term)) &
            (years == str(academic_year).strip())
        )
    except (KeyError, ValueError):
        return None
    match = grades_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def get_all_terms(grades_df: pd.DataFrame, student_id: str, valid_terms=VALID_TERMS,
                  academic_year: str = CURRENT_ACADEMIC_YEAR) -> dict:
    """
    Return the term rows for a student, with missing terms represented by None.
    Terms with no data are None — displayed as 'Not Yet Released'.
    """
    return {
        t: get_student_term(grades_df, student_id, t, academic_year)
        for t in valid_terms
    }


def student_academic_years(grades_df: pd.DataFrame, student_id: str,
                           current_year: str) -> list[str]:
    rows = grades_df[
        grades_df["StudentID"].astype(str).str.strip() == str(student_id).strip()
    ]
    years = set(rows.get("AcademicYear", pd.Series(dtype=str)).dropna().astype(str))
    years.add(str(current_year))
    return sorted(years, reverse=True)


def academic_year_for_class(students_df: pd.DataFrame, class_label: str) -> str:
    if "AcademicYear" not in students_df:
        return CURRENT_ACADEMIC_YEAR
    classmates = students_df[
        students_df["ClassLabel"].astype(str).str.strip() == str(class_label).strip()
    ]
    years = classmates["AcademicYear"].dropna().astype(str).str.strip()
    years = years[years != ""]
    if not years.empty:
        return years.mode().iloc[0]
    roster_years = students_df["AcademicYear"].dropna().astype(str).str.strip()
    roster_years = [year for year in roster_years if next_academic_year(year)]
    return max(roster_years, key=lambda year: int(year.split("-")[0])) if roster_years else CURRENT_ACADEMIC_YEAR


def class_label_for_year(grades_df: pd.DataFrame, student_id: str,
                         academic_year: str, fallback: str) -> str:
    if "ClassLabel" not in grades_df or "AcademicYear" not in grades_df:
        return fallback
    rows = grades_df[
        (grades_df["StudentID"].astype(str).str.strip() == str(student_id).strip()) &
        (grades_df["AcademicYear"].astype(str).str.strip() == str(academic_year).strip())
    ]
    labels = rows["ClassLabel"].dropna().astype(str).str.strip()
    labels = labels[labels != ""]
    return labels.iloc[-1] if not labels.empty else fallback


def promote_student_after_final_term(students_df: pd.DataFrame,
                                     grades_df: pd.DataFrame,
                                     student_id: str,
                                     term: int) -> tuple[str, str] | None:
    student = get_student_info(students_df, student_id)
    if student is None:
        return None
    class_label = str(student.get("ClassLabel", "")).strip()
    academic_year = str(student.get("AcademicYear") or CURRENT_ACADEMIC_YEAR).strip()
    if term != max(valid_terms_for_class(class_label)):
        return None
    if get_student_term(grades_df, student_id, term, academic_year) is None:
        return None
    promoted_class = next_level_class_label(class_label)
    promoted_year = next_academic_year(academic_year)
    if promoted_class is None or promoted_year is None:
        return None

    student_mask = students_df["StudentID"].astype(str).str.strip() == str(student_id).strip()
    row_idx = students_df.index[student_mask][0]
    students_df.at[row_idx, "ClassLabel"] = promoted_class
    students_df.at[row_idx, "AcademicYear"] = promoted_year
    return promoted_class, promoted_year


def get_latest_released_term(all_terms: dict, valid_terms):
    """
    Return the highest term number that has released (non-None) data.
    Falls back to the first valid term if nothing has been released yet.
    """
    released = [t for t in valid_terms if all_terms.get(t) is not None]
    if released:
        return max(released)
    return valid_terms[0]


@app.route("/debug/check-teacher", methods=["GET"])
def debug_check_teacher():
    """Debug endpoint - show teachers data."""
    teachers_df = load_teachers()
    html = "<h1>Teachers Sheet</h1>"
    html += f"<p>Columns: {list(teachers_df.columns)}</p>"
    html += "<table border='1' cellpadding='5'>"
    html += "<tr>" + "".join(f"<th>{col}</th>" for col in teachers_df.columns) + "</tr>"
    for _, row in teachers_df.iterrows():
        html += "<tr>" + "".join(f"<td>{row[col]}</td>" for col in teachers_df.columns) + "</tr>"
    html += "</table>"
    html += f"<hr><h2>Current Session:</h2>"
    html += f"<p>is_hod: <strong>{session.get('is_hod')}</strong></p>"
    html += f"<p>teacher_role: <strong>{session.get('teacher_role')}</strong></p>"
    html += f"<p>teacher_user: <strong>{session.get('teacher_user')}</strong></p>"
    return html


@app.route("/test-session")
def test_session():
    return f"""
    <h1>Session State</h1>
    <p><strong>teacher_user:</strong> {session.get('teacher_user')}</p>
    <p><strong>teacher_role:</strong> {session.get('teacher_role')}</p>
    <p><strong>is_hod:</strong> {session.get('is_hod')}</p>
    <hr>
    <a href="/update">Back to Update</a> | <a href="/teacher/logout">Logout</a>
    """

@app.route("/set_language/<lang>")
def set_language(lang):
    """Set the UI language and redirect back to the referring page."""
    if lang in SUPPORTED_LANGUAGES:
        session["language"] = lang
    referrer = request.referrer or url_for("index")
    return redirect(referrer)


@app.route("/")
def index():
    return render_template("landing.html")


@app.route("/select-department", methods=["POST"])
def select_department():
    dept = request.form.get("department", "english").strip().lower()
    session["department"] = dept
    if dept == "chinese":
        return redirect(url_for("cn_login"))
    return redirect(url_for("login"))


# ── Parent: login / report / logout ───────────────────────────────────────────

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        student_name = request.form.get("student_name", "").strip()
        password     = request.form.get("password", "").strip()
        class_label  = request.form.get("class_label", "").strip()

        try:
            students_df, _ = load_sheets()
        except (FileNotFoundError, OSError) as exc:
            flash(str(exc), "error")
            return render_template("login.html")

        # ── Step 1: Search for students by name ──────────────────────────────
        matching_students = get_students_by_name(students_df, student_name)

        if not matching_students:
            flash("Student not found. Please check the name and try again.", "error")
            return render_template("login.html")

        # ── Step 2: Handle multiple matches ──────────────────────────────────
        if len(matching_students) > 1:
            # If class_label was provided, try to disambiguate
            if class_label:
                student_info = get_student_by_name_and_class(students_df, student_name, class_label)
                if student_info is None:
                    flash(f"No student named '{student_name}' found in class '{class_label}'.", "error")
                    # Re-show the form with the class selector populated
                    matching_classes = [s.get("ClassLabel", "") for s in matching_students]
                    return render_template(
                        "login.html",
                        prefill_name=student_name,
                        prefill_class=class_label,
                        show_class_selector=True,
                        matching_classes=sorted(set(matching_classes)),
                    )
            else:
                # Show the clarification form with class selector
                matching_classes = [s.get("ClassLabel", "") for s in matching_students]
                return render_template(
                    "login.html",
                    prefill_name=student_name,
                    show_class_selector=True,
                    matching_classes=sorted(set(matching_classes)),
                )
        else:
            # Single match found
            student_info = matching_students[0]

        # ── Step 3: Validate password ───────────────────────────────────────
        if str(student_info.get("ParentPassword", "")).strip() != password:
            flash("Incorrect password.", "error")
            return render_template("login.html", prefill_name=student_name)

        # ── Step 4: Authenticate and store session ──────────────────────────
        raw_id = str(student_info.get("StudentID", "") or "").strip()
        if not raw_id or raw_id == "nan":
            session["student_id"] = f"__row:{student_info.get('_row_idx', 0)}"
        else:
            session["student_id"] = raw_id
        return redirect(url_for("report"))

    return render_template("login.html")


@app.route("/report")
def report():
    if "student_id" not in session:
        flash("Please log in to view the report.", "warning")
        return redirect(url_for("login"))

    try:
        students_df, grades_df = load_sheets()
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("login"))

    student_info = get_student_info(students_df, session["student_id"])
    if student_info is None:
        flash("Student record not found.", "error")
        session.clear()
        return redirect(url_for("login"))

    current_year = str(student_info.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)
    academic_years = student_academic_years(grades_df, session["student_id"], current_year)
    selected_year = request.args.get("academic_year", current_year).strip()
    if selected_year not in academic_years:
        selected_year = current_year
    report_class = class_label_for_year(
        grades_df, session["student_id"], selected_year,
        str(student_info.get("ClassLabel", "")),
    )
    student_info = dict(student_info)
    student_info["ClassLabel"] = report_class
    valid_terms = valid_terms_for_class(report_class)
    # Build per-term data (None = not yet released)
    all_terms = get_all_terms(grades_df, session["student_id"], valid_terms, selected_year)

    # ── Approval gate ──────────────────────────────────────────────────────────
    # Even if scores exist in Grades, parents only see them once the
    # Head of Department has approved that specific StudentID + Term.
    approval_df    = load_approval()
    student_id_key = session["student_id"]
    all_terms = {
        t: (data if (data is not None and is_approved(approval_df, student_id_key, t, selected_year)) else None)
        for t, data in all_terms.items()
    }
    # ──────────────────────────────────────────────────────────────────────────

    # Year-to-date average: average FinalReport of all released terms only
    completed = [t for t in all_terms.values() if t is not None]
    if completed:
        ytd_avg    = round(
            sum(float(t["FinalReport"]) for t in completed) / len(completed), 2
        )
        ytd_passed = ytd_avg >= PASS_THRESHOLD
    else:
        ytd_avg    = None
        ytd_passed = False

    return render_template(
        "report.html",
        student      = student_info,
        all_terms    = all_terms,
        score_cols   = SCORE_COLS,
        score_weights = SCORE_WEIGHTS,
        ytd_avg      = ytd_avg,
        ytd_passed   = ytd_passed,
        threshold    = PASS_THRESHOLD,
        valid_terms  = valid_terms,
        default_term = get_latest_released_term(all_terms, valid_terms),
        academic_years = academic_years,
        selected_academic_year = selected_year,
        current_academic_year = current_year,
        report_generated = report_generated_date(EXCEL_PATH),
        student_photo_url = get_student_photo_url(student_info.get("StudentID", "")),
        class_teacher = get_class_teacher("en", report_class),
    )


@app.route("/logout")
def logout():
    session.clear()
    flash("You have been logged out.", "info")
    return redirect(url_for("login"))


# ── Teacher: authentication ────────────────────────────────────────────────────

@app.route("/teacher/login", methods=["GET"])
def teacher_login_select():
    """Department selection page for teacher login."""
    if session.get("teacher_user"):
        return redirect(url_for("update"))
    return render_template("teacher_dept_select.html")


@app.route("/teacher/login/<dept>", methods=["GET", "POST"])
def teacher_login(dept):
    if dept not in ("en", "cn"):
        return redirect(url_for("teacher_login_select"))

    # Already logged in — go straight to the portal
    if session.get("teacher_user"):
        return redirect(url_for("update"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        teacher = get_cn_teacher(username) if dept == "cn" else get_teacher(username)

        if teacher is None or str(teacher["Password"]).strip() != password:
            flash("Invalid username or password.", "error")
            return render_template("teacher_login.html", dept=dept)

        session["teacher_user"] = teacher["Username"]
        session["teacher_role"] = teacher.get("Role", "Teacher")
        session["teacher_dept"] = dept
        session["is_hod"]       = (teacher.get("Role", "").strip().lower() == "hod")

        flash(f"Welcome, {teacher['Username']}!", "success")
        return redirect(url_for("update"))

    return render_template("teacher_login.html", dept=dept)


@app.route("/teacher/logout")
def teacher_logout():
    dept = session.get("teacher_dept", "en")
    session.pop("teacher_user", None)
    session.pop("teacher_role", None)
    session.pop("teacher_dept", None)
    session.pop("is_hod", None)
    flash("Teacher session ended.", "info")
    return redirect(url_for("teacher_login", dept=dept))


# ── HOD: Score approval ─────────────────────────────────────────────────────

@app.route("/hod/class-teachers", methods=["GET", "POST"])
def hod_class_teachers():
    """Let an HOD assign one teacher to each English or Chinese class."""
    guard = _hod_required()
    if guard:
        return guard

    try:
        en_students_df, _ = load_sheets()
        cn_students_df, _ = load_cn_sheets()
        en_teachers_df = load_teachers()
        cn_teachers_df = load_cn_teachers()
        assignments = load_class_teachers()
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("hod_review"))

    departments = {
        "en": {
            "label": "English Department",
            "classes": get_class_labels(en_students_df),
            "teachers": available_class_teachers(en_teachers_df, "en"),
        },
        "cn": {
            "label": "Chinese Department",
            "classes": get_class_labels(
                cn_students_df.rename(
                    columns={"Class": "ClassLabel"}
                )
            ),
            "teachers": available_class_teachers(cn_teachers_df, "cn"),
        },
    }

    if request.method == "POST":
        dept = request.form.get("dept", "").strip()
        class_label = request.form.get("class_label", "").strip()
        teacher_name = request.form.get("teacher_name", "").strip()
        if dept not in departments or class_label not in departments[dept]["classes"]:
            flash("Invalid department or class.", "error")
            return redirect(url_for("hod_class_teachers"))
        if teacher_name and teacher_name not in departments[dept]["teachers"]:
            flash("Invalid teacher selection.", "error")
            return redirect(url_for("hod_class_teachers"))
        try:
            save_class_teacher(dept, class_label, teacher_name)
        except (OSError, ValueError) as exc:
            flash(str(exc), "error")
            return redirect(url_for("hod_class_teachers"))
        action = f"assigned to {class_label}" if teacher_name else f"cleared from {class_label}"
        flash(f'Class teacher {action}: {teacher_name or "No teacher assigned"}.', "success")
        return redirect(url_for("hod_class_teachers"))

    return render_template(
        "hod_class_teachers.html",
        departments=departments,
        assignments=assignments,
    )


@app.route("/hod/review", methods=["GET", "POST"])
def hod_review():
    """
    HOD (Head of Department) approval dashboard — per-student, per-term.
    GET  → class/term selector; ?class_label=X&term=Y shows the student list.
    POST → approve / revoke / request_changes (single) or batch_approve (multiple).
    Security: Only accessible to teachers with Role='HOD'; guided by _hod_required().
    """
    guard = _hod_required()
    if guard:
        return guard

    dept = session.get("teacher_dept", "en")
    approval_df = load_cn_approval() if dept == "cn" else load_approval()

    # ── Handle actions ──────────────────────────────────────────────────────────
    if request.method == "POST":
        class_label  = request.form.get("class_label",  "").strip()
        term_raw     = request.form.get("term",          "").strip()
        action       = request.form.get("action",        "").strip()
        request_note = request.form.get("request_note",  "").strip()

        try:
            term = int(term_raw)
            if term not in valid_terms_for_class(class_label, dept):
                raise ValueError
        except (ValueError, TypeError):
            flash("Invalid term value.", "error")
            return redirect(url_for("hod_review", class_label=class_label))

        redirect_back = redirect(url_for(
            "hod_review", class_label=class_label, term=term
        ))

        # ── Batch approve ──────────────────────────────────────────────────────
        if action == "batch_approve":
            student_ids = request.form.getlist("student_ids")
            if not student_ids:
                flash("No students selected for batch approval.", "warning")
                return redirect_back
            try:
                if dept == "cn":
                    students_df, grades_df, _ = _load_for_update(
                        dept, prefer_english_names=True
                    )
                else:
                    students_df, grades_df = load_sheets()
            except (FileNotFoundError, OSError) as exc:
                flash(str(exc), "error")
                return redirect_back
            approved_count = 0
            promoted_students = []
            for sid in student_ids:
                student = get_student_info(students_df, sid)
                if student is None or str(student.get("ClassLabel", "")).strip() != class_label:
                    continue
                academic_year = str(student.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)
                approval_df = _upsert_approval(
                    approval_df, sid, term, True, "", academic_year
                )
                approved_count += 1
                if dept == "en":
                    promoted = promote_student_after_final_term(
                        students_df, grades_df, sid, term
                    )
                    if promoted:
                        promoted_students.append((sid, *promoted))
            if not approved_count:
                flash("No selected students remain in this class.", "warning")
                return redirect_back
            try:
                if dept == "cn":
                    save_cn_approval(approval_df)
                else:
                    save_sheets(students_df, grades_df, approval_df)
            except OSError as exc:
                flash(str(exc), "error")
                return redirect_back
            message = (
                f"Approved {approved_count} student(s) for {class_label} — Term {term}. "
                "Scores are now visible to parents."
            )
            if promoted_students:
                message += f" Promoted {len(promoted_students)} student(s) to the next level and academic year."
            flash(message, "success")
            return redirect_back

        # ── Single-student action ──────────────────────────────────────────────
        student_id = request.form.get("student_id", "").strip()
        if not student_id:
            flash("Missing student ID.", "error")
            return redirect_back

        try:
            if dept == "cn":
                students_df, grades_df, _ = _load_for_update(
                    dept, prefer_english_names=True
                )
            else:
                students_df, grades_df = load_sheets()
        except (FileNotFoundError, OSError) as exc:
            flash(str(exc), "error")
            return redirect_back
        student = get_student_info(students_df, student_id)
        if student is None or str(student.get("ClassLabel", "")).strip() != class_label:
            flash("Student is no longer in this class. Refresh the review list.", "warning")
            return redirect_back
        academic_year = str(student.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)

        if action == "approve":
            new_approved, new_note = True, ""
            msg      = f"✔ Approved: {student_id} — Term {term}. Score is now visible to parents."
            msg_type = "success"
        elif action == "revoke":
            new_approved, new_note = False, ""
            msg      = f"Revoked: {student_id} — Term {term}. Score is now hidden."
            msg_type = "info"
        elif action == "request_changes":
            new_approved, new_note = False, request_note
            msg      = f"Changes requested for {student_id} — Term {term}. Teacher has been notified."
            msg_type = "warning"
        else:
            flash("Unknown action.", "error")
            return redirect_back

        approval_df = _upsert_approval(
            approval_df, student_id, term, new_approved, new_note, academic_year
        )
        promoted = None
        if action == "approve" and dept == "en":
            promoted = promote_student_after_final_term(
                students_df, grades_df, student_id, term
            )
        try:
            if dept == "cn":
                save_cn_approval(approval_df)
            else:
                save_sheets(students_df, grades_df, approval_df)
        except OSError as exc:
            flash(str(exc), "error")
            return redirect_back

        if promoted:
            msg += f" Promoted to {promoted[0]} for {promoted[1]}."
        flash(msg, msg_type)
        return redirect_back

    # ── Build data for template ────────────────────────────────────────────────
    try:
        if dept == "en":
            students_df, grades_df = load_sheets()
        else:
            students_df, grades_df, class_labels = _load_for_update(
                dept, prefer_english_names=True
            )
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("teacher_login", dept=dept))

    if dept == "en":
        class_labels = get_class_labels(students_df)
    sel_class    = request.args.get("class_label", "").strip()
    try:
        sel_term = int(request.args.get("term", "1"))
        if sel_term not in valid_terms_for_class(sel_class, dept):
            sel_term = 1
    except (ValueError, TypeError):
        sel_term = 1

    student_rows = []
    if sel_class:
        for s in get_students_by_class(students_df, sel_class):
            sid          = str(s.get("StudentID", "")).strip()
            academic_year = str(s.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)
            if dept == "en":
                grade_row = (
                    get_student_term(grades_df, sid, sel_term, academic_year)
                    if sid else None
                )
                approval_row = (
                    get_approval_row(approval_df, sid, sel_term, academic_year)
                    if sid else None
                )
                status = (
                    term_review_status(
                        approval_df, sid, sel_term, academic_year
                    )
                    if sid else "pending"
                )
            else:
                grade_row = cn_get_term(grades_df, sid, sel_term) if sid else None
                approval_row = (
                    get_approval_row(
                        approval_df, sid, sel_term, academic_year
                    )
                    if sid else None
                )
                if grade_row is not None:
                    grade_row = {
                        **grade_row,
                        "FinalReport": grade_row.get("TotalGrade", ""),
                    }
                status = (
                    term_review_status(
                        approval_df, sid, sel_term, academic_year
                    )
                    if sid else "pending"
                )
            student_rows.append({
                "student_id": sid,
                "name":       s.get("Name", ""),
                "academic_year": academic_year,
                "grades":     grade_row,
                "status":     status,
                "note":       approval_row["RequestNote"] if approval_row else "",
            })

    approved_count = sum(1 for r in student_rows if r["status"] == "approved")
    changes_count  = sum(1 for r in student_rows if r["status"] == "changes_requested")
    pending_count  = sum(1 for r in student_rows
                         if r["status"] == "pending" and r["grades"] is not None)
    nodata_count   = sum(1 for r in student_rows if r["grades"] is None)

    return render_template(
        "hod_dashboard.html",
        class_labels   = class_labels,
        sel_class      = sel_class,
        sel_term       = sel_term,
        student_rows   = student_rows,
        valid_terms    = valid_terms_for_class(sel_class, dept),
        score_cols     = CN_SCORE_COLS if dept == "cn" else SCORE_COLS,
        score_weights  = (
            CN_SCORE_WEIGHTS if dept == "cn" else SCORE_WEIGHTS
        ),
        score_labels   = (
            {
                "Behavior": "Behaviour",
                "CP": "Class Part.",
                "Homework": "Homework",
                "Quiz": "Quiz",
                "MidTerm": "Mid-Term",
                "FinalTest": "Final Test",
            }
            if dept == "cn"
            else {
                "Conduct": "Conduct",
                "CP": "Class Part.",
                "HW_ASS": "HW & Assign.",
                "QUIZ": "Quiz",
                "MidTerm": "Mid-Term",
                "Final": "Final Exam",
            }
        ),
        approved_count = approved_count,
        changes_count  = changes_count,
        pending_count  = pending_count,
        nodata_count   = nodata_count,
    )


@app.route("/hod/student_preview/<student_id>")
def hod_student_preview(student_id):
    """
    HOD preview of a student's report card.
    Shows all available scores regardless of approval status.
    Includes "HOD DRAFT" watermark to clarify this is a preview before formal approval.
    Security: Only accessible to HOD teachers.
    """
    guard = _hod_required()
    if guard:
        return guard

    dept = session.get("teacher_dept", "en")
    if dept == "cn":
        try:
            students_df, grades_df = load_cn_sheets()
        except OSError as exc:
            flash(str(exc), "error")
            return redirect(url_for("hod_review"))

        student_info = cn_get_student_by_no(students_df, student_id)
        if student_info is None:
            flash(f'Student "{student_id}" not found.', "error")
            return redirect(url_for("hod_review"))

        all_terms = cn_get_all_terms(grades_df, student_id)
        all_terms = {
            term: cn_enrich_grade(grade)
            for term, grade in all_terms.items()
        }
        completed = [
            row for row in all_terms.values()
            if row is not None
            and str(row.get("Status", "")).strip().upper() not in ("WF", "AU")
        ]
        ytd_avg = (
            round(
                sum(int(row["DisplayScore"]) for row in completed)
                / len(completed),
                2,
            )
            if completed else None
        )
        return render_template(
            "report_chinese.html",
            student=student_info,
            all_terms=all_terms,
            score_cols=CN_SCORE_COLS,
            score_weights=CN_SCORE_WEIGHTS,
            ytd_avg=ytd_avg,
            ytd_passed=(
                ytd_avg is not None and ytd_avg >= CN_PASS_THRESHOLD
            ),
            threshold=CN_PASS_THRESHOLD,
            valid_terms=CN_VALID_TERMS,
            default_term=get_latest_released_term(all_terms, CN_VALID_TERMS),
            report_generated=report_generated_date(CN_EXCEL_PATH),
            student_photo_url=get_student_photo_url(student_id),
            class_teacher=get_class_teacher("cn", student_info.get("Class", "")),
            hod_preview=True,
        )

    try:
        students_df, grades_df = load_sheets()
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("hod_review"))

    student_info = get_student_info(students_df, student_id)
    if student_info is None:
        flash(f'Student "{student_id}" not found.', "error")
        return redirect(url_for("hod_review"))

    # No approval gate — show all available term data
    academic_year = str(student_info.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)
    valid_terms = valid_terms_for_class(student_info.get("ClassLabel", ""))
    all_terms = get_all_terms(grades_df, student_id, valid_terms, academic_year)

    completed = [t for t in all_terms.values() if t is not None]
    if completed:
        ytd_avg    = round(
            sum(float(t["FinalReport"]) for t in completed) / len(completed), 2
        )
        ytd_passed = ytd_avg >= PASS_THRESHOLD
    else:
        ytd_avg    = None
        ytd_passed = False

    return render_template(
        "report.html",
        student          = student_info,
        all_terms        = all_terms,
        score_cols       = SCORE_COLS,
        score_weights    = SCORE_WEIGHTS,
        ytd_avg          = ytd_avg,
        ytd_passed       = ytd_passed,
        threshold        = PASS_THRESHOLD,
        valid_terms      = valid_terms,
        default_term     = get_latest_released_term(all_terms, valid_terms),
        preview_mode     = True,
        hod_preview      = True,
        class_teacher    = get_class_teacher("en", student_info.get("ClassLabel", "")),
    )


# ── Teacher: update scores ─────────────────────────────────────────────────────

def _render_update(term=None, class_label=None, class_labels=None,
                   class_rows=None, error=None, changes_requested=None,
                   score_cols=None, score_weights=None, valid_terms=None):
    """Central render helper — keeps the update routes DRY."""
    if error:
        flash(error, "error")
    effective_score_cols = score_cols if score_cols is not None else SCORE_COLS
    score_labels = {col: col for col in effective_score_cols}
    if effective_score_cols == CN_SCORE_COLS:
        score_labels.update({
            "Behavior": "Behaviour",
            "CP": "CP",
            "Homework": "Homework",
            "Quiz": "Quiz",
            "MidTerm": "Midterm",
            "FinalTest": "Final",
        })
    return render_template(
        "update.html",
        term                 = term,
        class_label          = class_label,
        class_labels         = class_labels or [],
        class_rows           = class_rows or [],
        score_cols           = effective_score_cols,
        score_labels         = score_labels,
        score_weights        = score_weights if score_weights is not None else SCORE_WEIGHTS,
        valid_terms          = valid_terms if valid_terms is not None else VALID_TERMS,
        changes_requested    = changes_requested or [],
    )


def _load_for_update(dept="en", prefer_english_names=False):
    """
    Load both sheets and build the class metadata needed by the teacher page.
    For CN dept, normalises No->StudentID, Class->ClassLabel and uses the
    Chinese name for regular teachers. HOD sessions may request English names.
    Returns (students_df, grades_df, class_labels)
    or raises FileNotFoundError / OSError.
    """
    if dept == "cn":
        students_raw, grades_df = load_cn_sheets()
        students_df = students_raw.rename(
            columns={"No": "StudentID", "Class": "ClassLabel"}
        ).copy()
        english_names = students_df["Name"].fillna("").astype(str).str.strip()
        chinese_names = (
            students_df["Name in Chinese"].fillna("").astype(str).str.strip()
        )
        if not prefer_english_names:
            students_df["Name"] = chinese_names.where(
                chinese_names.ne(""), english_names
            )
    else:
        students_df, grades_df = load_sheets()
    class_labels = get_class_labels(students_df)
    return students_df, grades_df, class_labels


def _validate_term(raw: str, valid_terms=VALID_TERMS):
    """
    Return (int_term, None) on success or (None, error_message) on failure.
    """
    try:
        t = int(raw)
        if t not in valid_terms:
            raise ValueError
        return t, None
    except (ValueError, TypeError):
        allowed = ", ".join(str(term) for term in valid_terms)
        return None, f"Term must be one of {allowed}. Received: '{raw}'."


def _class_term_rows(dept, students_df, grades_df, class_label, term, score_cols):
    """Build one editable row per student in a class for a given term (blank if ungraded yet)."""
    rows = []
    for s in get_students_by_class(students_df, class_label):
        sid = str(s.get("StudentID", "")).strip()
        academic_year = str(s.get("AcademicYear") or CURRENT_ACADEMIC_YEAR).strip()
        grade_row = None
        if sid:
            if dept == "cn":
                grade_row = cn_get_term(grades_df, sid, term)
            else:
                grade_row = get_student_term(grades_df, sid, term, academic_year)
        if grade_row is not None:
            scores = {
                col: "" if pd.isna(grade_row.get(col)) else grade_row.get(col)
                for col in score_cols
            }
            final  = grade_row.get("FinalReport", grade_row.get("TotalGrade", ""))
        else:
            scores = {col: "" for col in score_cols}
            final  = ""
        rows.append({
            "student_id": sid,
            "name":       s.get("Name", ""),
            "academic_year": academic_year,
            "scores":     scores,
            "final":      final,
            "is_new":     grade_row is None,
        })
    return rows


@app.route("/update", methods=["GET"])
def update():
    """
    GET ?class_label=X&term=Y renders the whole-class score entry table
    (mirrors the HOD review list) so a teacher can grade a class in one pass.
    """
    if "teacher_user" not in session:
        flash("Please log in as a teacher to access this page.", "warning")
        return redirect(url_for("teacher_login_select"))

    dept = session.get("teacher_dept", "en")
    sc   = CN_SCORE_COLS    if dept == "cn" else SCORE_COLS
    sw   = CN_SCORE_WEIGHTS if dept == "cn" else SCORE_WEIGHTS
    vt   = CN_VALID_TERMS   if dept == "cn" else VALID_TERMS

    try:
        students_df, grades_df, class_labels = _load_for_update(
            dept,
            prefer_english_names=(
                dept == "cn" and session.get("is_hod") is True
            ),
        )
    except (FileNotFoundError, OSError) as exc:
        return _render_update(error=str(exc), score_cols=sc, score_weights=sw, valid_terms=vt)

    # Build changes requested for the current department.
    changes_requested = []
    approval_df = (
        load_cn_approval() if dept == "cn" else load_approval()
    )
    for cl in class_labels:
        for s in get_students_by_class(students_df, cl):
            sid = str(s.get("StudentID", "")).strip()
            if not sid:
                continue
            for t in valid_terms_for_class(cl, dept):
                academic_year = str(
                    s.get("AcademicYear") or CURRENT_ACADEMIC_YEAR
                )
                if term_review_status(
                    approval_df, sid, t, academic_year
                ) == "changes_requested":
                    row = get_approval_row(
                        approval_df, sid, t, academic_year
                    )
                    changes_requested.append({
                        "student_id": sid,
                        "student_name": s.get("Name", ""),
                        "class_label": cl,
                        "term": t,
                        "academic_year": academic_year,
                        "note": row["RequestNote"] if row else "",
                    })

    sel_class = request.args.get("class_label", "").strip()
    vt = valid_terms_for_class(sel_class, dept) if sel_class else vt
    term_raw  = request.args.get("term", "").strip()

    sel_term   = None
    class_rows = []
    if sel_class and term_raw:
        sel_term, err = _validate_term(term_raw, vt)
        if err:
            return _render_update(
                class_labels=class_labels,
                changes_requested=changes_requested,
                error=err,
                score_cols=sc, score_weights=sw, valid_terms=vt,
            )
        class_rows = _class_term_rows(dept, students_df, grades_df, sel_class, sel_term, sc)

    return _render_update(
        class_label=sel_class, term=sel_term,
        class_labels=class_labels,
        class_rows=class_rows,
        changes_requested=changes_requested,
        score_cols=sc, score_weights=sw, valid_terms=vt,
    )


@app.route("/update/change_class", methods=["POST"])
def update_change_class():
    """Allow a teacher to move one student to another class in their department."""
    if "teacher_user" not in session:
        flash("Please log in as a teacher to access this page.", "warning")
        return redirect(url_for("teacher_login_select"))

    dept = session.get("teacher_dept", "en")
    current_class = request.form.get("class_label", "").strip()
    term_raw = request.form.get("term", "").strip()

    try:
        row_index = int(request.form.get("move_row_index", ""))
    except (TypeError, ValueError):
        flash("Invalid student row.", "error")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    student_ids = request.form.getlist("student_ids")
    if row_index < 0 or row_index >= len(student_ids):
        flash("Invalid class-change request.", "error")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    student_id = str(student_ids[row_index]).strip()
    target_class = request.form.get(f"target_class_{row_index}", "").strip()
    if not student_id:
        flash("A Student ID is required before a teacher can move the student.", "error")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    try:
        students_df, grades_df, class_labels = _load_for_update(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    if target_class not in class_labels:
        flash("Please select a valid class in your department.", "error")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    student_mask = students_df["StudentID"].astype(str).str.strip() == student_id
    current_mask = (
        student_mask
        & (students_df["ClassLabel"].astype(str).str.strip() == current_class)
    )
    if not current_mask.any():
        flash("That student is no longer in the selected class. Refresh the page.", "warning")
        return redirect(url_for("update", class_label=current_class, term=term_raw))
    if target_class == current_class:
        flash("The student is already in that class.", "info")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    row_idx = students_df.index[current_mask][0]
    student_name = str(students_df.at[row_idx, "Name"]).strip()

    try:
        if dept == "cn":
            cn_students_df, cn_grades_df = load_cn_sheets()
            cn_mask = cn_students_df["No"].astype(str).str.strip() == student_id
            if not cn_mask.any():
                raise OSError("Student record could not be found.")
            cn_students_df.loc[cn_mask, "Class"] = target_class
            save_cn_sheets(cn_students_df, cn_grades_df)
        else:
            students_df.at[row_idx, "ClassLabel"] = target_class
            if "AcademicYear" in students_df:
                students_df.at[row_idx, "AcademicYear"] = academic_year_for_class(
                    students_df, target_class
                )
            save_sheets(students_df, grades_df)
    except OSError as exc:
        flash(str(exc), "error")
        return redirect(url_for("update", class_label=current_class, term=term_raw))

    flash(
        f'{student_name} moved from {current_class} to {target_class}. '
        "Existing grade history is unchanged.",
        "success",
    )
    return redirect(url_for("update", class_label=current_class, term=term_raw))


@app.route("/update/save_class", methods=["POST"])
def update_save_class():
    """
    Whole-class submission from the score entry table.
    Rows left entirely blank are skipped (not yet graded); rows with any
    value filled in must have every column valid (0-100) or the whole
    submission is rejected with per-student errors so nothing saves half-done.
    """
    if "teacher_user" not in session:
        flash("Please log in as a teacher to access this page.", "warning")
        return redirect(url_for("teacher_login_select"))

    dept = session.get("teacher_dept", "en")
    sc   = CN_SCORE_COLS    if dept == "cn" else SCORE_COLS

    class_label = request.form.get("class_label", "").strip()
    term, term_err = _validate_term(
        request.form.get("term", ""), valid_terms_for_class(class_label, dept)
    )
    if term_err:
        flash(term_err, "error")
        return redirect(url_for("update", class_label=class_label))

    student_ids = request.form.getlist("student_ids")
    col_values  = {col: request.form.getlist(f"{col}[]") for col in sc}

    to_save = []
    errors  = []
    skipped_no_id = 0
    for i, sid in enumerate(student_ids):
        if not sid:
            # A row without a Student ID can't be reliably matched to a grade row.
            if any(col_values[col][i].strip() for col in sc):
                skipped_no_id += 1
            continue

        raw = {col: col_values[col][i].strip() for col in sc}
        if all(v == "" for v in raw.values()):
            continue  # untouched this session — leave for later

        scores = {}
        for col, val_str in raw.items():
            try:
                val = float(val_str)
                if not (0.0 <= val <= 100.0):
                    raise ValueError
                scores[col] = val
            except ValueError:
                errors.append(f'{sid}: "{col}" must be a number between 0 and 100 (got "{val_str}").')
        if len(scores) == len(sc):
            to_save.append((sid, scores))

    if skipped_no_id:
        flash(f"{skipped_no_id} student(s) without a Student ID were skipped — assign an ID first.", "warning")

    if errors:
        for e in errors:
            flash(e, "error")
        return redirect(url_for("update", class_label=class_label, term=term))

    if not to_save:
        flash("No scores were entered — nothing to save.", "warning")
        return redirect(url_for("update", class_label=class_label, term=term))

    try:
        students_df, grades_df, _ = _load_for_update(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("update", class_label=class_label, term=term))

    if dept == "cn":
        cn_students_df, cn_grades_df = load_cn_sheets()
        for sid, scores in to_save:
            new_total = cn_calc_total(scores)
            status    = "Pass" if new_total >= CN_PASS_THRESHOLD else "Fail"
            mask = (
                (cn_grades_df["No"].astype(str).str.strip() == sid) &
                (cn_grades_df["Term"].astype(int) == term)
            )
            idx = cn_grades_df.index[mask]
            if not idx.empty:
                row_idx = idx[0]
                for col, val in scores.items():
                    cn_grades_df.at[row_idx, col] = val
                cn_grades_df.at[row_idx, "TotalGrade"] = new_total
                cn_grades_df.at[row_idx, "Status"]     = status
            else:
                new_row = {"No": sid, "Term": term, **scores,
                           "TotalGrade": new_total, "Status": status}
                cn_grades_df = pd.concat(
                    [cn_grades_df, pd.DataFrame([new_row])], ignore_index=True
                )
        cn_grades_df = cn_grades_df.sort_values(["No", "Term"]).reset_index(drop=True)
        try:
            save_cn_sheets(cn_students_df, cn_grades_df)
        except OSError as exc:
            flash(str(exc), "error")
            return redirect(url_for("update", class_label=class_label, term=term))
    else:
        student_years = dict(zip(
            students_df["StudentID"].astype(str).str.strip(),
            students_df["AcademicYear"].astype(str).str.strip(),
        ))
        for sid, scores in to_save:
            academic_year = student_years.get(sid, CURRENT_ACADEMIC_YEAR)
            mask = (
                (grades_df["StudentID"].astype(str).str.strip() == sid) &
                (grades_df["Term"].astype(int) == term) &
                (grades_df["AcademicYear"].astype(str).str.strip() == academic_year)
            )
            idx = grades_df.index[mask]
            if not idx.empty:
                row_idx = idx[0]
                for col, val in scores.items():
                    grades_df.at[row_idx, col] = val
                grades_df.at[row_idx, "ClassLabel"] = class_label
                grades_df.at[row_idx, "FinalReport"] = calc_final(grades_df.loc[row_idx])
            else:
                new_row = {
                    "StudentID": sid, "Term": term, "AcademicYear": academic_year,
                    "ClassLabel": class_label, **scores, "FinalReport": 0.0,
                }
                temp = pd.Series(new_row)
                new_row["FinalReport"] = calc_final(temp)
                grades_df = pd.concat(
                    [grades_df, pd.DataFrame([new_row])], ignore_index=True
                )
        grades_df = grades_df.sort_values(["StudentID", "Term"]).reset_index(drop=True)
        try:
            save_sheets(students_df, grades_df)
        except OSError as exc:
            flash(str(exc), "error")
            return redirect(url_for("update", class_label=class_label, term=term))

    flash(
        f"✓ Saved Term {term} scores for {len(to_save)} student(s) in {class_label}. "
        f"Results are pending HOD review before parents can see them."
        if dept == "en" else
        f"✓ Saved Term {term} scores for {len(to_save)} student(s) in {class_label}.",
        "success",
    )
    return redirect(url_for("update", class_label=class_label, term=term))


# ── Admin: authentication ──────────────────────────────────────────────────────

@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    # If HOD is somehow logged in as teacher, redirect them to HOD portal
    if session.get("is_hod") and session.get("teacher_user"):
        return redirect(url_for("hod_review"))

    if session.get("role") == "admin":
        return redirect(url_for("admin_dashboard"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "").strip()

        admin = get_admin(username)

        if admin is None or str(admin["Password"]).strip() != password:
            flash("Invalid username or password.", "error")
            return render_template("admin_login.html")

        session["role"]       = "admin"
        session["admin_user"] = admin["Username"]
        flash(f"Welcome, {admin['Username']}!", "success")
        return redirect(url_for("admin_dashboard"))

    return render_template("admin_login.html")


@app.route("/admin/logout")
def admin_logout():
    session.pop("role", None)
    session.pop("admin_user", None)
    flash("Admin session ended.", "info")
    return redirect(url_for("admin_login"))


# ── Admin: helpers ───────────────────────────────────────────────────────────

def _admin_load(dept: str):
    """
    Load student and grade data for admin CRUD, normalised to EN column names.

    Both departments are exposed to the admin layer with the same column set:
      StudentID | Name | ClassLabel | ParentPassword

    For CN, the raw sheet columns (No, Class, Password) are renamed on load
    and renamed back inside the returned save_fn before writing, so all four
    CRUD routes remain completely dept-agnostic.

    Returns
    -------
    students_df   : DataFrame with normalised column names
    grades_df     : Raw grades DataFrame (columns untouched)
    grades_id_col : 'StudentID' for EN, 'No' for CN — used when propagating
                    ID changes or cascading deletions into the Grades sheet
    save_fn       : Callable(students_df, grades_df) that persists both sheets

    Raises FileNotFoundError / OSError on data access failure.
    """
    if dept == "cn":
        raw, grades_df = load_cn_sheets()
        students_df = raw.rename(columns={
            "No": "StudentID", "Class": "ClassLabel", "Password": "ParentPassword"
        }).copy()
        grades_id_col = "No"

        def _save_cn(s, g):
            s_out = s.rename(columns={
                "StudentID": "No", "ClassLabel": "Class", "ParentPassword": "Password"
            })
            save_cn_sheets(s_out, g)

        return students_df, grades_df, grades_id_col, _save_cn

    # English department (default)
    students_df, grades_df = load_sheets()
    return students_df, grades_df, "StudentID", save_sheets


def _admin_dept(source) -> str:
    """Extract and validate 'dept' from request.args or request.form."""
    raw = source.get("dept", "en").strip().lower()
    return raw if raw in ("en", "cn") else "en"


# ── Admin: dashboard (roster + filter + search + inline edit form) ─────────────

@app.route("/admin/dashboard")
def admin_dashboard():
    guard = _admin_required()
    if guard:
        return guard

    dept = _admin_dept(request.args)

    try:
        students_df, _, _, _ = _admin_load(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_login"))

    filter_class = request.args.get("filter_class", "").strip()
    q            = request.args.get("q", "").strip().lower()
    edit_idx_raw = request.args.get("edit", "").strip()

    class_labels = get_class_labels(students_df)

    # Attach integer row index for CRUD operations (handles blank IDs)
    df = students_df.copy()
    df["_row_idx"] = df.index

    if filter_class:
        df = df[df["ClassLabel"].astype(str) == filter_class]
    if q:
        name_match = df["Name"].astype(str).str.lower().str.contains(q, na=False)
        id_match   = df["StudentID"].astype(str).str.lower().str.contains(q, na=False)
        df = df[name_match | id_match]

    students = df.fillna("").to_dict(orient="records")
    for s in students:
        s["_photo_url"] = get_student_photo_url(s["StudentID"])

    # Resolve the row to edit, if requested
    edit_student = None
    if edit_idx_raw:
        try:
            ridx = int(edit_idx_raw)
            if ridx in students_df.index:
                row = students_df.loc[ridx].fillna("")
                edit_student = {
                    "_row_idx":       ridx,
                    "StudentID":      str(row["StudentID"]),
                    "Name":           str(row["Name"]),
                    "ClassLabel":     str(row["ClassLabel"]),
                    "ParentPassword": str(row["ParentPassword"]),
                    "_photo_url":     get_student_photo_url(str(row["StudentID"])),
                }
        except (ValueError, KeyError):
            pass

    return render_template(
        "admin_dashboard.html",
        students     = students,
        class_labels = class_labels,
        filter_class = filter_class,
        q            = q,
        edit_student = edit_student,
        total        = len(students_df),
        filtered     = len(students),
        dept         = dept,
        print_terms  = valid_terms_for_class(filter_class, dept) if filter_class else (),
    )


# ── Admin: class report batch printing ────────────────────────────────────────

@app.route("/admin/class-reports")
def admin_class_reports():
    """Print one approved/released report per student in a selected class."""
    guard = _admin_required()
    if guard:
        return guard

    dept = _admin_dept(request.args)
    class_label = request.args.get("class_label", "").strip()
    if not class_label:
        flash("Select a class before printing reports.", "warning")
        return redirect(url_for("admin_dashboard", dept=dept))

    valid_terms = valid_terms_for_class(class_label, dept)
    try:
        term = int(request.args.get("term", str(min(valid_terms))))
    except (TypeError, ValueError):
        term = min(valid_terms)
    if term not in valid_terms:
        flash("Invalid term for the selected class.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, filter_class=class_label))

    try:
        students_df, grades_df, _, _ = _admin_load(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    class_students = get_students_by_class(students_df, class_label)
    if not class_students:
        flash("The selected class does not contain any students.", "warning")
        return redirect(url_for("admin_dashboard", dept=dept))

    reports = []
    approval_df = load_cn_approval() if dept == "cn" else load_approval()
    for student in class_students:
        student_id = str(student.get("StudentID", "")).strip()
        if not student_id:
            continue

        if dept == "en":
            academic_year = str(student.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)
            grade = get_student_term(grades_df, student_id, term, academic_year)
            if grade is None or not is_approved(
                approval_df, student_id, term, academic_year
            ):
                continue
            final_score = float(rounded_contribution_total(
                grade,
                SCORE_COLS,
                SCORE_WEIGHTS,
            ))
            reports.append({
                "student": student,
                "grade": grade,
                "status": "PASSED" if final_score >= PASS_THRESHOLD else "FAILED",
                "letter_grade": en_letter_grade(final_score),
            })
        else:
            grade = cn_get_term(grades_df, student_id, term)
            if grade is None or not is_approved(
                approval_df, student_id, term, CURRENT_ACADEMIC_YEAR
            ):
                continue
            status = str(grade.get("Status", "")).strip().upper()
            reports.append({
                "student": student,
                "grade": grade,
                "status": status,
                "letter_grade": (
                    cn_letter_grade(rounded_contribution_total(
                        grade,
                        CN_SCORE_COLS,
                        CN_SCORE_WEIGHTS,
                    ))[0]
                    if status not in ("WF", "AU") else status
                ),
            })

    if not reports:
        message = (
            f"No approved reports are available for {class_label}, Term {term}."
            if dept == "en"
            else f"No reports are available for {class_label}, Term {term}."
        )
        flash(message, "warning")
        return redirect(url_for("admin_dashboard", dept=dept, filter_class=class_label))

    return render_template(
        "admin_class_reports.html",
        dept=dept,
        class_label=class_label,
        term=term,
        reports=reports,
        score_cols=CN_SCORE_COLS if dept == "cn" else SCORE_COLS,
        score_weights=CN_SCORE_WEIGHTS if dept == "cn" else SCORE_WEIGHTS,
        score_labels=(
            {
                "Behavior": "Behaviour",
                "CP": "Class Participation",
                "Homework": "Homework",
                "Quiz": "Quiz",
                "MidTerm": "Midterm",
                "FinalTest": "Final",
            }
            if dept == "cn"
            else {
                "Conduct": "Conduct",
                "CP": "Class Participation",
                "HW_ASS": "Homework & Assignments",
                "QUIZ": "Quiz",
                "MidTerm": "Mid-Term Exam",
                "Final": "Final Exam",
            }
        ),
        threshold=CN_PASS_THRESHOLD if dept == "cn" else PASS_THRESHOLD,
        class_teacher=get_class_teacher(dept, class_label),
        report_generated=report_generated_date(
            CN_EXCEL_PATH if dept == "cn" else EXCEL_PATH
        ),
        total_students=len(class_students),
    )


# ── Admin: Add student ─────────────────────────────────────────────────────────

@app.route("/admin/student/add", methods=["POST"])
def admin_student_add():
    guard = _admin_required()
    if guard:
        return guard

    dept        = _admin_dept(request.form)
    student_id  = request.form.get("student_id",  "").strip()
    name        = request.form.get("name",         "").strip()
    class_label = request.form.get("class_label",  "").strip()
    password    = request.form.get("password",     "").strip()
    # Preserve current filter/search state for the redirect
    fc = request.form.get("filter_class", "")
    q  = request.form.get("q", "")

    if not name:
        flash("Name is required.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, filter_class=fc, q=q))
    if not class_label:
        flash("Class is required.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, filter_class=fc, q=q))
    if not password:
        flash("Password is required.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, filter_class=fc, q=q))

    try:
        students_df, grades_df, _, save_fn = _admin_load(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    # Duplicate ID check (only when an ID was provided)
    if student_id:
        existing = students_df[
            students_df["StudentID"].astype(str).str.strip() == student_id
        ]
        if not existing.empty:
            flash(f'Student ID "{student_id}" already exists.', "error")
            return redirect(url_for("admin_dashboard", dept=dept, filter_class=fc, q=q))

    new_row = pd.DataFrame([{
        "StudentID":      student_id,
        "Name":           name,
        "ClassLabel":     class_label,
        "ParentPassword": password,
    }])
    if dept == "en":
        new_row["AcademicYear"] = academic_year_for_class(students_df, class_label)
    students_df = pd.concat([students_df, new_row], ignore_index=True)

    try:
        save_fn(students_df, grades_df)
    except OSError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept, filter_class=fc, q=q))

    photo = request.files.get("photo")
    if photo and photo.filename:
        if not student_id:
            flash("Photo was not saved — a Student ID is required to attach a photo.", "warning")
        elif not save_student_photo(student_id, photo):
            flash("Photo not saved — only JPG, PNG, or WEBP images are supported.", "warning")

    flash(f'Student "{name}" added to {class_label}.', "success")
    return redirect(url_for("admin_dashboard", dept=dept, filter_class=class_label))


# ── Admin: Edit student ────────────────────────────────────────────────────────

@app.route("/admin/student/edit", methods=["POST"])
def admin_student_edit():
    guard = _admin_required()
    if guard:
        return guard

    dept = _admin_dept(request.form)

    try:
        row_idx = int(request.form.get("row_idx", ""))
    except (ValueError, TypeError):
        flash("Invalid student reference.", "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    name        = request.form.get("name",        "").strip()
    class_label = request.form.get("class_label", "").strip()
    student_id  = request.form.get("student_id",  "").strip()
    password    = request.form.get("password",    "").strip()

    if not name:
        flash("Name is required.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, edit=row_idx))
    if not class_label:
        flash("Class is required.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, edit=row_idx))
    if not password:
        flash("Password is required.", "error")
        return redirect(url_for("admin_dashboard", dept=dept, edit=row_idx))

    try:
        students_df, grades_df, grades_id_col, save_fn = _admin_load(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    if row_idx not in students_df.index:
        flash("Student record not found.", "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    old_id = str(students_df.at[row_idx, "StudentID"]).strip()

    # If the ID changed, propagate to the Grades sheet before saving.
    # grades_id_col is 'StudentID' for EN, 'No' for CN.
    if student_id != old_id:
        if student_id:
            col    = students_df["StudentID"].astype(str).str.strip()
            others = col[students_df.index != row_idx]
            if student_id in others.values:
                flash(f'Student ID "{student_id}" is already in use.', "error")
                return redirect(url_for("admin_dashboard", dept=dept, edit=row_idx))
        grades_mask = grades_df[grades_id_col].astype(str).str.strip() == old_id
        grades_df.loc[grades_mask, grades_id_col] = student_id
        students_df.at[row_idx, "StudentID"] = student_id
        if student_id:
            rename_student_photo(old_id, student_id)
        else:
            delete_student_photo(old_id)

    students_df.at[row_idx, "Name"]           = name
    students_df.at[row_idx, "ClassLabel"]     = class_label
    students_df.at[row_idx, "ParentPassword"] = password

    try:
        save_fn(students_df, grades_df)
    except OSError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept, edit=row_idx))

    photo = request.files.get("photo")
    if photo and photo.filename:
        current_id = student_id or old_id
        if not current_id:
            flash("Photo was not saved — a Student ID is required to attach a photo.", "warning")
        elif not save_student_photo(current_id, photo):
            flash("Photo not saved — only JPG, PNG, or WEBP images are supported.", "warning")

    flash(f'Student "{name}" updated.', "success")
    return redirect(url_for("admin_dashboard", dept=dept, filter_class=class_label))


# ── Admin: Delete student ──────────────────────────────────────────────────────

@app.route("/admin/student/delete", methods=["POST"])
def admin_student_delete():
    guard = _admin_required()
    if guard:
        return guard

    dept = _admin_dept(request.form)

    try:
        row_idx = int(request.form.get("row_idx", ""))
    except (ValueError, TypeError):
        flash("Invalid student reference.", "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    try:
        students_df, grades_df, grades_id_col, save_fn = _admin_load(dept)
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    if row_idx not in students_df.index:
        flash("Student record not found.", "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    student_name   = str(students_df.at[row_idx, "Name"])
    student_id_val = str(students_df.at[row_idx, "StudentID"]).strip()
    filter_class   = str(students_df.at[row_idx, "ClassLabel"])

    # Remove from Students sheet
    students_df = students_df.drop(index=row_idx).reset_index(drop=True)

    # Cascade-delete all grade rows for this student.
    # grades_id_col is 'StudentID' for EN, 'No' for CN.
    if student_id_val and student_id_val != "nan":
        grades_mask = grades_df[grades_id_col].astype(str).str.strip() == student_id_val
        grades_df   = grades_df[~grades_mask].reset_index(drop=True)

    try:
        save_fn(students_df, grades_df)
    except OSError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_dashboard", dept=dept))

    if student_id_val and student_id_val != "nan":
        delete_student_photo(student_id_val)

    flash(f'Student "{student_name}" deleted.', "success")
    return redirect(url_for("admin_dashboard", dept=dept, filter_class=filter_class))


# ── Admin: Approval dashboard ──────────────────────────────────────────────────

@app.route("/admin/approve_scores", methods=["GET", "POST"])
def approve_scores():
    """
    Redirect old admin approval URL to HOD review (migration endpoint).
    Preserves GET parameters for seamless transition.
    """
    return redirect(url_for("hod_review",
                           class_label=request.args.get("class_label"),
                           term=request.args.get("term")))


@app.route("/admin/student_preview/<student_id>")
def admin_student_preview(student_id):
    """
    Admin preview of a student's report card.
    Shows all available scores regardless of approval status so the HOD can
    review grades before deciding whether to approve or request changes.
    """
    guard = _admin_required()
    if guard:
        return guard

    try:
        students_df, grades_df = load_sheets()
    except (FileNotFoundError, OSError) as exc:
        flash(str(exc), "error")
        return redirect(url_for("approve_scores"))

    student_info = get_student_info(students_df, student_id)
    if student_info is None:
        flash(f'Student "{student_id}" not found.', "error")
        return redirect(url_for("approve_scores"))

    # No approval gate — show all available term data
    academic_year = str(student_info.get("AcademicYear") or CURRENT_ACADEMIC_YEAR)
    valid_terms = valid_terms_for_class(student_info.get("ClassLabel", ""))
    all_terms = get_all_terms(grades_df, student_id, valid_terms, academic_year)

    completed = [t for t in all_terms.values() if t is not None]
    if completed:
        ytd_avg    = round(
            sum(float(t["FinalReport"]) for t in completed) / len(completed), 2
        )
        ytd_passed = ytd_avg >= PASS_THRESHOLD
    else:
        ytd_avg    = None
        ytd_passed = False

    return render_template(
        "report.html",
        student       = student_info,
        all_terms     = all_terms,
        score_cols    = SCORE_COLS,
        score_weights = SCORE_WEIGHTS,
        ytd_avg       = ytd_avg,
        ytd_passed    = ytd_passed,
        threshold     = PASS_THRESHOLD,
        valid_terms   = valid_terms,
        default_term  = get_latest_released_term(all_terms, valid_terms),
        preview_mode  = True,
        class_teacher = get_class_teacher("en", student_info.get("ClassLabel", "")),
    )



# ══════════════════════════════════════════════════════════════════════════════
# ── Chinese Department: helpers ───────────────────────────────────────────────
# ══════════════════════════════════════════════════════════════════════════════

def init_cn_excel() -> None:
    """
    Create chinese_grades.xlsx with two empty sheets if the file is absent.
    Students sheet: StudentID | Name in Chinese | Name in English |
                    ClassLabel | ParentPassword
    Grades sheet:   StudentID | Term | Conduct | CP | HW_ASS | QUIZ |
                    MidTerm | Final | FinalReport | Status
    """
    if os.path.exists(CN_EXCEL_PATH):
        return
    students_df = pd.DataFrame(columns=CN_STUDENT_COLUMNS)
    grades_df   = pd.DataFrame(columns=[
        "StudentID", "Term", "Conduct", "CP", "HW_ASS",
        "QUIZ", "MidTerm", "Final", "FinalReport", "Status",
    ])
    with pd.ExcelWriter(CN_EXCEL_PATH, engine="openpyxl") as writer:
        students_df.to_excel(writer, sheet_name="Students", index=False)
        grades_df.to_excel(writer,   sheet_name="Grades",   index=False)
        pd.DataFrame(columns=[
            "StudentID", "Term", "Approved", "RequestNote", "AcademicYear"
        ]).to_excel(writer, sheet_name="ApprovalStatus", index=False)


def load_cn_sheets():
    """
    Load Chinese student and grade data from chinese_grades.xlsx.
    Supports both the current Students/Grades layout and the legacy Sheet1
    roster whose class is stored in the Level column.
    Returns (students_df, grades_df).
    """
    if not os.path.exists(CN_EXCEL_PATH):
        init_cn_excel()
    try:
        workbook = pd.ExcelFile(CN_EXCEL_PATH, engine="openpyxl")
        student_sheet = (
            "Students" if "Students" in workbook.sheet_names
            else workbook.sheet_names[0]
        )
        students_df = pd.read_excel(
            CN_EXCEL_PATH,
            sheet_name=student_sheet,
            engine="openpyxl",
            dtype={
                "StudentID": str,
                "Name in Chinese": str,
                "Name in English": str,
                "ClassLabel": str,
                "ParentPassword": str,
                "No": str,
                "Name": str,
                "Class": str,
                "Password": str,
                "Level": str,
            },
        )
        if "StudentID" not in students_df and "No" not in students_df and "ID" in students_df:
            students_df["StudentID"] = students_df["ID"]
        students_df.rename(
            columns={
                "StudentID": "No",
                "Name in English": "Name",
                "ClassLabel": "Class",
                "ParentPassword": "Password",
            },
            inplace=True,
        )
        if "Name in Chinese" not in students_df:
            students_df["Name in Chinese"] = ""
        if "Class" not in students_df and "Level" in students_df:
            students_df["Class"] = students_df["Level"]
        for required_column in ("No", "Name", "Class", "Password"):
            if required_column not in students_df:
                students_df[required_column] = ""
        if "Grades" in workbook.sheet_names:
            grades_df = pd.read_excel(
                CN_EXCEL_PATH,
                sheet_name="Grades",
                engine="openpyxl",
                dtype={"No": str, "StudentID": str, "Status": str},
            )
            if "No" not in grades_df and "StudentID" in grades_df:
                grades_df.rename(
                    columns={
                        "StudentID": "No",
                        "Conduct": "Behavior",
                        "HW_ASS": "Homework",
                        "QUIZ": "Quiz",
                        "Final": "FinalTest",
                        "FinalReport": "TotalGrade",
                    },
                    inplace=True,
                )
            for required_column in [*CN_SCORE_COLS, "TotalGrade", "Status"]:
                if required_column not in grades_df:
                    grades_df[required_column] = ""
        else:
            grades_df = pd.DataFrame(columns=[
                "No", "Term", "Behavior", "CP", "Homework",
                "Quiz", "MidTerm", "FinalTest", "TotalGrade", "Status",
            ])
        return students_df, grades_df
    except PermissionError:
        raise OSError(
            "chinese_grades.xlsx appears to be open in another program. "
            "Please close it and try again."
        )
    except (IndexError, ValueError) as exc:
        raise OSError(f"Cannot read chinese_grades.xlsx: {exc}")


def load_cn_approval() -> pd.DataFrame:
    """Load Chinese Department approval records without changing score data."""
    if not os.path.exists(CN_EXCEL_PATH):
        return pd.DataFrame(columns=[
            "StudentID", "Term", "Approved", "RequestNote", "AcademicYear"
        ])
    try:
        df = pd.read_excel(
            CN_EXCEL_PATH,
            sheet_name="ApprovalStatus",
            engine="openpyxl",
            dtype={"StudentID": str, "RequestNote": str},
        )
    except ValueError:
        return pd.DataFrame(columns=[
            "StudentID", "Term", "Approved", "RequestNote", "AcademicYear"
        ])
    except PermissionError as exc:
        raise OSError(
            "chinese_grades.xlsx appears to be open in another program. "
            "Please close it and try again."
        ) from exc

    if "StudentID" not in df.columns:
        return pd.DataFrame(columns=[
            "StudentID", "Term", "Approved", "RequestNote", "AcademicYear"
        ])
    if "RequestNote" not in df.columns:
        df["RequestNote"] = ""
    df["RequestNote"] = df["RequestNote"].fillna("")
    if "AcademicYear" not in df.columns:
        df["AcademicYear"] = CURRENT_ACADEMIC_YEAR
    df["AcademicYear"] = (
        df["AcademicYear"].fillna("").astype(str).str.strip()
        .replace("", CURRENT_ACADEMIC_YEAR)
    )
    return df


def save_cn_approval(approval_df: pd.DataFrame) -> None:
    """Update only ApprovalStatus in Chinese workbook, preserving all other sheets."""
    if not os.path.exists(CN_EXCEL_PATH):
        raise OSError("chinese_grades.xlsx was not found.")

    temp_path = f"{CN_EXCEL_PATH}.approval.tmp.xlsx"
    try:
        workbook = load_workbook(CN_EXCEL_PATH)
        if "ApprovalStatus" in workbook.sheetnames:
            workbook.remove(workbook["ApprovalStatus"])
        sheet = workbook.create_sheet("ApprovalStatus")
        columns = [
            "StudentID", "Term", "Approved", "RequestNote", "AcademicYear"
        ]
        sheet.append(columns)
        for row in approval_df.reindex(columns=columns).itertuples(
            index=False, name=None
        ):
            sheet.append([
                "" if pd.isna(value) else value
                for value in row
            ])
        workbook.save(temp_path)
        workbook.close()
        os.replace(temp_path, CN_EXCEL_PATH)
    except PermissionError:
        if os.path.exists(temp_path):
            os.remove(temp_path)
        raise OSError(
            "Cannot save chinese_grades.xlsx — the file is open in another "
            "program. Please close it and try again."
        )


def cn_calc_total(scores: dict) -> float:
    """
    Weighted total grade for the Chinese department.
    Behavior 5% | CP 5% | Homework 15% | Quiz 15% | MidTerm 25% | Final 35%
    """
    return float(rounded_contribution_total(
        scores,
        CN_SCORE_COLS,
        CN_SCORE_WEIGHTS,
    ))


def cn_letter_grade(score: float) -> tuple:
    """
    Return (letter, label, gp_range) for a Chinese department score.
    """
    score = round_score_up(score)
    if score >= 85:
        return "A", "Excellent",  "3.60 – 4.00"
    elif score >= 70:
        return "B", "Very Good",  "3.00 – 3.59"
    elif score >= 60:
        return "C", "Good",       "2.00 – 2.99"
    elif score >= PASS_THRESHOLD:
        return "D", "Average",    "1.00 – 1.99"
    else:
        return "F", "Failure",    "0.00 – 0.99"


app.jinja_env.globals["cn_letter_grade"] = cn_letter_grade


def cn_enrich_grade(grade):
    """Add the exact rounded display score and letter grade used by Chinese reports."""
    if grade is None:
        return None
    total = rounded_contribution_total(
        grade,
        CN_SCORE_COLS,
        CN_SCORE_WEIGHTS,
    )
    letter = cn_letter_grade(total)[0]
    return {
        **grade,
        "DisplayScore": total,
        "LetterGrade": letter,
    }


def cn_get_students_by_name(students_df: pd.DataFrame, name: str) -> list:
    """Find Chinese-department students by their English parent-facing name."""
    sanitized = name.strip().lower()
    english_names = students_df["Name"].astype(str).str.strip().str.lower()
    mask = english_names == sanitized
    return students_df[mask].to_dict(orient="records")


def cn_get_student_by_no(students_df: pd.DataFrame, no: str):
    """Return a Chinese student record by No, or None."""
    mask = students_df["No"].astype(str).str.strip() == str(no).strip()
    match = students_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def cn_get_student_by_name_and_class(students_df: pd.DataFrame,
                                     name: str, class_label: str):
    """Disambiguate by parent-facing English name and class."""
    sanitized = name.strip().lower()
    english_names = students_df["Name"].astype(str).str.strip().str.lower()
    mask = (
        (english_names == sanitized) &
        (students_df["Class"].astype(str).str.strip() == class_label.strip())
    )
    match = students_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def cn_get_term(grades_df: pd.DataFrame, no: str, term: int):
    """Return a specific term's grade row for a Chinese student, or None."""
    try:
        mask = (
            (grades_df["No"].astype(str).str.strip() == str(no).strip()) &
            (grades_df["Term"].astype(int) == int(term))
        )
    except (KeyError, ValueError):
        return None
    match = grades_df[mask]
    if match.empty:
        return None
    return match.iloc[0].to_dict()


def cn_get_all_terms(grades_df: pd.DataFrame, no: str) -> dict:
    """Return {1: row_or_None, 2: ..., 3: ..., 4: ...} for a Chinese student."""
    return {t: cn_get_term(grades_df, no, t) for t in CN_VALID_TERMS}


def save_cn_sheets(students_df: pd.DataFrame, grades_df: pd.DataFrame,
                   approval_df: pd.DataFrame | None = None) -> None:
    """
    Persist CN Students and Grades back to chinese_grades.xlsx.
    Preserves the Teachers sheet and approval records.
    """
    teachers_df = load_cn_teachers()
    if approval_df is None:
        approval_df = load_cn_approval()
    students_to_save = pd.DataFrame({
        "StudentID": students_df["No"].fillna("").astype(str),
        "Name in Chinese": students_df["Name in Chinese"].fillna("").astype(str),
        "Name in English": students_df["Name"].fillna("").astype(str),
        "ClassLabel": students_df["Class"].fillna("").astype(str),
        "ParentPassword": students_df["Password"].fillna("").astype(str),
    })
    grades_to_save = pd.DataFrame({
        "StudentID": grades_df["No"].fillna("").astype(str)
            if "No" in grades_df else "",
        "Term": grades_df["Term"].fillna("")
            if "Term" in grades_df else "",
        "Conduct": grades_df["Behavior"].fillna("")
            if "Behavior" in grades_df else "",
        "CP": grades_df["CP"].fillna("")
            if "CP" in grades_df else "",
        "HW_ASS": grades_df["Homework"].fillna("")
            if "Homework" in grades_df else "",
        "QUIZ": grades_df["Quiz"].fillna("")
            if "Quiz" in grades_df else "",
        "MidTerm": grades_df["MidTerm"].fillna("")
            if "MidTerm" in grades_df else "",
        "Final": grades_df["FinalTest"].fillna("")
            if "FinalTest" in grades_df else "",
        "FinalReport": grades_df["TotalGrade"].fillna("")
            if "TotalGrade" in grades_df else "",
        "Status": grades_df["Status"].fillna("")
            if "Status" in grades_df else "",
    })
    try:
        with pd.ExcelWriter(CN_EXCEL_PATH, engine="openpyxl") as writer:
            students_to_save.to_excel(writer, sheet_name="Students", index=False)
            grades_to_save.to_excel(writer, sheet_name="Grades", index=False)
            if not teachers_df.empty:
                teachers_df.to_excel(writer, sheet_name="Teachers", index=False)
            approval_df.to_excel(
                writer, sheet_name="ApprovalStatus", index=False
            )
    except PermissionError:
        raise OSError(
            "Cannot save chinese_grades.xlsx — the file is open in another program. "
            "Please close it and try again."
        )


# ── Chinese Department: routes ────────────────────────────────────────────────

@app.route("/cn/login", methods=["GET", "POST"])
def cn_login():
    if request.method == "POST":
        student_name = request.form.get("student_name", "").strip()
        password     = request.form.get("password",     "").strip()
        class_label  = request.form.get("class_label",  "").strip()

        try:
            students_df, _ = load_cn_sheets()
        except OSError as exc:
            flash(str(exc), "error")
            return render_template("login_chinese.html")

        matching = cn_get_students_by_name(students_df, student_name)

        if not matching:
            flash("Student not found. Please check the name and try again.", "error")
            return render_template("login_chinese.html")

        # ── Handle duplicate names ──────────────────────────────────────────────
        if len(matching) > 1:
            if class_label:
                student_info = cn_get_student_by_name_and_class(
                    students_df, student_name, class_label
                )
                if student_info is None:
                    flash(
                        f"No student named '{student_name}' found in class '{class_label}'.",
                        "error",
                    )
                    matching_classes = sorted(
                        set(s.get("Class", "") for s in matching)
                    )
                    return render_template(
                        "login_chinese.html",
                        prefill_name=student_name,
                        prefill_class=class_label,
                        show_class_selector=True,
                        matching_classes=matching_classes,
                    )
            else:
                matching_classes = sorted(
                    set(s.get("Class", "") for s in matching)
                )
                return render_template(
                    "login_chinese.html",
                    prefill_name=student_name,
                    show_class_selector=True,
                    matching_classes=matching_classes,
                )
        else:
            student_info = matching[0]

        # ── Validate password ───────────────────────────────────────────────────
        if str(student_info.get("Password", "")).strip() != password:
            flash("Incorrect password.", "error")
            return render_template("login_chinese.html", prefill_name=student_name)

        session["cn_student_no"] = str(student_info.get("No", "")).strip()
        session["department"]    = "chinese"
        return redirect(url_for("cn_report"))

    return render_template("login_chinese.html")


@app.route("/cn/report")
def cn_report():
    if "cn_student_no" not in session:
        flash("Please log in to view the report.", "warning")
        return redirect(url_for("cn_login"))

    try:
        students_df, grades_df = load_cn_sheets()
    except OSError as exc:
        flash(str(exc), "error")
        return redirect(url_for("cn_login"))

    student_info = cn_get_student_by_no(students_df, session["cn_student_no"])
    if student_info is None:
        flash("Student record not found.", "error")
        session.pop("cn_student_no", None)
        return redirect(url_for("cn_login"))

    all_terms = cn_get_all_terms(grades_df, session["cn_student_no"])
    all_terms = {
        term: cn_enrich_grade(grade)
        for term, grade in all_terms.items()
    }
    approval_df = load_cn_approval()
    academic_year = CURRENT_ACADEMIC_YEAR
    all_terms = {
        term: (
            grade
            if grade is not None
            and is_approved(
                approval_df,
                session["cn_student_no"],
                term,
                academic_year,
            )
            else None
        )
        for term, grade in all_terms.items()
    }

    # YTD average — skip WF/AU rows
    completed = [
        t for t in all_terms.values()
        if t is not None
        and str(t.get("Status", "")).strip().upper() not in ("WF", "AU")
    ]
    if completed:
        ytd_avg = round(
            sum(int(t["DisplayScore"]) for t in completed) / len(completed), 2
        )
        ytd_passed = ytd_avg >= CN_PASS_THRESHOLD
    else:
        ytd_avg    = None
        ytd_passed = False

    return render_template(
        "report_chinese.html",
        student       = student_info,
        all_terms     = all_terms,
        score_cols    = CN_SCORE_COLS,
        score_weights = CN_SCORE_WEIGHTS,
        ytd_avg       = ytd_avg,
        ytd_passed    = ytd_passed,
        threshold     = CN_PASS_THRESHOLD,
        valid_terms   = CN_VALID_TERMS,
        default_term  = get_latest_released_term(all_terms, CN_VALID_TERMS),
        report_generated = report_generated_date(CN_EXCEL_PATH),
        student_photo_url = get_student_photo_url(student_info.get("No", "")),
        class_teacher = get_class_teacher("cn", student_info.get("Class", "")),
    )


@app.route("/cn/logout")
def cn_logout():
    session.pop("cn_student_no", None)
    session.pop("department",    None)
    flash("You have been logged out.", "info")
    return redirect(url_for("cn_login"))


# ── Entry point ────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app.run(debug=False)
