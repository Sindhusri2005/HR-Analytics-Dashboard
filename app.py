import io
import math
import os
import re
import uuid
import zipfile
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
import pandas as pd
from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}
MAX_UPLOAD_MB = 32

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024

# Server-side dataset store keyed by dataset_id (avoids cookie size limits and
# keeps all state strictly tied to the user's uploaded Excel workbook).
DATASET_STORE: Dict[str, Dict[str, Any]] = {}

ROLE_DEFINITIONS: Dict[str, Dict[str, Any]] = {
    "employee_id": {
        "label": "Employee ID",
        "required_for": "Unique employee identification & search",
        "exact_terms": [
            "empid",
            "emp id",
            "employee id",
            "employeeid",
            "staff id",
            "staffid",
            "worker id",
            "employee number",
            "emp number",
            "emp no",
            "employee no",
            "personnel id",
            "badge id",
            "id",
        ],
        "partial_terms": ["emp id", "employee id", "staff id", "empno", "badge"],
        "kind": "identifier",
    },
    "name": {
        "label": "Employee Name",
        "required_for": "Employee search & data preview",
        "exact_terms": [
            "name",
            "employee name",
            "employeename",
            "full name",
            "fullname",
            "emp name",
            "staff name",
            "worker name",
        ],
        "partial_terms": ["full name", "employee name", "emp name", "staff name"],
        "kind": "text",
    },
    "department": {
        "label": "Department",
        "required_for": "Department filter, headcount & attrition charts",
        "exact_terms": [
            "department",
            "dept",
            "department name",
            "dept name",
            "business unit",
            "division",
            "org unit",
            "team",
            "function",
        ],
        "partial_terms": ["department", "dept", "division", "business unit"],
        "kind": "categorical",
    },
    "gender": {
        "label": "Gender",
        "required_for": "Male/Female KPIs, Gender filter & Pie Chart",
        "exact_terms": ["gender", "sex", "employee gender", "emp gender"],
        "partial_terms": ["gender", "sex"],
        "kind": "categorical",
    },
    "age": {
        "label": "Age",
        "required_for": "Average Age KPI, Age filter & Histogram",
        "exact_terms": ["age", "employee age", "emp age", "years old"],
        "partial_terms": ["age"],
        "kind": "numeric",
    },
    "salary": {
        "label": "Salary / Income",
        "required_for": "Average Salary KPI & Salary visualizations",
        "exact_terms": [
            "salary",
            "monthly income",
            "monthlyincome",
            "monthly salary",
            "annual salary",
            "income",
            "compensation",
            "pay",
            "base pay",
            "gross pay",
            "ctc",
            "wage",
            "remuneration",
            "monthly rate",
            "monthlyrate",
        ],
        "partial_terms": [
            "salary",
            "income",
            "compensation",
            "ctc",
            "pay",
            "wage",
        ],
        "kind": "numeric",
    },
    "attrition": {
        "label": "Attrition / Status",
        "required_for": "Active Employees, Attrition Count & Attrition Rate KPIs",
        "exact_terms": [
            "attrition",
            "employment status",
            "employee status",
            "status",
            "attrition flag",
            "left",
            "resigned",
            "terminated",
            "turnover",
            "churn",
            "active",
            "is active",
            "separated",
            "exit",
        ],
        "partial_terms": [
            "attrition",
            "status",
            "resign",
            "terminat",
            "turnover",
            "churn",
            "exit",
        ],
        "kind": "categorical",
    },
    "job_role": {
        "label": "Job Role",
        "required_for": "Job Role filter & Horizontal Bar Chart",
        "exact_terms": [
            "job role",
            "jobrole",
            "role",
            "job title",
            "jobtitle",
            "title",
            "position",
            "designation",
            "occupation",
        ],
        "partial_terms": ["job role", "job title", "designation", "position", "role"],
        "kind": "categorical",
    },
    "education": {
        "label": "Education",
        "required_for": "Education Distribution Pie Chart",
        "exact_terms": [
            "education",
            "education level",
            "education field",
            "educationfield",
            "qualification",
            "degree",
            "highest degree",
            "academic qualification",
        ],
        "partial_terms": ["education", "qualification", "degree"],
        "kind": "categorical",
    },
    "location": {
        "label": "Location",
        "required_for": "Employee Count by Location Bar Chart",
        "exact_terms": [
            "location",
            "work location",
            "office location",
            "city",
            "office",
            "branch",
            "site",
            "country",
            "region",
            "state",
        ],
        "partial_terms": ["location", "city", "office", "branch", "site", "region"],
        "kind": "categorical",
    },
}

CORE_ROLES = ["department", "gender", "age", "salary", "attrition", "job_role"]

ATTRITION_POSITIVE_TOKENS = {
    "yes",
    "y",
    "true",
    "1",
    "1.0",
    "left",
    "resigned",
    "terminated",
    "attrited",
    "exited",
    "exit",
    "inactive",
    "separated",
    "churned",
    "quit",
    "retired",
    "dismissed",
    "former",
    "laid off",
}

ATTRITION_ACTIVE_TOKENS = {
    "no",
    "n",
    "false",
    "0",
    "0.0",
    "active",
    "retained",
    "current",
    "employed",
    "working",
    "stayed",
    "present",
    "on roll",
    "onroll",
}

MALE_TOKENS = {"m", "male", "man", "men", "boy"}
FEMALE_TOKENS = {"f", "female", "woman", "women", "girl"}


def allowed_file(filename: str) -> bool:
    _, ext = os.path.splitext(filename.lower())
    return ext in ALLOWED_EXTENSIONS


def normalize_col_name(col: str) -> str:
    """Split camelCase/PascalCase and normalize separators to lowercase spaces."""
    s = str(col).strip()
    s = re.sub(r"([a-z0-9])([A-Z])", r"\1 \2", s)
    s = re.sub(r"[_\-./]+", " ", s)
    s = re.sub(r"\s+", " ", s)
    return s.lower().strip()


def parse_numeric_series(series: pd.Series) -> pd.Series:
    """Convert numeric or currency/comma-formatted string series into floats."""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce")

    def clean_val(val: Any) -> Any:
        if pd.isna(val):
            return np.nan
        if isinstance(val, (int, float, np.number)):
            return float(val)
        txt = str(val).strip()
        if not txt or txt.lower() in {"nan", "none", "null", "n/a", "na", "-"}:
            return np.nan
        # Handle accounting negative format like (1,200)
        negative = False
        if txt.startswith("(") and txt.endswith(")"):
            negative = True
            txt = txt[1:-1].strip()
        # Remove common currency symbols, commas, and spaces
        txt = re.sub(r"[$€£¥₹,\s]", "", txt)
        # Strip trailing/leading non-numeric words like 'USD' or 'INR'
        txt = re.sub(r"^(usd|eur|gbp|inr|cad|aud)", "", txt, flags=re.IGNORECASE)
        txt = re.sub(r"(usd|eur|gbp|inr|cad|aud)$", "", txt, flags=re.IGNORECASE)
        try:
            num = float(txt)
            return -num if negative else num
        except ValueError:
            return np.nan

    return pd.to_numeric(series.map(clean_val), errors="coerce")


def is_effectively_numeric(series: pd.Series) -> bool:
    """Return True if at least 75% of non-null entries parse cleanly as numbers."""
    non_null = series.dropna()
    if len(non_null) == 0:
        return False
    if pd.api.types.is_bool_dtype(series):
        return False
    parsed = parse_numeric_series(non_null)
    return (parsed.notna().sum() / len(non_null)) >= 0.75


def detect_header_row(file_path: str, sheet_name: str) -> int:
    """
    Detect the most likely header row index (0-based) within the first 15 rows.
    Handles workbooks that start with title banners or blank rows.
    """
    try:
        preview = pd.read_excel(
            file_path,
            sheet_name=sheet_name,
            header=None,
            nrows=15,
            engine="openpyxl",
        )
    except Exception:
        return 0

    if preview.empty:
        return 0

    best_row = 0
    best_score = -1.0

    for idx in range(len(preview)):
        row = preview.iloc[idx]
        non_null = [v for v in row.tolist() if pd.notna(v) and str(v).strip() != ""]
        if not non_null:
            continue
        str_count = sum(1 for v in non_null if isinstance(v, str) and not v.strip().isdigit())
        unique_ratio = len({str(v).strip().lower() for v in non_null}) / max(len(non_null), 1)
        # Prefer rows with multiple distinct string headers
        score = len(non_null) * 1.5 + str_count * 1.2 + unique_ratio * 2.0 - (idx * 0.15)
        if idx == 0 and len(non_null) >= 3 and str_count >= max(2, int(len(non_null) * 0.6)):
            return 0
        if score > best_score and len(non_null) >= 2:
            best_score = score
            best_row = idx

    return best_row


def get_workbook_sheets(file_path: str) -> List[str]:
    """Safely extract sheet names from an Excel workbook."""
    wb = None
    try:
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        return list(wb.sheetnames)
    finally:
        if wb is not None:
            wb.close()


def read_and_clean_sheet(
    file_path: str, sheet_name: str
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """Read a worksheet, detect header row, clean missing/duplicate data, return stats."""
    header_row = detect_header_row(file_path, sheet_name)

    with pd.ExcelFile(file_path, engine="openpyxl") as xl:
        df = pd.read_excel(xl, sheet_name=sheet_name, header=header_row)

    if df is None or len(df.columns) == 0:
        raise ValueError(f"Worksheet '{sheet_name}' is completely empty.")

    # Drop completely empty rows first; detect header-only sheets before dropping empty columns
    df = df.dropna(how="all")
    if len(df) == 0:
        non_unnamed_cols = [c for c in df.columns if not str(c).startswith("Unnamed:")]
        if non_unnamed_cols:
            raise ValueError(
                f"Worksheet '{sheet_name}' has headers ({len(non_unnamed_cols)} columns) but 0 employee data rows."
            )
        raise ValueError(f"Worksheet '{sheet_name}' is completely empty.")

    df = df.dropna(how="all", axis=1)
    if len(df.columns) == 0:
        raise ValueError(f"Worksheet '{sheet_name}' contains no readable columns.")

    # Clean column names and remove empty 'Unnamed' columns
    cleaned_cols: List[str] = []
    seen_counts: Dict[str, int] = {}
    cols_to_keep: List[Any] = []

    for col in df.columns:
        col_str = str(col).strip()
        if col_str.startswith("Unnamed:") and df[col].dropna().empty:
            continue
        if not col_str or col_str.lower() == "nan":
            col_str = "Column"
        if col_str in seen_counts:
            seen_counts[col_str] += 1
            unique_name = f"{col_str} ({seen_counts[col_str]})"
        else:
            seen_counts[col_str] = 1
            unique_name = col_str
        cols_to_keep.append(col)
        cleaned_cols.append(unique_name)

    df = df[cols_to_keep].copy()
    df.columns = cleaned_cols

    raw_rows = int(len(df))
    if raw_rows == 0:
        raise ValueError(
            f"Worksheet '{sheet_name}' has headers ({len(df.columns)} columns) but 0 employee data rows."
        )

    # Strip whitespace in object/string columns while keeping NaNs intact
    for col in df.columns:
        if df[col].dtype == object or pd.api.types.is_string_dtype(df[col]):
            df[col] = df[col].map(
                lambda x: x.strip() if isinstance(x, str) else x
            )
            df[col] = df[col].replace({"": np.nan, "nan": np.nan, "NaN": np.nan, "NULL": np.nan, "null": np.nan})

    # Re-drop any rows that became all NaN after blank string cleanup
    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty:
        raise ValueError(f"Worksheet '{sheet_name}' contains only blank values.")

    rows_before_dedup = int(len(df))
    df = df.drop_duplicates().reset_index(drop=True)
    duplicates_removed = rows_before_dedup - int(len(df))

    missing_by_col = {col: int(df[col].isna().sum()) for col in df.columns}
    total_missing = sum(missing_by_col.values())

    column_profiles = []
    for col in df.columns:
        series = df[col]
        non_null = series.dropna()
        if pd.api.types.is_datetime64_any_dtype(series):
            inferred_type = "date"
        elif is_effectively_numeric(series):
            inferred_type = "numeric"
        else:
            inferred_type = "categorical" if non_null.nunique() <= max(25, len(df) * 0.3) else "text"

        column_profiles.append(
            {
                "name": col,
                "inferred_type": inferred_type,
                "non_null_count": int(len(non_null)),
                "missing_count": int(missing_by_col[col]),
                "unique_count": int(non_null.nunique()),
            }
        )

    quality_stats = {
        "header_row_detected": header_row + 1,
        "raw_rows": raw_rows,
        "cleaned_rows": int(len(df)),
        "column_count": int(len(df.columns)),
        "duplicates_removed": int(duplicates_removed),
        "total_missing_values": int(total_missing),
        "columns": column_profiles,
    }

    return df, quality_stats


def score_column_for_role(col_name: str, series: pd.Series, role: str) -> float:
    """Compute heuristic match score (0.0 to 1.0+) between a DataFrame column and an HR semantic role."""
    norm = normalize_col_name(col_name)
    cfg = ROLE_DEFINITIONS[role]
    score = 0.0

    if norm in cfg["exact_terms"]:
        score = 0.92
    else:
        for term in cfg["partial_terms"]:
            if term in norm:
                score = max(score, 0.72)
                break

    if score == 0.0:
        # Check token overlap for multi-word headers like "Total Monthly Income"
        norm_tokens = set(norm.split())
        for term in cfg["exact_terms"]:
            term_tokens = set(term.split())
            if term_tokens and term_tokens.issubset(norm_tokens):
                score = max(score, 0.78)

    if score == 0.0:
        return 0.0

    # Data-content validation & adjustments
    non_null = series.dropna()
    if len(non_null) == 0:
        return score * 0.5

    if role == "age":
        nums = parse_numeric_series(non_null).dropna()
        if len(nums) / len(non_null) < 0.7:
            return 0.05
        median_val = float(nums.median())
        if 16 <= median_val <= 85 and float(nums.max()) <= 110:
            score += 0.08
        else:
            score -= 0.35

    elif role == "salary":
        nums = parse_numeric_series(non_null).dropna()
        if len(nums) / len(non_null) < 0.7:
            return 0.05
        if float(nums.median()) >= 100:
            score += 0.08
        elif float(nums.max()) <= 100:
            # Unlikely to be salary if all numbers <= 100 (e.g., age or rating)
            score -= 0.25

    elif role == "gender":
        vals = {str(v).strip().lower() for v in non_null.unique()}
        recognized = sum(1 for v in vals if v in MALE_TOKENS or v in FEMALE_TOKENS)
        if recognized >= 1 and len(vals) <= 8:
            score += 0.08
        elif len(vals) > 12:
            score -= 0.4

    elif role == "attrition":
        vals = {str(v).strip().lower() for v in non_null.unique()}
        recognized = sum(
            1
            for v in vals
            if v in ATTRITION_POSITIVE_TOKENS or v in ATTRITION_ACTIVE_TOKENS
        )
        if recognized >= 1 and len(vals) <= 10:
            score += 0.08
        elif len(vals) > 15:
            score -= 0.4

    elif role == "employee_id":
        uniqueness = non_null.nunique() / max(len(non_null), 1)
        if uniqueness >= 0.7:
            score += 0.06

    elif role in {"department", "job_role", "education", "location"}:
        if is_effectively_numeric(series):
            score -= 0.35

    return max(0.0, min(1.0, score))


def detect_columns(df: pd.DataFrame) -> Tuple[Dict[str, Optional[str]], Dict[str, str], List[str]]:
    """
    Intelligently map uploaded Excel columns to HR semantic roles using
    greedy highest-score bipartite matching.
    """
    candidates: List[Tuple[float, str, str]] = []
    for role in ROLE_DEFINITIONS:
        for col in df.columns:
            sc = score_column_for_role(col, df[col], role)
            if sc >= 0.45:
                candidates.append((sc, role, col))

    candidates.sort(key=lambda item: item[0], reverse=True)

    mapping: Dict[str, Optional[str]] = {role: None for role in ROLE_DEFINITIONS}
    confidence: Dict[str, str] = {role: "none" for role in ROLE_DEFINITIONS}
    used_cols = set()

    for sc, role, col in candidates:
        if mapping[role] is not None or col in used_cols:
            continue
        mapping[role] = col
        used_cols.add(col)
        if sc >= 0.82:
            confidence[role] = "high"
        else:
            confidence[role] = "medium"

    uncertain_roles = [
        role
        for role in CORE_ROLES
        if mapping[role] is None or confidence[role] != "high"
    ]
    return mapping, confidence, uncertain_roles


def classify_attrition_series(
    series: pd.Series, col_name: Optional[str] = None
) -> Tuple[pd.Series, bool]:
    """
    Classify an attrition/status column into boolean Series:
    True = attrited/left, False = active/retained, NaN = unknown/uninterpretable.
    Returns (classified_series, is_interpretable).
    """
    norm_col = normalize_col_name(col_name) if col_name else ""
    positive_retention_col = any(
        tok in norm_col for tok in ("active", "retained", "employed")
    ) and not any(
        tok in norm_col for tok in ("attrit", "inactive", "terminat", "resign", "left", "exit", "churn")
    )
    boolean_yes_tokens = {"yes", "y", "true", "1", "1.0"}
    boolean_no_tokens = {"no", "n", "false", "0", "0.0"}

    def classify_val(val: Any) -> Any:
        if pd.isna(val):
            return np.nan
        s = str(val).strip().lower()
        if positive_retention_col:
            if s in boolean_yes_tokens:
                return False
            if s in boolean_no_tokens:
                return True
        if s in ATTRITION_POSITIVE_TOKENS:
            return True
        if s in ATTRITION_ACTIVE_TOKENS:
            return False
        # Partial word check for phrases like "Voluntary Termination" or "Active Employee"
        if any(tok in s for tok in ("resign", "terminat", "attrit", "left", "exit", "inactive", "separat")):
            return True
        if "active" in s or "current" in s or "employ" in s:
            return False
        return np.nan

    classified = series.map(classify_val)
    non_null_input = int(series.notna().sum())
    recognized = int(classified.notna().sum())
    is_valid = non_null_input > 0 and (recognized / non_null_input) >= 0.5
    return classified, is_valid


def classify_gender_series(series: pd.Series) -> Tuple[pd.Series, bool]:
    """Normalize gender strings into 'Male', 'Female', 'Other', or NaN."""
    def norm_gender(val: Any) -> Any:
        if pd.isna(val):
            return np.nan
        s = str(val).strip().lower()
        if s in MALE_TOKENS:
            return "Male"
        if s in FEMALE_TOKENS:
            return "Female"
        return "Other"

    classified = series.map(norm_gender)
    known_mf = int(((classified == "Male") | (classified == "Female")).sum())
    is_valid = known_mf > 0
    return classified, is_valid


def apply_filters(
    df: pd.DataFrame, mapping: Dict[str, Optional[str]], filters: Dict[str, Any]
) -> pd.DataFrame:
    """Apply department, gender, job_role, age_min/max, and free-text search filters."""
    filtered = df.copy()

    dept_col = mapping.get("department")
    if dept_col and dept_col in filtered.columns and filters.get("department"):
        val = str(filters["department"]).strip()
        if val and val.lower() != "all":
            filtered = filtered[
                filtered[dept_col].fillna("Not Specified").astype(str) == val
            ]

    gender_col = mapping.get("gender")
    if gender_col and gender_col in filtered.columns and filters.get("gender"):
        val = str(filters["gender"]).strip()
        if val and val.lower() != "all":
            filtered = filtered[
                filtered[gender_col].fillna("Not Specified").astype(str) == val
            ]

    role_col = mapping.get("job_role")
    if role_col and role_col in filtered.columns and filters.get("job_role"):
        val = str(filters["job_role"]).strip()
        if val and val.lower() != "all":
            filtered = filtered[
                filtered[role_col].fillna("Not Specified").astype(str) == val
            ]

    age_col = mapping.get("age")
    if age_col and age_col in filtered.columns:
        age_min = filters.get("age_min")
        age_max = filters.get("age_max")
        if age_min is not None and str(age_min).strip() != "":
            try:
                min_v = float(age_min)
                ages = parse_numeric_series(filtered[age_col])
                filtered = filtered[ages >= min_v]
            except ValueError:
                pass
        if age_max is not None and str(age_max).strip() != "":
            try:
                max_v = float(age_max)
                ages = parse_numeric_series(filtered[age_col])
                filtered = filtered[ages <= max_v]
            except ValueError:
                pass

    search = str(filters.get("search") or "").strip().lower()
    if search:
        search_cols = [
            mapping.get(k)
            for k in ("employee_id", "name", "department", "job_role", "location", "education")
            if mapping.get(k) and mapping.get(k) in filtered.columns
        ]
        if not search_cols:
            search_cols = list(filtered.columns)
        mask = pd.Series(False, index=filtered.index)
        for col in search_cols:
            col_mask = filtered[col].astype(str).str.lower().str.contains(re.escape(search), na=False)
            mask = mask | col_mask
        filtered = filtered[mask]

    return filtered.reset_index(drop=True)


def get_filter_options(df: pd.DataFrame, mapping: Dict[str, Optional[str]]) -> Dict[str, Any]:
    """Compute available dropdown options and age bounds from the full cleaned dataset."""
    options: Dict[str, Any] = {
        "departments": [],
        "genders": [],
        "job_roles": [],
        "age_range": None,
    }

    dept_col = mapping.get("department")
    if dept_col and dept_col in df.columns:
        vals = sorted(df[dept_col].dropna().astype(str).unique().tolist())
        options["departments"] = vals

    gender_col = mapping.get("gender")
    if gender_col and gender_col in df.columns:
        vals = sorted(df[gender_col].dropna().astype(str).unique().tolist())
        options["genders"] = vals

    role_col = mapping.get("job_role")
    if role_col and role_col in df.columns:
        vals = sorted(df[role_col].dropna().astype(str).unique().tolist())
        options["job_roles"] = vals

    age_col = mapping.get("age")
    if age_col and age_col in df.columns:
        ages = parse_numeric_series(df[age_col]).dropna()
        if not ages.empty:
            options["age_range"] = {
                "min": int(math.floor(float(ages.min()))),
                "max": int(math.ceil(float(ages.max()))),
            }

    return options


def calculate_kpis(df: pd.DataFrame, mapping: Dict[str, Optional[str]]) -> List[Dict[str, Any]]:
    """
    Calculate the 8 dynamic KPI cards strictly from the uploaded & filtered data.
    Never fabricates values when required columns are missing or unmapped.
    """
    total_employees = int(len(df))
    emp_id_col = mapping.get("employee_id")
    total_subtitle = "Filtered records"
    if emp_id_col and emp_id_col in df.columns and total_employees > 0:
        unique_ids = int(df[emp_id_col].dropna().nunique())
        total_subtitle = f"{unique_ids:,} unique IDs ({emp_id_col})"

    kpis: List[Dict[str, Any]] = [
        {
            "key": "total_employees",
            "label": "Total Employees",
            "value": total_employees,
            "formatted": f"{total_employees:,}",
            "available": True,
            "subtitle": total_subtitle,
            "mapped_column": emp_id_col,
        }
    ]

    # Attrition / Active KPIs
    attr_col = mapping.get("attrition")
    active_count: Optional[int] = None
    attrition_count: Optional[int] = None
    attrition_rate: Optional[float] = None
    attr_reason = "Map an Attrition/Status column to calculate"

    if attr_col and attr_col in df.columns:
        if total_employees == 0:
            active_count = 0
            attrition_count = 0
            attrition_rate = 0.0
        else:
            classified, is_valid = classify_attrition_series(df[attr_col], attr_col)
            if is_valid:
                attrition_count = int((classified == True).sum())  # noqa: E712
                active_count = int((classified == False).sum())  # noqa: E712
                known_total = attrition_count + active_count
                attrition_rate = round((attrition_count / known_total) * 100, 1) if known_total > 0 else 0.0
            else:
                attr_reason = f"Values in '{attr_col}' could not be parsed as Active/Attrition"

    kpis.append(
        {
            "key": "active_employees",
            "label": "Active Employees",
            "value": active_count,
            "formatted": f"{active_count:,}" if active_count is not None else "N/A",
            "available": active_count is not None,
            "subtitle": f"From '{attr_col}'" if active_count is not None else attr_reason,
            "mapped_column": attr_col,
        }
    )
    kpis.append(
        {
            "key": "attrition_count",
            "label": "Attrition Count",
            "value": attrition_count,
            "formatted": f"{attrition_count:,}" if attrition_count is not None else "N/A",
            "available": attrition_count is not None,
            "subtitle": f"Employees departed ('{attr_col}')" if attrition_count is not None else attr_reason,
            "mapped_column": attr_col,
        }
    )
    kpis.append(
        {
            "key": "attrition_rate",
            "label": "Attrition Rate",
            "value": attrition_rate,
            "formatted": f"{attrition_rate:.1f}%" if attrition_rate is not None else "N/A",
            "available": attrition_rate is not None,
            "subtitle": "Attrition / known status records" if attrition_rate is not None else attr_reason,
            "mapped_column": attr_col,
        }
    )

    # Average Age
    age_col = mapping.get("age")
    avg_age: Optional[float] = None
    age_reason = "Map an Age column to calculate"
    age_sub = ""
    if age_col and age_col in df.columns:
        ages = parse_numeric_series(df[age_col]).dropna()
        if not ages.empty:
            avg_age = round(float(ages.mean()), 1)
            age_sub = f"Range {int(ages.min())}–{int(ages.max())} yrs ('{age_col}')"
        elif total_employees == 0:
            age_reason = "No matching rows in current filter"
        else:
            age_reason = f"No valid numeric ages in '{age_col}'"

    kpis.append(
        {
            "key": "average_age",
            "label": "Average Age",
            "value": avg_age,
            "formatted": f"{avg_age:.1f} yrs" if avg_age is not None else "N/A",
            "available": avg_age is not None,
            "subtitle": age_sub if avg_age is not None else age_reason,
            "mapped_column": age_col,
        }
    )

    # Average Salary
    salary_col = mapping.get("salary")
    avg_salary: Optional[float] = None
    sal_reason = "Map a Salary/Income column to calculate"
    sal_sub = ""
    if salary_col and salary_col in df.columns:
        salaries = parse_numeric_series(df[salary_col]).dropna()
        if not salaries.empty:
            avg_salary = round(float(salaries.mean()), 2)
            sal_sub = f"Median {salaries.median():,.0f} ('{salary_col}')"
        elif total_employees == 0:
            sal_reason = "No matching rows in current filter"
        else:
            sal_reason = f"No valid numeric values in '{salary_col}'"

    kpis.append(
        {
            "key": "average_salary",
            "label": "Average Salary",
            "value": avg_salary,
            "formatted": f"{avg_salary:,.0f}" if avg_salary is not None else "N/A",
            "available": avg_salary is not None,
            "subtitle": sal_sub if avg_salary is not None else sal_reason,
            "mapped_column": salary_col,
        }
    )

    # Male & Female Employees
    gender_col = mapping.get("gender")
    male_count: Optional[int] = None
    female_count: Optional[int] = None
    gender_reason = "Map a Gender column to calculate"
    male_sub = ""
    female_sub = ""

    if gender_col and gender_col in df.columns:
        if total_employees == 0:
            male_count = 0
            female_count = 0
            male_sub = "0% of filtered"
            female_sub = "0% of filtered"
        else:
            norm_g, is_valid_g = classify_gender_series(df[gender_col])
            if is_valid_g:
                male_count = int((norm_g == "Male").sum())
                female_count = int((norm_g == "Female").sum())
                valid_g_total = int(norm_g.notna().sum()) or total_employees
                male_sub = f"{(male_count / valid_g_total) * 100:.1f}% of known gender"
                female_sub = f"{(female_count / valid_g_total) * 100:.1f}% of known gender"
            else:
                gender_reason = f"Values in '{gender_col}' not recognized as Male/Female"

    kpis.append(
        {
            "key": "male_employees",
            "label": "Male Employees",
            "value": male_count,
            "formatted": f"{male_count:,}" if male_count is not None else "N/A",
            "available": male_count is not None,
            "subtitle": male_sub if male_count is not None else gender_reason,
            "mapped_column": gender_col,
        }
    )
    kpis.append(
        {
            "key": "female_employees",
            "label": "Female Employees",
            "value": female_count,
            "formatted": f"{female_count:,}" if female_count is not None else "N/A",
            "available": female_count is not None,
            "subtitle": female_sub if female_count is not None else gender_reason,
            "mapped_column": gender_col,
        }
    )

    return kpis


def build_histogram_bins(
    series: pd.Series, max_bins: int = 8, is_integer_axis: bool = False
) -> Optional[Tuple[List[str], List[int]]]:
    """Compute clean histogram bin labels and counts from a numeric Series."""
    nums = parse_numeric_series(series).dropna()
    if nums.empty:
        return None

    min_v = float(nums.min())
    max_v = float(nums.max())

    if min_v == max_v:
        label = f"{int(min_v)}" if is_integer_axis else f"{min_v:,.0f}"
        return [label], [int(len(nums))]

    bin_count = min(max_bins, max(4, int(round(math.sqrt(len(nums))))))
    counts, edges = np.histogram(nums.to_numpy(), bins=bin_count)

    labels: List[str] = []
    for i in range(len(counts)):
        lo = edges[i]
        hi = edges[i + 1]
        if is_integer_axis:
            lo_i = int(math.floor(lo))
            hi_i = int(math.ceil(hi)) if i == len(counts) - 1 else int(math.floor(hi)) - 1
            if hi_i < lo_i:
                hi_i = lo_i
            labels.append(f"{lo_i}–{hi_i}" if lo_i != hi_i else f"{lo_i}")
        else:
            labels.append(f"{lo:,.0f}–{hi:,.0f}")

    return labels, [int(c) for c in counts]


def make_category_chart(
    chart_id: str,
    title: str,
    subtitle: str,
    series: pd.Series,
    chart_type: str,
    column_used: str,
    top_n: int = 12,
) -> Optional[Dict[str, Any]]:
    """Build a categorical count chart (bar, horizontalBar, pie, doughnut)."""
    cleaned = series.dropna().astype(str).str.strip()
    cleaned = cleaned[cleaned != ""]
    if cleaned.empty:
        return None

    vc = cleaned.value_counts()
    if len(vc) > top_n:
        top = vc.iloc[:top_n]
        other_sum = int(vc.iloc[top_n:].sum())
        labels = [str(k) for k in top.index.tolist()] + ["Other"]
        values = [int(v) for v in top.values.tolist()] + [other_sum]
    else:
        labels = [str(k) for k in vc.index.tolist()]
        values = [int(v) for v in vc.values.tolist()]

    return {
        "id": chart_id,
        "title": title,
        "subtitle": subtitle,
        "chart_type": chart_type,
        "labels": labels,
        "datasets": [{"label": "Employees", "data": values}],
        "column_used": column_used,
        "y_label": "Employees",
    }


def generate_charts(df: pd.DataFrame, mapping: Dict[str, Optional[str]]) -> List[Dict[str, Any]]:
    """
    Dynamically generate Chart.js specifications based on mapped HR columns
    and any extra discoverable categorical/numeric columns in the uploaded Excel file.
    """
    charts: List[Dict[str, Any]] = []
    if df.empty:
        return charts

    used_chart_cols = set()

    # 1. Department-wise Employees – Bar Chart
    dept_col = mapping.get("department")
    if dept_col and dept_col in df.columns:
        c = make_category_chart(
            "dept_employees",
            "Department-wise Employees",
            f"Headcount distribution across {dept_col}",
            df[dept_col],
            "bar",
            dept_col,
        )
        if c:
            charts.append(c)
            used_chart_cols.add(dept_col)

    # 2. Gender Distribution – Pie Chart
    gender_col = mapping.get("gender")
    if gender_col and gender_col in df.columns:
        c = make_category_chart(
            "gender_distribution",
            "Gender Distribution",
            f"Workforce split by {gender_col}",
            df[gender_col],
            "pie",
            gender_col,
        )
        if c:
            charts.append(c)
            used_chart_cols.add(gender_col)

    # 3. Age Distribution – Histogram
    age_col = mapping.get("age")
    if age_col and age_col in df.columns:
        hist = build_histogram_bins(df[age_col], max_bins=8, is_integer_axis=True)
        if hist:
            labels, values = hist
            charts.append(
                {
                    "id": "age_distribution",
                    "title": "Age Distribution",
                    "subtitle": f"Employee age histogram ({age_col})",
                    "chart_type": "histogram",
                    "labels": labels,
                    "datasets": [{"label": "Employees", "data": values}],
                    "column_used": age_col,
                    "x_label": "Age Group",
                    "y_label": "Employees",
                }
            )
            used_chart_cols.add(age_col)

    # 4. Salary Analysis – Bar Chart (Average Salary by Department or Job Role)
    salary_col = mapping.get("salary")
    group_col_for_salary = dept_col if (dept_col and dept_col in df.columns) else mapping.get("job_role")
    if salary_col and salary_col in df.columns and group_col_for_salary and group_col_for_salary in df.columns:
        sal_nums = parse_numeric_series(df[salary_col])
        temp = pd.DataFrame(
            {
                "group": df[group_col_for_salary].fillna("Not Specified").astype(str),
                "salary": sal_nums,
            }
        ).dropna(subset=["salary"])
        if not temp.empty:
            grouped = (
                temp.groupby("group")["salary"]
                .mean()
                .sort_values(ascending=False)
                .head(12)
            )
            charts.append(
                {
                    "id": "salary_analysis",
                    "title": f"Average Salary by {group_col_for_salary}",
                    "subtitle": f"Mean {salary_col} across {group_col_for_salary}",
                    "chart_type": "bar",
                    "labels": grouped.index.tolist(),
                    "datasets": [
                        {
                            "label": f"Avg {salary_col}",
                            "data": [round(float(v), 2) for v in grouped.values.tolist()],
                        }
                    ],
                    "column_used": f"{salary_col}, {group_col_for_salary}",
                    "y_label": f"Average {salary_col}",
                }
            )

    # 5. Job Role Distribution – Horizontal Bar Chart
    role_col = mapping.get("job_role")
    if role_col and role_col in df.columns:
        c = make_category_chart(
            "job_role_distribution",
            "Job Role Distribution",
            f"Headcount by {role_col}",
            df[role_col],
            "horizontalBar",
            role_col,
            top_n=12,
        )
        if c:
            charts.append(c)
            used_chart_cols.add(role_col)

    # 6. Employee Attrition – Donut Chart
    attr_col = mapping.get("attrition")
    if attr_col and attr_col in df.columns:
        classified, is_valid = classify_attrition_series(df[attr_col], attr_col)
        if is_valid:
            attr_labels = classified.map(
                lambda x: np.nan if pd.isna(x) else ("Attrited / Left" if bool(x) else "Active")
            )
            c = make_category_chart(
                "attrition_donut",
                "Employee Attrition",
                f"Active vs departed workforce ({attr_col})",
                attr_labels,
                "doughnut",
                attr_col,
            )
        else:
            c = make_category_chart(
                "attrition_donut",
                f"{attr_col} Breakdown",
                f"Distribution of {attr_col}",
                df[attr_col],
                "doughnut",
                attr_col,
            )
        if c:
            charts.append(c)
            used_chart_cols.add(attr_col)

    # 7. Education Distribution – Pie Chart
    edu_col = mapping.get("education")
    if edu_col and edu_col in df.columns:
        c = make_category_chart(
            "education_distribution",
            "Education Distribution",
            f"Qualification breakdown ({edu_col})",
            df[edu_col],
            "pie",
            edu_col,
        )
        if c:
            charts.append(c)
            used_chart_cols.add(edu_col)

    # 8. Department-wise Attrition – Grouped Bar Chart
    if dept_col and dept_col in df.columns and attr_col and attr_col in df.columns:
        classified, is_valid = classify_attrition_series(df[attr_col], attr_col)
        if is_valid:
            temp = pd.DataFrame(
                {
                    "dept": df[dept_col].fillna("Not Specified").astype(str),
                    "status": classified.map(
                        lambda x: None if pd.isna(x) else ("Attrited" if bool(x) else "Active")
                    ),
                }
            ).dropna(subset=["status"])
            if not temp.empty:
                ct = pd.crosstab(temp["dept"], temp["status"])
                for status_col in ("Active", "Attrited"):
                    if status_col not in ct.columns:
                        ct[status_col] = 0
                ct["Total"] = ct["Active"] + ct["Attrited"]
                ct = ct.sort_values("Total", ascending=False).head(12)
                charts.append(
                    {
                        "id": "dept_attrition",
                        "title": "Department-wise Attrition",
                        "subtitle": f"Active vs Attrited employees by {dept_col}",
                        "chart_type": "groupedBar",
                        "labels": ct.index.tolist(),
                        "datasets": [
                            {
                                "label": "Active",
                                "data": [int(v) for v in ct["Active"].tolist()],
                            },
                            {
                                "label": "Attrited",
                                "data": [int(v) for v in ct["Attrited"].tolist()],
                            },
                        ],
                        "column_used": f"{dept_col}, {attr_col}",
                        "y_label": "Employees",
                    }
                )

    # 9. Employee Count by Location – Bar Chart
    loc_col = mapping.get("location")
    if loc_col and loc_col in df.columns:
        c = make_category_chart(
            "location_distribution",
            "Employee Count by Location",
            f"Geographic workforce spread ({loc_col})",
            df[loc_col],
            "bar",
            loc_col,
        )
        if c:
            charts.append(c)
            used_chart_cols.add(loc_col)

    # 10. Salary Distribution – Histogram
    if salary_col and salary_col in df.columns:
        hist = build_histogram_bins(df[salary_col], max_bins=8, is_integer_axis=False)
        if hist:
            labels, values = hist
            charts.append(
                {
                    "id": "salary_histogram",
                    "title": f"{salary_col} Distribution",
                    "subtitle": f"Compensation frequency histogram ({salary_col})",
                    "chart_type": "histogram",
                    "labels": labels,
                    "datasets": [{"label": "Employees", "data": values}],
                    "column_used": salary_col,
                    "x_label": salary_col,
                    "y_label": "Employees",
                }
            )
            used_chart_cols.add(salary_col)

    # Adaptive extra charts for unmapped informative columns in arbitrary Excel files
    emp_id_col = mapping.get("employee_id")
    name_col = mapping.get("name")
    extra_count = 0
    for col in df.columns:
        if extra_count >= 4:
            break
        if col in used_chart_cols or col in {emp_id_col, name_col}:
            continue
        series = df[col].dropna()
        if series.empty:
            continue

        if is_effectively_numeric(df[col]):
            # Skip near-unique identifier columns
            if series.nunique() / max(len(series), 1) > 0.92 and "id" in normalize_col_name(col):
                continue
            hist = build_histogram_bins(df[col], max_bins=7, is_integer_axis=False)
            if hist:
                labels, values = hist
                charts.append(
                    {
                        "id": f"auto_hist_{extra_count}",
                        "title": f"{col} Distribution",
                        "subtitle": f"Auto-detected numeric histogram ({col})",
                        "chart_type": "histogram",
                        "labels": labels,
                        "datasets": [{"label": "Employees", "data": values}],
                        "column_used": col,
                        "x_label": col,
                        "y_label": "Employees",
                    }
                )
                extra_count += 1
        else:
            nunique = int(series.nunique())
            if 2 <= nunique <= 15:
                ctype = "pie" if nunique <= 5 else ("horizontalBar" if nunique > 8 else "bar")
                c = make_category_chart(
                    f"auto_cat_{extra_count}",
                    f"{col} Breakdown",
                    f"Auto-detected categorical chart ({col})",
                    df[col],
                    ctype,
                    col,
                )
                if c:
                    charts.append(c)
                    extra_count += 1

    return charts


def df_to_preview_records(df: pd.DataFrame, limit: int = 10) -> List[Dict[str, Any]]:
    """Serialize top N rows cleanly to JSON-safe records."""
    subset = df.head(limit)
    records: List[Dict[str, Any]] = []
    for _, row in subset.iterrows():
        rec: Dict[str, Any] = {}
        for col in subset.columns:
            val = row[col]
            if pd.isna(val):
                rec[col] = None
            elif isinstance(val, (pd.Timestamp,)):
                rec[col] = val.strftime("%Y-%m-%d")
            elif isinstance(val, (np.integer,)):
                rec[col] = int(val)
            elif isinstance(val, (np.floating, float)):
                rec[col] = round(float(val), 2) if not float(val).is_integer() else int(val)
            else:
                rec[col] = str(val)
        records.append(rec)
    return records


def build_dashboard_payload(
    dataset_id: str, filters: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:
    """Build the complete JSON response for the active dataset and current filters."""
    entry = DATASET_STORE[dataset_id]
    df: pd.DataFrame = entry["df"]
    mapping: Dict[str, Optional[str]] = entry["mapping"]
    filters = filters or {}

    filtered_df = apply_filters(df, mapping, filters)
    kpis = calculate_kpis(filtered_df, mapping)
    charts = generate_charts(filtered_df, mapping)
    filter_options = get_filter_options(df, mapping)

    return {
        "dataset_id": dataset_id,
        "filename": entry["filename"],
        "sheets": entry["sheets"],
        "selected_sheet": entry["selected_sheet"],
        "columns": list(df.columns),
        "quality": entry["quality"],
        "mapping": mapping,
        "confidence": entry["confidence"],
        "uncertain_roles": entry["uncertain_roles"],
        "role_definitions": {
            role: {
                "label": cfg["label"],
                "required_for": cfg["required_for"],
            }
            for role, cfg in ROLE_DEFINITIONS.items()
        },
        "filter_options": filter_options,
        "total_rows_unfiltered": int(len(df)),
        "filtered_row_count": int(len(filtered_df)),
        "kpis": kpis,
        "charts": charts,
        "preview_rows": df_to_preview_records(filtered_df, limit=10),
    }


def load_sheet_into_store(
    dataset_id: str, file_path: str, filename: str, sheets: List[str], sheet_name: str
) -> Dict[str, Any]:
    """Parse the requested worksheet, detect columns, store in DATASET_STORE, and return payload."""
    df, quality = read_and_clean_sheet(file_path, sheet_name)
    mapping, confidence, uncertain_roles = detect_columns(df)

    DATASET_STORE[dataset_id] = {
        "file_path": file_path,
        "filename": filename,
        "sheets": sheets,
        "selected_sheet": sheet_name,
        "df": df,
        "quality": quality,
        "mapping": mapping,
        "confidence": confidence,
        "uncertain_roles": uncertain_roles,
    }
    return build_dashboard_payload(dataset_id)


@app.errorhandler(RequestEntityTooLarge)
def handle_large_file(_err):
    return (
        jsonify({"error": f"File exceeds the maximum allowed size of {MAX_UPLOAD_MB} MB."}),
        413,
    )


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/health", methods=["GET"])
def health():
    return jsonify({"status": "ok"})


@app.route("/api/upload", methods=["POST"])
def upload_excel():
    if "file" not in request.files:
        return jsonify({"error": "No file part found in upload request."}), 400

    file = request.files["file"]
    if not file or not file.filename:
        return jsonify({"error": "Please select an Excel (.xlsx or .xlsm) file to upload."}), 400

    original_name = secure_filename(file.filename)
    if not original_name or not allowed_file(original_name):
        return (
            jsonify(
                {
                    "error": "Unsupported file format. Please upload a valid .xlsx or .xlsm Excel workbook."
                }
            ),
            400,
        )

    # Clean up previous dataset file if client passes previous_dataset_id
    prev_id = request.form.get("previous_dataset_id")
    if prev_id and prev_id in DATASET_STORE:
        old_path = DATASET_STORE[prev_id].get("file_path")
        DATASET_STORE.pop(prev_id, None)
        if old_path and os.path.exists(old_path):
            try:
                os.remove(old_path)
            except OSError:
                pass

    dataset_id = str(uuid.uuid4())
    saved_name = f"{dataset_id}_{original_name}"
    save_path = os.path.join(app.config["UPLOAD_FOLDER"], saved_name)
    file.save(save_path)

    try:
        sheets = get_workbook_sheets(save_path)
    except Exception as exc:
        if os.path.exists(save_path):
            try:
                os.remove(save_path)
            except OSError:
                pass
        return (
            jsonify(
                {
                    "error": f"Unable to open '{original_name}' as a valid Excel workbook ({exc})."
                }
            ),
            400,
        )

    if not sheets:
        if os.path.exists(save_path):
            os.remove(save_path)
        return jsonify({"error": "The uploaded Excel workbook has no worksheets."}), 400

    # Pick the first sheet that loads cleanly (handles leading empty cover sheets)
    last_error = None
    for sheet in sheets:
        try:
            payload = load_sheet_into_store(dataset_id, save_path, original_name, sheets, sheet)
            return jsonify(payload), 200
        except ValueError as exc:
            last_error = str(exc)
            continue
        except Exception as exc:
            last_error = f"Failed to parse worksheet '{sheet}': {exc}"
            continue

    # All worksheets were empty or unreadable
    if os.path.exists(save_path):
        try:
            os.remove(save_path)
        except OSError:
            pass
    return (
        jsonify(
            {
                "error": last_error
                or "All worksheets in this workbook are empty or contain no employee data."
            }
        ),
        400,
    )


@app.route("/api/select-sheet", methods=["POST"])
def select_sheet():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    sheet_name = data.get("sheet_name")

    if not dataset_id or dataset_id not in DATASET_STORE:
        return jsonify({"error": "Active dataset not found. Please upload your Excel file again."}), 404

    entry = DATASET_STORE[dataset_id]
    if sheet_name not in entry["sheets"]:
        return jsonify({"error": f"Worksheet '{sheet_name}' does not exist in this workbook."}), 400

    try:
        payload = load_sheet_into_store(
            dataset_id,
            entry["file_path"],
            entry["filename"],
            entry["sheets"],
            sheet_name,
        )
        return jsonify(payload), 200
    except ValueError as exc:
        return jsonify({"error": str(exc)}), 400
    except Exception as exc:
        return jsonify({"error": f"Could not read worksheet '{sheet_name}': {exc}"}), 400


@app.route("/api/mapping", methods=["POST"])
def update_mapping():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    new_mapping = data.get("mapping")
    filters = data.get("filters") or {}

    if not dataset_id or dataset_id not in DATASET_STORE:
        return jsonify({"error": "Active dataset not found. Please upload an Excel file first."}), 404

    if not isinstance(new_mapping, dict):
        return jsonify({"error": "Invalid mapping payload."}), 400

    entry = DATASET_STORE[dataset_id]
    valid_cols = set(entry["df"].columns)

    updated_mapping = dict(entry["mapping"])
    updated_confidence = dict(entry["confidence"])

    for role in ROLE_DEFINITIONS:
        if role in new_mapping:
            col = new_mapping[role]
            if col is None or str(col).strip() == "":
                updated_mapping[role] = None
                updated_confidence[role] = "none"
            elif col in valid_cols:
                updated_mapping[role] = col
                updated_confidence[role] = "manual"
            else:
                return (
                    jsonify({"error": f"Mapped column '{col}' does not exist in the active worksheet."}),
                    400,
                )

    entry["mapping"] = updated_mapping
    entry["confidence"] = updated_confidence
    entry["uncertain_roles"] = [
        r for r in CORE_ROLES if updated_mapping.get(r) is None
    ]

    return jsonify(build_dashboard_payload(dataset_id, filters)), 200


@app.route("/api/dashboard", methods=["POST"])
def filter_dashboard():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    filters = data.get("filters") or {}

    if not dataset_id or dataset_id not in DATASET_STORE:
        return jsonify({"error": "Active dataset not found. Please upload an Excel file first."}), 404

    return jsonify(build_dashboard_payload(dataset_id, filters)), 200


@app.route("/api/export", methods=["POST"])
def export_filtered_excel():
    data = request.get_json(silent=True) or {}
    dataset_id = data.get("dataset_id")
    filters = data.get("filters") or {}

    if not dataset_id or dataset_id not in DATASET_STORE:
        return jsonify({"error": "Active dataset not found. Please upload an Excel file first."}), 404

    entry = DATASET_STORE[dataset_id]
    filtered_df = apply_filters(entry["df"], entry["mapping"], filters)

    # Strip timezone info if any datetime columns are tz-aware (openpyxl rejects tz-aware datetimes)
    for col in filtered_df.columns:
        if isinstance(filtered_df[col].dtype, pd.DatetimeTZDtype):
            filtered_df[col] = filtered_df[col].dt.tz_localize(None)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        filtered_df.to_excel(writer, index=False, sheet_name="Filtered_HR_Data")
        ws = writer.sheets["Filtered_HR_Data"]

        header_fill = PatternFill(start_color="2563EB", end_color="2563EB", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for col_idx, col_name in enumerate(filtered_df.columns, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

            col_values = filtered_df[col_name].astype(str).tolist()
            max_len = max([len(str(col_name))] + [len(v) for v in col_values[:200]])
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 42)

        ws.freeze_panes = "A2"

    output.seek(0)
    base_name = os.path.splitext(entry["filename"])[0]
    download_name = f"{base_name}_filtered.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="127.0.0.1", port=port, debug=True, use_reloader=False)
