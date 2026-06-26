from datetime import date, timedelta
import pandas as pd

REQUIRED_COLUMNS = ["Employee Name"]

COLUMN_ALIASES = {
    "employee name": "Employee Name",
    "name": "Employee Name",
    "employee": "Employee Name",
    "full name": "Employee Name",
    "date of birth": "Date of Birth",
    "dob": "Date of Birth",
    "birth date": "Date of Birth",
    "birthday": "Date of Birth",
    "date of joining": "Date of Joining",
    "doj": "Date of Joining",
    "joining date": "Date of Joining",
    "join date": "Date of Joining",
    "date joined": "Date of Joining",
    "department": "Department",
    "dept": "Department",
    "email": "Email",
    "e-mail": "Email",
}


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    rename_map = {}
    for col in df.columns:
        key = str(col).strip().lower()
        canonical = COLUMN_ALIASES.get(key)
        if canonical and canonical != col:
            rename_map[col] = canonical
    if rename_map:
        df = df.rename(columns=rename_map)
    return df


def _next_occurrence(d: date, today: date) -> date:
    try:
        candidate = d.replace(year=today.year)
    except ValueError:
        candidate = d.replace(year=today.year, day=28)

    if candidate < today:
        try:
            candidate = d.replace(year=today.year + 1)
        except ValueError:
            candidate = d.replace(year=today.year + 1, day=28)

    return candidate


def parse_excel(file_path: str) -> pd.DataFrame:
    df = pd.read_excel(file_path)
    df.columns = [str(c).strip() for c in df.columns]
    df = _normalize_columns(df)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing required column(s): {', '.join(missing)}. "
            f"Found columns: {', '.join(df.columns)}"
        )
    return df


def _safe_str(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    if pd.isna(value):
        return ""
    return str(value).strip()


def get_upcoming_events(df: pd.DataFrame, days_ahead: int = 7) -> list[dict]:
    today = date.today()
    window_end = today + timedelta(days=days_ahead)

    has_dob = "Date of Birth" in df.columns
    has_doj = "Date of Joining" in df.columns

    events = []

    for _, row in df.iterrows():
        name = _safe_str(row.get("Employee Name"))
        if not name:
            continue

        department = _safe_str(row.get("Department"))
        email = _safe_str(row.get("Email"))

        if has_dob:
            dob = pd.to_datetime(row.get("Date of Birth"), errors="coerce")
            if pd.notna(dob):
                next_bday = _next_occurrence(dob.date(), today)
                if today <= next_bday <= window_end:
                    events.append({
                        "name": name,
                        "event_type": "birthday",
                        "event_date": next_bday.isoformat(),
                        "days_left": (next_bday - today).days,
                        "department": department,
                        "email": email,
                    })

        if has_doj:
            doj = pd.to_datetime(row.get("Date of Joining"), errors="coerce")
            if pd.notna(doj):
                next_anniv = _next_occurrence(doj.date(), today)
                if today <= next_anniv <= window_end:
                    years = next_anniv.year - doj.date().year
                    if years > 0:
                        events.append({
                            "name": name,
                            "event_type": "anniversary",
                            "event_date": next_anniv.isoformat(),
                            "days_left": (next_anniv - today).days,
                            "years": years,
                            "department": department,
                            "email": email,
                        })

    events.sort(key=lambda e: e["days_left"])
    return events
