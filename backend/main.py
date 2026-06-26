import os
import shutil
import uuid
from typing import Optional

from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles

from excel_utils import parse_excel, get_upcoming_events
from image_utils import create_event_image
import email_queue
from template_utils import is_supported_template

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")
FRONTEND_DIR = os.path.join(BASE_DIR, "..", "frontend")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

app = FastAPI(title="Birthday & Anniversary Image Generator")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

app.mount("/outputs", StaticFiles(directory=OUTPUT_DIR), name="outputs")

if os.path.isdir(FRONTEND_DIR):
    app.mount("/app", StaticFiles(directory=FRONTEND_DIR, html=True), name="frontend")

_state = {"excel_path": None}


def _save_upload(upload: UploadFile, prefix: str) -> str:
    safe_name = f"{prefix}_{uuid.uuid4().hex}_{upload.filename}"
    path = os.path.join(UPLOAD_DIR, safe_name)
    with open(path, "wb") as f:
        shutil.copyfileobj(upload.file, f)
    return path


def _validate_template_upload(upload: UploadFile, label: str) -> None:
    if not upload.filename:
        raise HTTPException(400, f"{label}: missing filename")
    if not is_supported_template(upload.filename):
        raise HTTPException(
            400,
            f"{label}: use .pptx, .png, .jpg, or .webp (got {upload.filename})",
        )


def _template_for_event(
    event_type: str,
    birthday_mode: str,
    anniversary_mode: str,
    birthday_path: str | None,
    anniversary_path: str | None,
) -> str | None:
    if event_type == "birthday":
        return birthday_path if birthday_mode == "template" else None
    return anniversary_path if anniversary_mode == "template" else None


@app.get("/")
def root():
    return {
        "status": "ok",
        "message": "Birthday/Anniversary Image Generator API is running",
        "frontend": "/app/" if os.path.isdir(FRONTEND_DIR) else None,
    }


@app.get("/health")
def health():
    return {"status": "ok", "excel_loaded": _state["excel_path"] is not None}


@app.post("/api/upload-excel")
async def upload_excel(file: UploadFile = File(...), days_ahead: int = Query(7, ge=1, le=90)):
    if not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(400, "Please upload a .xlsx or .xls file")

    path = _save_upload(file, "sheet")
    _state["excel_path"] = path

    try:
        df = parse_excel(path)
        events = get_upcoming_events(df, days_ahead=days_ahead)
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(400, f"Could not read the Excel file: {e}")

    return {"count": len(events), "events": events}


@app.post("/api/generate")
async def generate(
    employee_name: str = Form(...),
    event_type: str = Form(...),
    years: Optional[int] = Form(None),
    event_date: Optional[str] = Form(None),
    text_color: str = Form("#FFFFFF"),
    background_prompt: Optional[str] = Form(None),
    template: Optional[UploadFile] = File(None),
):
    if event_type not in ("birthday", "anniversary"):
        raise HTTPException(400, "event_type must be 'birthday' or 'anniversary'")

    template_path = None
    if template is not None:
        _validate_template_upload(template, "Template")
        template_path = _save_upload(template, "tpl")

    out_name = f"{uuid.uuid4().hex}.png"
    out_path = os.path.join(OUTPUT_DIR, out_name)

    try:
        create_event_image(
            employee_name=employee_name,
            event_type=event_type,
            years=years,
            template_path=template_path,
            background_prompt=background_prompt,
            text_color=text_color,
            output_path=out_path,
            event_date=event_date,
        )
    except Exception as e:
        raise HTTPException(500, f"Could not generate card: {e}")

    return {"image_url": f"/outputs/{out_name}", "used_custom_template": template_path is not None}


@app.post("/api/generate-all")
async def generate_all(
    text_color: str = Form("#FFFFFF"),
    days_ahead: int = Form(7),
    birthday_mode: str = Form("ai"),
    anniversary_mode: str = Form("ai"),
    queue_emails: bool = Form(False),
    template_birthday: Optional[UploadFile] = File(None),
    template_anniversary: Optional[UploadFile] = File(None),
):
    if not _state["excel_path"]:
        raise HTTPException(400, "Upload and scan an Excel file first (Step 1).")

    if birthday_mode not in ("ai", "template") or anniversary_mode not in ("ai", "template"):
        raise HTTPException(400, "birthday_mode and anniversary_mode must be 'ai' or 'template'")

    birthday_tpl_path = None
    anniversary_tpl_path = None

    if birthday_mode == "template":
        if template_birthday is None:
            raise HTTPException(400, "Upload a birthday template (.pptx or image).")
        _validate_template_upload(template_birthday, "Birthday template")
        birthday_tpl_path = _save_upload(template_birthday, "tpl_bday")

    if anniversary_mode == "template":
        if template_anniversary is None:
            raise HTTPException(400, "Upload a work anniversary template (.pptx or image).")
        _validate_template_upload(template_anniversary, "Anniversary template")
        anniversary_tpl_path = _save_upload(template_anniversary, "tpl_anniv")

    try:
        df = parse_excel(_state["excel_path"])
        events = get_upcoming_events(df, days_ahead=days_ahead)
    except Exception as e:
        raise HTTPException(400, f"Could not read the Excel file: {e}")

    if not events:
        return {
            "count": 0,
            "results": [],
            "errors": [],
            "message": "No upcoming birthdays or anniversaries in that window. Try increasing the day range.",
        }

    needs_birthday_tpl = birthday_mode == "template" and any(e["event_type"] == "birthday" for e in events)
    needs_anniv_tpl = anniversary_mode == "template" and any(e["event_type"] == "anniversary" for e in events)
    if needs_birthday_tpl and not birthday_tpl_path:
        raise HTTPException(400, "Upload a birthday template for the birthday events found.")
    if needs_anniv_tpl and not anniversary_tpl_path:
        raise HTTPException(400, "Upload a work anniversary template for the anniversary events found.")

    results = []
    errors = []
    for ev in events:
        tpl = _template_for_event(
            ev["event_type"],
            birthday_mode,
            anniversary_mode,
            birthday_tpl_path,
            anniversary_tpl_path,
        )
        out_name = f"{uuid.uuid4().hex}.png"
        out_path = os.path.join(OUTPUT_DIR, out_name)
        try:
            create_event_image(
                employee_name=ev["name"],
                event_type=ev["event_type"],
                years=ev.get("years"),
                template_path=tpl,
                text_color=text_color,
                output_path=out_path,
                event_date=ev.get("event_date"),
            )

            queued = False
            if queue_emails and ev.get("email"):
                email_queue.queue_email(
                    employee_name=ev["name"],
                    email=ev["email"],
                    event_type=ev["event_type"],
                    send_date=ev["event_date"],
                    image_path=out_path,
                    years=ev.get("years"),
                )
                queued = True

            results.append({**ev, "image_url": f"/outputs/{out_name}", "queued": queued})
        except Exception as e:
            errors.append({
                "name": ev["name"],
                "event_type": ev["event_type"],
                "error": str(e),
            })

    if not results and errors:
        raise HTTPException(500, errors[0]["error"])

    return {
        "count": len(results),
        "results": results,
        "errors": errors,
        "used_birthday_template": birthday_tpl_path is not None,
        "used_anniversary_template": anniversary_tpl_path is not None,
    }
@app.get("/api/queue")
def get_queue():
    items = email_queue.list_all()
    items.sort(key=lambda i: i["send_date"])
    return {"count": len(items), "items": items}


@app.post("/api/upload-email-excel")
async def upload_email_excel(file: UploadFile = File(...)):
    if not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(400, "Please upload a .xlsx or .xls file")

    path = _save_upload(file, "email_sheet")
    
    try:
        df = parse_excel(path)
        if "Email" not in df.columns:
            raise HTTPException(400, "The uploaded file must contain an 'Email' column")
        
        email_mapping = {}
        for _, row in df.iterrows():
            name = row.get("Employee Name")
            email = row.get("Email")
            if name and email:
                email_mapping[str(name).strip()] = str(email).strip()
        
        _state["email_mapping"] = email_mapping
        return {"count": len(email_mapping), "message": f"Loaded {len(email_mapping)} email addresses"}
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(400, f"Could not read the Excel file: {e}")


@app.post("/api/queue-email")
async def queue_single_email(
    employee_name: str = Form(...),
    event_type: str = Form(...),
    event_date: str = Form(...),
    image_url: str = Form(...),
    email: Optional[str] = Form(None),
    years: Optional[int] = Form(None),
):
    if event_type not in ("birthday", "anniversary"):
        raise HTTPException(400, "event_type must be 'birthday' or 'anniversary'")
    
    if not email:
        email_mapping = _state.get("email_mapping", {})
        email = email_mapping.get(employee_name)
    
    if not email:
        raise HTTPException(400, f"No email address found for {employee_name}. Please upload an email sheet or ensure the main Excel has an Email column.")
    
    image_filename = image_url.split("/")[-1]
    image_path = os.path.join(OUTPUT_DIR, image_filename)
    
    if not os.path.exists(image_path):
        raise HTTPException(400, "Generated image not found")
    
    try:
        key = email_queue.queue_email(
            employee_name=employee_name,
            email=email,
            event_type=event_type,
            send_date=event_date,
            image_path=image_path,
            years=years,
        )
        return {"success": True, "key": key, "message": f"Email queued for {employee_name} on {event_date}"}
    except Exception as e:
        raise HTTPException(500, f"Failed to queue email: {e}")


@app.get("/api/excel-has-email")
def check_excel_has_email():
    if not _state["excel_path"]:
        return {"has_email": False, "message": "No Excel file uploaded"}
    
    try:
        df = parse_excel(_state["excel_path"])
        has_email = "Email" in df.columns
        return {"has_email": has_email}
    except Exception as e:
        return {"has_email": False, "message": str(e)}
