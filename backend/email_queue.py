import os
import json
import shutil
import datetime
from typing import Optional
from email_utils import send_via_brevo

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
QUEUE_PATH = os.path.join(BASE_DIR, "email_queue.json")
QUEUED_IMAGES_DIR = os.path.join(BASE_DIR, "queued_images")

os.makedirs(QUEUED_IMAGES_DIR, exist_ok=True)


def _make_key(name: str, event_type: str, send_date: str) -> str:
    safe_name = name.strip().lower().replace(" ", "_")
    return f"{safe_name}|{event_type}|{send_date}"


def load_queue() -> dict:
    if os.path.exists(QUEUE_PATH):
        with open(QUEUE_PATH, "r") as f:
            return json.load(f)
    return {}


def save_queue(queue: dict) -> None:
    with open(QUEUE_PATH, "w") as f:
        json.dump(queue, f, indent=2)


def queue_email(
    employee_name: str,
    email: str,
    event_type: str,
    send_date: str,
    image_path: str,
    years: Optional[int] = None,
) -> str:
    key = _make_key(employee_name, event_type, send_date)

    queue = load_queue()
    existing = queue.get(key)
    if existing and existing.get("status") == "sent":
        return key

    stable_filename = f"{key.replace('|', '_')}.png"
    stable_path = os.path.join(QUEUED_IMAGES_DIR, stable_filename)
    shutil.copyfile(image_path, stable_path)

    from datetime import datetime as dt, timezone
    scheduled_time = dt.strptime(f"{send_date}T03:30:00", "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc)
    current_time = dt.now(timezone.utc)
    
    if scheduled_time < current_time:
        send_datetime = None
    else:
        send_datetime = f"{send_date}T03:30:00Z"

    subject = f"Happy {event_type.title()}!"
    if event_type == "anniversary" and years:
        subject = f"Happy {years} Year Anniversary!"
    
    html_body = f"""
    <html>
    <body style="font-family: Segoe UI, Arial, sans-serif; color:#2B1E35;">
        <img src="cid:card.png" style="width:100%; border-radius:10px;">
    </body>
    </html>
    """

    result = send_via_brevo(
        to_email=email,
        subject=subject,
        html_body=html_body,
        image_path=stable_path,
        scheduled_at=send_datetime
    )

    display_date = send_datetime if send_datetime else datetime.datetime.now().isoformat()
    
    if result.get("success"):
        queue[key] = {
            "employee_name": employee_name,
            "email": email,
            "event_type": event_type,
            "years": years,
            "send_date": display_date,
            "image_path": stable_path,
            "status": "scheduled",
            "message_id": result.get("message_id"),
            "queued_at": datetime.datetime.now().isoformat(),
        }
    else:
        queue[key] = {
            "employee_name": employee_name,
            "email": email,
            "event_type": event_type,
            "years": years,
            "send_date": display_date,
            "image_path": stable_path,
            "status": "failed",
            "error": result.get("error"),
            "queued_at": datetime.datetime.now().isoformat(),
        }
    
    save_queue(queue)
    return key


def get_due(today_str: str) -> list:
    return []


def mark_sent(key: str) -> None:
    queue = load_queue()
    if key in queue:
        queue[key]["status"] = "sent"
        queue[key]["sent_at"] = datetime.datetime.now().isoformat()
        save_queue(queue)


def mark_failed(key: str, error: str) -> None:
    queue = load_queue()
    if key in queue:
        queue[key]["status"] = "failed"
        queue[key]["error"] = error
        save_queue(queue)


def list_all() -> list:
    queue = load_queue()
    return [{"key": k, **v} for k, v in queue.items()]