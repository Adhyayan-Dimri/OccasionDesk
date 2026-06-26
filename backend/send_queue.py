import datetime

from email_queue import get_due, mark_sent, mark_failed
from email_utils import send_via_smtp, CC_EMAIL


def build_email(entry: dict) -> tuple[str, str]:
    name = entry["employee_name"]

    if entry["event_type"] == "birthday":
        subject = f"Happy Birthday, {name}! 🎉"
    else:
        years = entry.get("years")
        plural = "s" if years != 1 else ""
        subject = f"Happy Work Anniversary, {name}! ({years} year{plural})"

    html_body = f"""
    <html>
      <body style="font-family: Segoe UI, Arial, sans-serif; color:#2B1E35;">
        <img src="cid:card_image" style="max-width:480px; border-radius:10px;">
      </body>
    </html>
    """
    return subject, html_body


def main() -> None:
    today_str = datetime.date.today().isoformat()
    due = get_due(today_str)

    if not due:
        print(f"[{today_str}] Nothing due in the queue.")
        return

    for key, entry in due:
        subject, html_body = build_email(entry)
        try:
            send_via_smtp(
                to_email=entry["email"],
                cc_email=CC_EMAIL,
                subject=subject,
                html_body=html_body,
                image_path=entry["image_path"],
            )
            mark_sent(key)
            scheduled_date = entry["send_date"].split("T")[0]
            late = " (late -- scheduled date already passed)" if scheduled_date < today_str else ""
            print(f"Sent: {entry['employee_name']} ({entry['event_type']}) -> {entry['email']}{late}")
        except Exception as e:
            mark_failed(key, str(e))
            print(f"FAILED: {entry['employee_name']} -> {e}")


if __name__ == "__main__":
    main()