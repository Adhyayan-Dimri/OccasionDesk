import os
import base64
import sib_api_v3_sdk
from sib_api_v3_sdk.rest import ApiException
from sib_api_v3_sdk.api import TransactionalEmailsApi
from sib_api_v3_sdk.models import SendSmtpEmail, SendSmtpEmailTo, SendSmtpEmailAttachment

BREVO_API_KEY = os.environ.get("BREVO_API_KEY")

SENDER_EMAIL = os.environ.get("SENDER_EMAIL")
SENDER_NAME = os.environ.get("SENDER_NAME")

CC_EMAIL = os.environ.get("CC_EMAIL", "")


def send_via_brevo(to_email: str, subject: str, html_body: str, image_path: str, 
                   cc_email: str = "", scheduled_at: str = None) -> dict:
    if not BREVO_API_KEY:
        raise ValueError("BREVO_API_KEY not configured. Set environment variable or update email_utils.py")
    
    if not SENDER_EMAIL:
        raise ValueError("SENDER_EMAIL not configured. Update email_utils.py")
    
    configuration = sib_api_v3_sdk.Configuration()
    configuration.api_key['api-key'] = BREVO_API_KEY
    
    api_instance = sib_api_v3_sdk.TransactionalEmailsApi(sib_api_v3_sdk.ApiClient(configuration))
    
    with open(image_path, "rb") as f:
        image_data = base64.b64encode(f.read()).decode()
    
    send_smtp_email = sib_api_v3_sdk.SendSmtpEmail(
        sender={"email": SENDER_EMAIL, "name": SENDER_NAME},
        reply_to={"email": SENDER_EMAIL, "name": SENDER_NAME},
        to=[{"email": to_email}],
        subject=subject,
        html_content=html_body,
        attachment=[{"content": image_data, "name": "card.png"}]
    )
    
    if cc_email:
        send_smtp_email.cc = [{"email": cc_email}]
    
    if scheduled_at:
        send_smtp_email.scheduled_at = scheduled_at
    
    try:
        api_response = api_instance.send_transac_email(send_smtp_email)
        return {
            "success": True,
            "message_id": api_response.message_id,
            "response": api_response
        }
    except ApiException as e:
        return {
            "success": False,
            "error": str(e)
        }


def send_via_smtp(to_email: str, subject: str, html_body: str, image_path: str, cc_email: str = "") -> dict:
    return send_via_brevo(to_email, subject, html_body, image_path, cc_email)