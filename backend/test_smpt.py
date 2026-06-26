import email_utils
from PIL import Image, ImageDraw

test_image_path = "test_card.png"
img = Image.new("RGB", (600, 600), (255, 104, 89))
draw = ImageDraw.Draw(img)
draw.text((150, 280), "SMTP TEST OK", fill="white")
img.save(test_image_path)

email_utils.send_via_smtp(
    to_email="",
    subject="Test email",
    html_body="<p>If you got this, SMTP works.</p>",
    image_path=test_image_path,
)
print("Sent — check your inbox.")