import json
import smtplib
from datetime import date, timedelta
from email.message import EmailMessage
import os

try:
    from secret import EMAIL, APP_PASSWORD        # on my laptop
except ImportError:
    EMAIL = os.environ["EMAIL_ADDRESS"]            # on GitHub
    APP_PASSWORD = os.environ["APP_PASSWORD"]

# 1. INPUT EDGE: load timetable
with open("timetable.json", "r") as f:
    timetable = json.load(f)

# 2. LOGIC: tomorrow's classes
tomorrow = date.today() + timedelta(days=1)
day_name = tomorrow.strftime("%A")
classes = timetable.get(day_name, [])

# 🆕 Build the email TEXT (instead of printing it)
if not classes:
    body = f"No classes scheduled for {day_name}. 🎉"
else:
    body = f"Classes scheduled for {day_name}:\n\n"
    for class_info in classes:
        body += f"{class_info['time']} - {class_info['end']}: {class_info['subject']}\n"

# 🆕 Put the text into the email
msg = EmailMessage()
msg["Subject"] = f"Classes for {day_name}"
msg["From"] = EMAIL
msg["To"] = EMAIL
msg.set_content(body)

# 🆕 3. OUTPUT EDGE: send it (copied from test_email.py)
with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
    server.login(EMAIL, APP_PASSWORD)
    server.send_message(msg)

print("Reminder sent!")