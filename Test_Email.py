import smtplib
from email.message import EmailMessage
from secret import EMAIL, APP_PASSWORD 

msg = EmailMessage()
msg['Subject'] = 'Test Email'
msg['From'] = EMAIL
msg['To'] = EMAIL
msg.set_content('If you can read this text then my script is can talk to the internet!')

with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
    server.login(EMAIL, APP_PASSWORD)     # authentication
    server.send_message(msg)

print("Sent!")