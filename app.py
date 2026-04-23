import os
from flask import Flask, render_template, request, jsonify
from openpyxl import load_workbook, Workbook
import smtplib
from email.message import EmailMessage

app = Flask(__name__)

def process_excel(file_path):
    wb = load_workbook(file_path)
    sheet = wb.active
    
    data_map = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0] and row[1]: 
            email = row[0].strip()
            name = row[1].strip()
            # SET logic implicit here: Dictionary keys (email) duplicates allow nahi karti
            data_map[email] = name 
    
    return data_map

def save_sent_log(successful_contacts):
    # Requirement: Using openpyxl to write/store data
    wb = Workbook()
    ws = wb.active
    ws.title = "Sent Emails Log"
    ws.append(["Email", "Name", "Status"])
    
    # Requirement: Using List to store rows
    log_list = []
    for email, name in successful_contacts.items():
        log_list.append([email, name, "Sent Successfully"])
    
    for row in log_list:
        ws.append(row)
        
    wb.save("sent_log.xlsx")

def send_mail(receiver_email, receiver_name, subject, body_template, sender_email, password):
    msg = EmailMessage()
    personalized_body = body_template.replace("{name}", receiver_name)
    msg.set_content(personalized_body)
    msg['Subject'] = subject
    msg['From'] = sender_email
    msg['To'] = receiver_email

    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as smtp:
        smtp.login(sender_email, password)
        smtp.send_message(msg)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/send-emails', methods=['POST'])
def handle_automation():
    sender = request.form.get('email')
    password = request.form.get('password')
    subject = request.form.get('subject')
    message = request.form.get('message')
    file = request.files.get('excel_file')

    if not file:
        return jsonify({"status": "error", "message": "No file uploaded"})

    file_path = "temp_emails.xlsx"
    file.save(file_path)

    try:
        # Step 1: Read and Remove Duplicates (using dict/set logic)
        contacts = process_excel(file_path)
        count = 0
        
        # Step 2: Send Emails
        for email, name in contacts.items():
            send_mail(email, name, subject, message, sender, password)
            count += 1
        
        # Step 3: Store/Save records in new Excel file
        save_sent_log(contacts)
        
        os.remove(file_path)
        return jsonify({"status": "success", "count": count, "log": "sent_log.xlsx created"})
    except Exception as e:
        if os.path.exists(file_path): os.remove(file_path)
        return jsonify({"status": "error", "message": str(e)})

if __name__ == '__main__':
    app.run(debug=True)