import os
import smtplib
from email.message import EmailMessage
from openpyxl import Workbook, load_workbook
import tkinter as tk
from tkinter import messagebox, scrolledtext

FILE_NAME = "email_data.xlsx"

def create_dummy_excel():
    wb = Workbook()
    ws = wb.active
    ws.append(["Name", "Email"])
    dummy_data = [
        ["Rahul", "rahul@example.com"],
        ["Aman", "aman@example.com"],
        ["Rahul", "rahul@example.com"], 
        ["Pooja", "pooja@example.com"]
    ]
    for data in dummy_data:
        ws.append(data)
    wb.save(FILE_NAME)
    log_msg("Dummy 'email_data.xlsx' created successfully!")

def log_msg(message):
    text_box.insert(tk.END, message + "\n")
    text_box.see(tk.END)
    root.update()

def start_sending():
    sender_email = email_entry.get()
    sender_pass = pass_entry.get()
    
    if not sender_email or not sender_pass:
        messagebox.showerror("Error", "Please enter Sender Email and App Password")
        return

    if not os.path.exists(FILE_NAME):
        messagebox.showerror("Error", "Excel file not found! Click 'Create Dummy Excel' first.")
        return

    log_msg("Reading Excel & removing duplicates...")
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    all_rows = []
    for row in range(2, ws.max_row + 1):
        name = ws.cell(row=row, column=1).value
        email_val = ws.cell(row=row, column=2).value
        if email_val:
            all_rows.append([name, email_val])

    seen_emails = set()
    final_list = []

    for name, email_val in all_rows:
        if email_val not in seen_emails:
            seen_emails.add(email_val)
            final_list.append([name, email_val])

    log_msg(f"Found {len(final_list)} unique emails. Connecting to server...")

    try:
        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.starttls()
        server.login(sender_email, sender_pass)

        for name, email_val in final_list:
            msg = EmailMessage()
            msg.set_content(f"Hello {name},\n\nThis is a personalized automated message just for you.")
            msg["Subject"] = "Important Update"
            msg["From"] = sender_email
            msg["To"] = email_val
            
            server.send_message(msg)
            log_msg(f"Sent successfully to -> {name}")

        server.quit()
        log_msg("--- All Task Completed! ---")
        messagebox.showinfo("Success", "All unique emails sent successfully!")

    except Exception as e:
        log_msg("--- ERROR ---")
        log_msg(str(e))
        messagebox.showerror("Error", "Failed to send. Check credentials or internet.")

root = tk.Tk()
root.title("Automated Email Sender")
root.geometry("500x450")
root.configure(padx=20, pady=20)

tk.Label(root, text="Sender Gmail Address:", font=("Arial", 10, "bold")).pack(anchor="w")
email_entry = tk.Entry(root, width=50)
email_entry.pack(pady=5)

tk.Label(root, text="Gmail App Password:", font=("Arial", 10, "bold")).pack(anchor="w", pady=(10,0))
pass_entry = tk.Entry(root, width=50, show="*")
pass_entry.pack(pady=5)

btn_frame = tk.Frame(root)
btn_frame.pack(pady=15)

tk.Button(btn_frame, text="1. Create Dummy Excel", command=create_dummy_excel, width=20).grid(row=0, column=0, padx=5)
tk.Button(btn_frame, text="2. Start Sending Emails", command=start_sending, bg="#4CAF50", fg="white", width=20).grid(row=0, column=1, padx=5)

tk.Label(root, text="Live Activity Log:", font=("Arial", 10)).pack(anchor="w")
text_box = scrolledtext.ScrolledText(root, width=55, height=10, bg="#f4f4f4")
text_box.pack(pady=5)

root.mainloop()