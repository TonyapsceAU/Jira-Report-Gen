import json
import os
import tkinter as tk
from tkinter import ttk
from tkinter import messagebox
from report_generator import generate_report
from config import SETTINGS_FILE


def load_settings():
    if not os.path.exists(SETTINGS_FILE):
        return {}
    with open(SETTINGS_FILE,"r",encoding="utf-8") as f:
        return json.load(f)


def save_settings(email,token):
    with open(SETTINGS_FILE,"w",encoding="utf-8") as f:
        json.dump({"email": email,"token": token},f,indent=2)


def on_generate(root,email_entry,token_entry,output_entry):
    email = email_entry.get().strip()
    token = token_entry.get().strip()
    output_file = output_entry.get().strip()
    if not email:
        messagebox.showerror("Error","Email required")
        return
    if not token:
        messagebox.showerror("Error","API Token required")
        return
    if not output_file:
        messagebox.showerror("Error","Output file required")
        return
    save_settings(email,token)
    try:
        root.config(cursor="wait")
        root.update()
        generate_report(email,token,output_file)
        messagebox.showinfo("Info","Report generated.")
    except Exception as ex:
        messagebox.showerror("Error",str(ex))
    finally:
        root.config(cursor="")

def launch_ui():
    settings = load_settings()
    root = tk.Tk()
    root.title("Jira Report Generator")
    root.geometry("600x250")
    frame = ttk.Frame(root,padding=15)
    frame.pack(fill="both",expand=True)
    ttk.Label(frame,text="Jira Email").grid(row=0,column=0,sticky="w")
    email_entry = ttk.Entry(frame,width=60)
    email_entry.grid(row=0,column=1,pady=5)
    email_entry.insert(0,settings.get("email",""))
    ttk.Label(frame,text="Jira API Token").grid(row=1,column=0,sticky="w")
    token_entry = ttk.Entry(frame,width=60,show="*")
    token_entry.grid(row=1,column=1,pady=5)
    token_entry.insert(0,settings.get("token",""))
    ttk.Label(frame,text="Output File").grid(row=2,column=0,sticky="w")
    output_entry = ttk.Entry(frame,width=60)
    output_entry.grid(row=2,column=1,pady=5)
    output_entry.insert(0,"Production_Issue_Log.docx")
    ttk.Button(
        frame,
        text="Generate Report",
        command=lambda: on_generate(root,email_entry,token_entry,output_entry)
    ).grid(row=3,column=1,sticky="e",pady=20)
    root.mainloop()