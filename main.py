"""
split_stamp_send.py
-------------------
תהליך מלא:
1. דיאלוג פתיחה — בחירת ערוץ שליחה + מצב PDF
2. בחירת קבצים בהתאם למצב שנבחר
3. עיבוד PDF (פיצול / חותמת / ללא) לפי המצב
4. כתיבת הודעות (מייל / וואטסאפ / שניהם)
5. שליחה לכל נמען + דוח TXT

מצבי ערוץ:  email | whatsapp | both
מצבי PDF:   none | single | single_stamp | split_stamp
"""

import os
import sys
import json
import time
import smtplib
import webbrowser
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
import tkinter.simpledialog
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from pathlib import Path
from tabs import open_recipients_mapper
import warnings

# השתקת אזהרות אימות נתונים של openpyxl/pandas
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

import pymupdf as fitz
import pandas as pd
import webview
import pyperclip
import keyboard
import pygetwindow as gw

from PIL import Image, ImageTk

os.system('chcp 65001')
sys.stdout.reconfigure(encoding='utf-8')

# ── נתיבים קבועים ─────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_FILE = os.path.join(BASE_DIR, "config.json")
EMAIL_TEMPLATES_FILE = os.path.join(BASE_DIR, "email_templates.json")
WA_TEMPLATES_FILE = os.path.join(BASE_DIR, "whatsapp_templates.json")
EMAIL_EDITOR_HTML = os.path.join(BASE_DIR, "email_editor.html")


# ══════════════════════════════════════════════════════════════════════════════
# STEP 1 — פיצול PDF
# ══════════════════════════════════════════════════════════════════════════════

def split_pdf(input_pdf: str, output_folder: str, last_names: list, pages_per_recipient: int) -> list:
    """מפצל את ה-PDF לקבצים לפי מספר עמודים ושם משפחה."""
    os.makedirs(output_folder, exist_ok=True)
    base_name = os.path.splitext(os.path.basename(input_pdf))[0]
    created = []

    with fitz.open(input_pdf) as doc:
        total_pages = len(doc)
        expected_pages=pages_per_recipient*len(last_names)
        if total_pages!=expected_pages:
            raise ValueError(
                "שגיאה: מספר העמודים בקובץ לא תואם.\n"
                f"מספר נמענים: {len(last_names)}\n"
                f"עמודים לנמען: {pages_per_recipient}\n"
                f"עמודים צפויים: {expected_pages}\n"
                f"עמודים בקובץ: {total_pages}\n"
                "יש לבדוק את האקסל ואת מספר העמודים לנמען."
            )
        for i, last_name in enumerate(last_names):
            if last_name is None:
                continue
            start = i * pages_per_recipient
            end = start + pages_per_recipient - 1

            safe_name = "".join(c for c in last_name if c.isalnum() or c in (' ', '-', '_')).strip()
            output_path = os.path.join(output_folder, f"{base_name}_{safe_name}.pdf")

            with fitz.open() as new_doc:
                new_doc.insert_pdf(doc, from_page=start, to_page=end)
                new_doc.save(output_path, garbage=4, deflate=True, clean=True)

            created.append(output_path)
            print(f"נוצר: {os.path.basename(output_path)}")

    return created


# ══════════════════════════════════════════════════════════════════════════════
# STEP 2 — GUI בחירת מיקום חותמת
# ══════════════════════════════════════════════════════════════════════════════

class StampPositionPicker:
    PREVIEW_MAX = 900
    STAMP_PREVIEW_SIZE = 80

    def __init__(self, pdf_path: str, stamp_path: str, parent_root):
        self.result = None
        doc = fitz.open(pdf_path)
        page = doc[0]
        self.pdf_w = page.rect.width
        self.pdf_h = page.rect.height
        scale = min(self.PREVIEW_MAX / self.pdf_w, self.PREVIEW_MAX / self.pdf_h, 1.5)
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        doc.close()

        self.scale = scale
        self.canvas_w = pix.width
        self.canvas_h = pix.height

        bg_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        self._bg_tk = ImageTk.PhotoImage(bg_img, master=parent_root)

        stamp_pil = Image.open(stamp_path).convert("RGBA")
        stamp_pil = stamp_pil.resize((self.STAMP_PREVIEW_SIZE, self.STAMP_PREVIEW_SIZE), Image.LANCZOS)
        self._stamp_tk = ImageTk.PhotoImage(stamp_pil, master=parent_root)
        self._stamp_half = self.STAMP_PREVIEW_SIZE // 2

        self.root = tk.Toplevel(parent_root)
        self.root.title("📌 בחר מיקום לחותמת")
        self.root.resizable(False, False)
        self.root.grab_set()

        self.canvas = tk.Canvas(self.root, width=self.canvas_w, height=self.canvas_h, cursor="crosshair")
        self.canvas.pack()
        self.canvas.create_image(0, 0, anchor="nw", image=self._bg_tk)

        cx, cy = self.canvas_w // 2, self.canvas_h // 2
        self._stamp_id = self.canvas.create_image(cx, cy, anchor="center", image=self._stamp_tk)

        btn_frame = tk.Frame(self.root)
        btn_frame.pack(fill="x", pady=6, padx=8)
        tk.Button(btn_frame, text="✅ אישור", width=14, bg="#27ae60", fg="white",
                  font=("Arial", 11, "bold"), command=self._confirm).pack(side="right", padx=4)
        tk.Button(btn_frame, text="❌ ביטול", width=14, bg="#e74c3c", fg="white",
                  font=("Arial", 11, "bold"), command=self._cancel).pack(side="right", padx=4)

        self._coord_var = tk.StringVar(value="")
        tk.Label(btn_frame, textvariable=self._coord_var, font=("Arial", 10)).pack(side="left", padx=6)

        self.canvas.tag_bind(self._stamp_id, "<ButtonPress-1>", self._on_press)
        self.canvas.tag_bind(self._stamp_id, "<B1-Motion>", self._on_drag)
        self.canvas.bind("<ButtonPress-1>", self._on_canvas_click)
        self._drag_x = self._drag_y = 0
        self._update_label(cx, cy)

    def _on_press(self, event):
        self._drag_x, self._drag_y = event.x, event.y

    def _on_drag(self, event):
        dx, dy = event.x - self._drag_x, event.y - self._drag_y
        self.canvas.move(self._stamp_id, dx, dy)
        self._drag_x, self._drag_y = event.x, event.y
        cx, cy = self.canvas.coords(self._stamp_id)
        self._clamp(cx, cy)
        self._update_label(*self.canvas.coords(self._stamp_id))

    def _on_canvas_click(self, event):
        self.canvas.coords(self._stamp_id, event.x, event.y)
        self._clamp(event.x, event.y)
        self._update_label(*self.canvas.coords(self._stamp_id))

    def _clamp(self, cx, cy):
        h = self._stamp_half
        cx = max(h, min(cx, self.canvas_w - h))
        cy = max(h, min(cy, self.canvas_h - h))
        self.canvas.coords(self._stamp_id, cx, cy)

    def _update_label(self, cx, cy):
        px = int((cx - self._stamp_half) / self.scale)
        py = int((cy - self._stamp_half) / self.scale)
        self._coord_var.set(f"מיקום ב-PDF:  X={px}  Y={py}")

    def _confirm(self):
        cx, cy = self.canvas.coords(self._stamp_id)
        self.result = (int((cx - self._stamp_half) / self.scale),
                       int((cy - self._stamp_half) / self.scale))
        self.root.destroy()

    def _cancel(self):
        self.root.destroy()

    def ask(self):
        self.root.wait_window()
        return self.result


# ══════════════════════════════════════════════════════════════════════════════
# STEP 3 — הוספת חותמת לקבצים ושמירה בתיקיית signed (מתוקן ומעודכן)
# ══════════════════════════════════════════════════════════════════════════════

def stamp_pdfs(pdf_paths: list, output_folder: str, stamp_img: str, stamp_x: int, stamp_y: int,
               stamp_size: int = 120) -> list:
    """מוסיף חותמת לכל קובץ ושומר בתוך תת-תיקייה בשם signed כדי למנוע שגיאות הצפנה."""
    signed_folder = os.path.join(output_folder, "signed")
    os.makedirs(signed_folder, exist_ok=True)

    stamped = []
    for pdf_path in pdf_paths:
        if not pdf_path or not os.path.exists(pdf_path):
            stamped.append(None)
            continue
        try:
            doc = fitz.open(pdf_path)
            rect = fitz.Rect(stamp_x, stamp_y, stamp_x + stamp_size, stamp_y + stamp_size)
            for page in doc:
                page.insert_image(rect, filename=stamp_img)

            # נתיב שמירה חדש בתוך תיקיית signed עם אותו שם קובץ
            file_name = os.path.basename(pdf_path)
            new_signed_path = os.path.join(signed_folder, file_name)

            # שמירה רגילה ונקייה לקובץ חדש (מונע את שגיאת incremental)
            doc.save(new_signed_path, garbage=4, deflate=True)
            doc.close()

            stamped.append(new_signed_path)
            print(f"נחתם ונשמר ב-signed: {file_name}")
        except Exception as e:
            print(f"שגיאה בחתימה על {os.path.basename(pdf_path)}: {e}")
            stamped.append(None)
    return stamped


# ══════════════════════════════════════════════════════════════════════════════
# STEP 0 — דיאלוג פתיחה
# ══════════════════════════════════════════════════════════════════════════════

def ask_opening_dialog(root) -> dict | None:
    """
    מציג חלון פתיחה לבחירת ערוץ שליחה ומצב PDF.
    מחזיר dict עם מפתחות 'channel' ו-'pdf_mode', או None אם המשתמש ביטל.
      channel:  'email' | 'whatsapp' | 'both'
      pdf_mode: 'none' | 'single' | 'single_stamp' | 'split_stamp'
    """
    result = {"channel": None, "pdf_mode": None}

    dialog = tk.Toplevel(root)
    dialog.title("הגדרות שליחה")
    dialog.resizable(False, False)
    dialog.attributes("-topmost", True)
    dialog.grab_set()

    # ── ערוץ שליחה ──────────────────────────────────────────────────────────
    ch_frame = tk.LabelFrame(dialog, text="ערוץ שליחה", font=("Arial", 10, "bold"),
                             padx=10, pady=8)
    ch_frame.pack(fill="x", padx=16, pady=(14, 6))

    channel_var = tk.StringVar(value="both")
    for val, lbl in [("email", "מייל בלבד"), ("whatsapp", "וואטסאפ בלבד"), ("both", "מייל + וואטסאפ")]:
        tk.Radiobutton(ch_frame, text=lbl, variable=channel_var, value=val,
                       font=("Arial", 10)).pack(anchor="w")

    # ── מצב PDF ─────────────────────────────────────────────────────────────
    pdf_frame = tk.LabelFrame(dialog, text="קובץ PDF מצורף", font=("Arial", 10, "bold"),
                              padx=10, pady=8)
    pdf_frame.pack(fill="x", padx=16, pady=(6, 6))

    pdf_var = tk.StringVar(value="none")
    for val, lbl in [
        ("none", "ללא PDF"),
        ("single", "קובץ יחיד משותף לכולם"),
        ("single_stamp", "קובץ יחיד משותף + חותמת"),
        ("split_stamp", "פיצול לפי שם משפחה + חותמת"),
        ("pre_split", "קבצים מפוצלים קיימים (תיקיית signed)"),
    ]:
        tk.Radiobutton(pdf_frame, text=lbl, variable=pdf_var, value=val,
                       font=("Arial", 10)).pack(anchor="w")

    # ── כפתורים ─────────────────────────────────────────────────────────────
    btn_frame = tk.Frame(dialog)
    btn_frame.pack(pady=(6, 14))

    def on_confirm():
        result["channel"] = channel_var.get()
        result["pdf_mode"] = pdf_var.get()
        dialog.destroy()

    def on_cancel():
        dialog.destroy()

    tk.Button(btn_frame, text="המשך ▶", font=("Arial", 10, "bold"),
              bg="#2980b9", fg="white", padx=18, command=on_confirm).pack(side="left", padx=6)
    tk.Button(btn_frame, text="ביטול", font=("Arial", 10),
              padx=12, command=on_cancel).pack(side="left", padx=6)

    root.wait_window(dialog)
    if result["channel"] is None:
        return None
    return result


# ══════════════════════════════════════════════════════════════════════════════
# STEP 3B — חותמת על קובץ יחיד
# ══════════════════════════════════════════════════════════════════════════════

def stamp_single_pdf(pdf_path: str, stamp_img: str, stamp_x: int, stamp_y: int, stamp_size: int = 120) -> str | None:
    """מוסיף חותמת לקובץ יחיד ושומר עותק חתום בתת-תיקיית signed."""
    output_folder = os.path.dirname(pdf_path)
    signed_folder = os.path.join(output_folder, "signed")
    os.makedirs(signed_folder, exist_ok=True)

    file_name = os.path.basename(pdf_path)
    new_signed_path = os.path.join(signed_folder, file_name)
    try:
        doc = fitz.open(pdf_path)
        rect = fitz.Rect(stamp_x, stamp_y, stamp_x + stamp_size, stamp_y + stamp_size)
        for page in doc:
            page.insert_image(rect, filename=stamp_img)
        doc.save(new_signed_path, garbage=4, deflate=True)
        doc.close()
        print(f"קובץ יחיד נחתם: {file_name}")
        return new_signed_path
    except Exception as e:
        print(f"שגיאה בחתימה על קובץ יחיד: {e}")
        return None


# ══════════════════════════════════════════════════════════════════════════════
# STEP 4A — עורך הודעת מייל (pywebview)
# ══════════════════════════════════════════════════════════════════════════════

def load_email_templates():
    if os.path.exists(EMAIL_TEMPLATES_FILE):
        with open(EMAIL_TEMPLATES_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []


def save_email_templates(templates):
    with open(EMAIL_TEMPLATES_FILE, "w", encoding="utf-8") as f:
        json.dump(templates, f, ensure_ascii=False, indent=2)


class EmailEditorAPI:
    def __init__(self):
        self.result = None
        self._window = None
        self._templates = load_email_templates()

    def set_window(self, w):
        self._window = w

    def get_templates_json(self):
        return json.dumps(self._templates, ensure_ascii=False)

    def save_templates(self, data_json):
        self._templates = json.loads(data_json)
        save_email_templates(self._templates)

    def confirm(self, data_json):
        self.result = json.loads(data_json)
        self._window.destroy()

    def cancel(self):
        self.result = None
        self._window.destroy()


def ask_for_email_message():
    api = EmailEditorAPI()
    window = webview.create_window(
        "כתיבת הודעת מייל", url=EMAIL_EDITOR_HTML,
        js_api=api, width=700, height=780, resizable=True
    )
    api.set_window(window)
    webview.start()
    return api.result


# ══════════════════════════════════════════════════════════════════════════════
# STEP 4B — עורך הודעת וואטסאפ (tkinter)
# ══════════════════════════════════════════════════════════════════════════════

def load_wa_templates():
    if os.path.exists(WA_TEMPLATES_FILE):
        with open(WA_TEMPLATES_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return []


def save_wa_templates(templates):
    with open(WA_TEMPLATES_FILE, "w", encoding="utf-8") as f:
        json.dump(templates, f, ensure_ascii=False, indent=2)


def ask_for_whatsapp_message(root) -> str | None:
    result = {"text": None}
    templates = load_wa_templates()

    dialog = tk.Toplevel(root)
    dialog.title("הודעת וואטסאפ")
    dialog.geometry("560x500")
    dialog.attributes("-topmost", True)
    dialog.grab_set()

    if templates:
        tk.Label(dialog, text="תבניות שמורות:", font=("Arial", 10, "bold")).pack(anchor="w", padx=10, pady=(10, 2))
        lf = tk.Frame(dialog)
        lf.pack(fill="x", padx=10)
        sb = tk.Scrollbar(lf, orient="vertical")
        lb = tk.Listbox(lf, font=("Arial", 10), height=4, yscrollcommand=sb.set)
        sb.config(command=lb.yview)
        sb.pack(side="right", fill="y")
        lb.pack(side="left", fill="x", expand=True)
        for t in templates:
            lb.insert("end", t["name"])

        def on_load():
            sel = lb.curselection()
            if sel:
                text_box.delete("1.0", "end")
                text_box.insert("1.0", templates[sel[0]]["text"])

        def on_delete():
            sel = lb.curselection()
            if sel and messagebox.askyesno("מחיקה", f"למחוק '{templates[sel[0]]['name']}'?", parent=dialog):
                templates.pop(sel[0])
                save_wa_templates(templates)
                lb.delete(sel[0])

        bf = tk.Frame(dialog)
        bf.pack(anchor="w", padx=10, pady=(0, 4))
        tk.Button(bf, text="טען", font=("Arial", 9), padx=8, command=on_load).pack(side="left", padx=(0, 4))
        tk.Button(bf, text="מחק", font=("Arial", 9), padx=8, command=on_delete).pack(side="left")

    tk.Label(dialog, text="הודעה (ניתן להשתמש בפלייסהולדרים):", font=("Arial", 10)).pack(anchor="w", padx=10,
                                                                                         pady=(6, 2))

    ph_frame = tk.Frame(dialog)
    ph_frame.pack(anchor="w", padx=10, pady=(0, 2))

    text_box = tk.Text(dialog, font=("Arial", 11), height=7, wrap="word")

    tk.Button(ph_frame, text="שם פרטי", font=("Arial", 9), bg="#e8e8e8",
              command=lambda: text_box.insert("insert", "{first_name}")).pack(side="left", padx=(0, 4))
    tk.Button(ph_frame, text="שם משפחה", font=("Arial", 9), bg="#e8e8e8",
              command=lambda: text_box.insert("insert", "{last_name}")).pack(side="left", padx=(0, 4))
    tk.Button(ph_frame, text="פרטים", font=("Arial", 9), bg="#e8e8e8",
              command=lambda: text_box.insert("insert", "{details}")).pack(side="left", padx=(0, 4))
    tk.Button(ph_frame, text="מייל", font=("Arial", 9), bg="#e8e8e8",
              command=lambda: text_box.insert("insert", "{email}")).pack(side="left")

    text_box.pack(fill="both", expand=True, padx=10, pady=(0, 4))
    text_box.focus_set()

    def on_save_tpl():
        msg = text_box.get("1.0", "end-1c").strip()
        if not msg:
            return
        name = tk.simpledialog.askstring("שם תבנית", "שם התבנית:", parent=dialog)
        if name and name.strip():
            templates.append({"name": name.strip(), "text": msg})
            save_wa_templates(templates)
            if templates:
                lb.insert("end", name.strip())

    def on_confirm():
        msg = text_box.get("1.0", "end-1c").strip()
        if not msg:
            messagebox.showwarning("ריק", "ההודעה לא יכולה להיות ריקה.", parent=dialog)
            return
        result["text"] = msg
        dialog.destroy()

    btn_row = tk.Frame(dialog)
    btn_row.pack(pady=6)
    tk.Button(btn_row, text="שלח", font=("Arial", 10, "bold"),
              bg="#25D366", fg="white", padx=16, command=on_confirm).pack(side="left", padx=4)
    tk.Button(btn_row, text="💾 שמור תבנית", font=("Arial", 10),
              padx=10, command=on_save_tpl).pack(side="left", padx=4)
    tk.Button(btn_row, text="ביטול", font=("Arial", 10),
              padx=10, command=dialog.destroy).pack(side="left", padx=4)

    root.wait_window(dialog)
    return result["text"]


# ══════════════════════════════════════════════════════════════════════════════
# STEP 5A — שליחת מייל
# ══════════════════════════════════════════════════════════════════════════════

def render(text, first_name="", last_name="", details="", email=""):
    return (text.replace("{first_name}", first_name)
            .replace("{last_name}", last_name)
            .replace("{details}", details)
            .replace("{email}", email))


def send_email(server, gmail_user, to_email, subject, body_html, pdf_path=None):
    msg = MIMEMultipart()
    msg["From"] = gmail_user
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(f'<div dir="rtl" style="font-family:Arial;font-size:12pt;">{body_html}</div>', "html", "utf-8"))

    if pdf_path and os.path.exists(pdf_path):
        with open(pdf_path, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", "attachment", filename=os.path.basename(pdf_path))
        msg.attach(part)

    server.sendmail(
        gmail_user,
        to_email,
        msg.as_string()
    )


# ══════════════════════════════════════════════════════════════════════════════
# STEP 5B — שליחת וואטסאפ
# ══════════════════════════════════════════════════════════════════════════════

def focus_chrome():
    wins = gw.getWindowsWithTitle('Chrome')
    if wins:
        wins[0].activate()
        time.sleep(0.5)


def send_whatsapp(phone: str, text: str, pdf_path: str = None):
    url = f"https://web.whatsapp.com/send?phone={phone}"
    webbrowser.open(url)
    time.sleep(30)

    # שליחת טקסט
    pyperclip.copy(text)
    time.sleep(0.5)
    keyboard.send('ctrl+v')
    time.sleep(1)
    keyboard.send('enter')
    time.sleep(2)

    # שליחת קובץ
    if pdf_path and os.path.exists(pdf_path):
        import subprocess
        subprocess.run(
            ['powershell.exe', '-command', f'Set-Clipboard -Path \"{pdf_path}\"'],
            shell=False
        )
        time.sleep(1)
        focus_chrome()
        keyboard.send('ctrl+v')
        time.sleep(4)
        keyboard.send('enter')
        time.sleep(3)

    focus_chrome()
    keyboard.send('ctrl+w')
    time.sleep(2)
    keyboard.send('space')
    time.sleep(0.5)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    # ══ שלב 0: דיאלוג פתיחה ══════════════════════════════════════════════════
    settings = ask_opening_dialog(root)
    if not settings:
        return

    channel = settings["channel"]  # 'email' | 'whatsapp' | 'both'
    pdf_mode = settings["pdf_mode"]  # 'none' | 'single' | 'single_stamp' | 'split_stamp' | 'pre_split'

    required_fields = []
    optional_fields = [
        "Name",
        "Address",
        "Details",
        "Skip"
    ]
    if pdf_mode in ("split_stamp", "pre_split"):
        required_fields.append("Last Name")
    else:
        optional_fields.append("Last Name")
    if channel in ("whatsapp", "both"):
        required_fields.append("Phone Number")
    else:
        optional_fields.append("Phone Number")

    if channel in ("email", "both"):
        required_fields.append("Email")
    else:
        optional_fields.append("Email")

    recipients = open_recipients_mapper(
        parent=root,
        required_fields=required_fields,
        optional_fields=optional_fields
    )

    if recipients is None:
        return
    # ══ שלב 1: בחירת קבצים לפי מצב ══════════════════════════════════════════
    # משתנים שיאותחלו בהמשך לפי pdf_mode
    pdf_path = None
    stamp_img = None
    output_folder = None
    stamp_x = stamp_y = None

    if pdf_mode in ("single", "single_stamp"):
        pdf_path = filedialog.askopenfilename(title="בחר קובץ PDF לשליחה",
                                              filetypes=[("PDF", "*.pdf")])
        if not pdf_path:
            return

    if pdf_mode in ("single_stamp", "split_stamp"):
        stamp_img = filedialog.askopenfilename(title="בחר תמונת חותמת",
                                               filetypes=[("Images", "*.png;*.jpg;*.jpeg")])
        if not stamp_img:
            return

    if pdf_mode == "split_stamp":
        pdf_path = filedialog.askopenfilename(title="בחר את ה-PDF הגדול לפיצול",
                                              filetypes=[("PDF", "*.pdf")])
        if not pdf_path:
            return
        output_folder = filedialog.askdirectory(title="בחר תיקייה לשמירת הקבצים המפוצלים")
        if not output_folder:
            return

    if pdf_mode == "pre_split":
        signed_folder = filedialog.askdirectory(title="בחר את תיקיית signed עם הקבצים המפוצלים")
        if not signed_folder:
            return
        stamped_files = [os.path.join(signed_folder, f)
                         for f in os.listdir(signed_folder) if f.lower().endswith(".pdf")]
        if not stamped_files:
            messagebox.showerror("שגיאה", "לא נמצאו קבצי PDF בתיקייה שנבחרה.")
            return

    # ══ שלב 3: מיקום חותמת (אם רלוונטי) ════════════════════════════════════
    if pdf_mode in ("single_stamp", "split_stamp"):
        # לתצוגה מקדימה נשתמש בקובץ שנבחר (הגדול במצב split, היחיד במצב single_stamp)
        preview_pdf = pdf_path
        messagebox.showinfo("חותמת", "בחלון הבא בחר את מיקום החותמת על הקובץ.")
        picker = StampPositionPicker(preview_pdf, stamp_img, root)
        stamp_pos = picker.ask()
        if not stamp_pos:
            messagebox.showinfo("בוטל", "הפעולה בוטלה.")
            return
        stamp_x, stamp_y = stamp_pos

    # ══ שלב 4: עיבוד PDF ════════════════════════════════════════════════════

    # מצב: פיצול + חותמת — פיצול ראשון
    if pdf_mode == "split_stamp":
        # איסוף שמות משפחה בלבד לצורך הפיצול
        last_names_for_split = []
        for recipient in recipients:
            ln = str(recipient.get("Last Name")).strip()
            if ln.lower() in ('nan', ''):
                last_names_for_split.append(None)
                continue
            last_names_for_split.append(ln)

        pages_str = tk.simpledialog.askstring("פיצול", "כמה עמודים לכל נמען?",
                                              initialvalue="6", parent=root)
        if not pages_str:
            return
        try:
            pages_per_recipient = int(pages_str.strip())
            if pages_per_recipient < 1:
                raise ValueError
        except ValueError:
            messagebox.showerror("שגיאה", "יש להזין מספר שלם חיובי.")
            return

        print("\n── פיצול PDF ──")
        try:
            split_files = split_pdf(pdf_path, output_folder, last_names_for_split, pages_per_recipient)
        except ValueError as e:
            messagebox.showerror("שגיאה",e)
            return
        if not messagebox.askyesno("אישור המשך",
                                   f"הפיצול הסתיים — נוצרו {len(split_files)} קבצים.\n\nלהמשיך להוספת חותמת?"):
            messagebox.showinfo("עצירה", "התהליך הופסק לאחר הפיצול.")
            return

        print("\n── הוספת חותמת ──")
        stamped_files = stamp_pdfs(split_files, output_folder, stamp_img, stamp_x, stamp_y)

        if not messagebox.askyesno("אישור שליחה",
                                   f"החותמת הוספה לכל הקבצים.\n\nלהמשיך לשליחה?"):
            messagebox.showinfo("עצירה", "התהליך הופסק לאחר הוספת החותמת.")
            return

    # מצב: קובץ יחיד + חותמת — חותמים פעם אחת
    elif pdf_mode == "single_stamp":
        print("\n── הוספת חותמת לקובץ יחיד ──")
        stamped_single = stamp_single_pdf(pdf_path, stamp_img, stamp_x, stamp_y)
        if not stamped_single:
            messagebox.showerror("שגיאה", "הוספת החותמת נכשלה.")
            return
        if not messagebox.askyesno("אישור שליחה",
                                   f"החותמת הוספה.\n\nלהמשיך לשליחה?"):
            return

    # ══ שלב 5: כתיבת הודעות ══════════════════════════════════════════════════
    email_data = None
    wa_template = None

    if channel in ("email", "both"):
        messagebox.showinfo("מייל", "כעת כתוב את הודעת המייל.")
        email_data = ask_for_email_message()
        if not email_data:
            return

    if channel in ("whatsapp", "both"):
        messagebox.showinfo("וואטסאפ", "כעת כתוב את הודעת הוואטסאפ.")
        wa_template = ask_for_whatsapp_message(root)
        if not wa_template:
            return

    # ══ שלב 6: טעינת config Gmail (רק אם שולחים מייל) ══════════════════════
    GMAIL_USER = GMAIL_PASSWORD = None
    if channel in ("email", "both"):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                config = json.load(f)
            GMAIL_USER = config["gmail_user"]
            GMAIL_PASSWORD = config["gmail_password"]
        except Exception as e:
            messagebox.showerror("שגיאה", f"לא ניתן לקרוא את config.json: {e}")
            return
    email_server = None

    if channel in ("email", "both"):
        try:
            email_server = smtplib.SMTP_SSL(
                "smtp.gmail.com",
                465
            )

            email_server.login(
                GMAIL_USER,
                GMAIL_PASSWORD
            )

            print("החיבור לשרת המייל הצליח")

        except Exception as e:
            if email_server is not None:
                try:
                    email_server.quit()
                except Exception:
                    pass

            messagebox.showerror(
                "שגיאה",
                f"החיבור לשרת המייל נכשל:\n{e}"
            )
            return

    # ══ שלב 7: לולאת שליחה ══════════════════════════════════════════════════
    print("\n── שליחה ──")
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    report_lines = [f"דוח שליחה — {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n",
                    f"ערוץ: {channel} | PDF: {pdf_mode}\n",
                    "-" * 50 + "\n"]
    if recipients is None:
        return
    for index, recipient in enumerate(recipients,start=2):
        try:
            last_name = str(recipient.get("Last Name","")).strip()
            first_name = str(recipient.get("Name","")).strip()
            if first_name.lower() in ('nan', '') or "הערה" in first_name or "עמודה" in first_name:
                continue

            phone_num = str(recipient.get("Phone Number","")).strip()
            email_addr = str(recipient.get("Email","")).strip()
            if phone_num.lower() in ('nan', '') and email_addr.lower() in ('nan', ''):
                continue

            skip_val = str(recipient.get("Skip","")).strip()
            phone = phone_num.split('.')[0].replace("+", "").replace(" ", "")
            details = str(recipient.get("Details","")).strip()

            if skip_val.upper() in {'V', 'X'}:
                print(f"דילוג: {last_name}")
                report_lines.append(f"דילוג: {last_name}, שורה מספר: {index}\n")
                continue

            # ── קביעת קובץ PDF לשליחה ──────────────────────────────────────
            if pdf_mode == "none":
                pdf_to_send = None
            elif pdf_mode == "single":
                pdf_to_send = pdf_path
            elif pdf_mode == "single_stamp":
                pdf_to_send = stamped_single
            else:  # split_stamp / pre_split — חיפוש לפי שם משפחה בשם הקובץ
                safe_name = "".join(c for c in last_name if c.isalnum() or c in (' ', '-', '_')).strip()
                matched = [f for f in stamped_files if os.path.basename(f).endswith(f"_{safe_name}.pdf")]
                pdf_to_send = matched[0] if matched else None
                if pdf_to_send is None:
                    print(f"אזהרה: לא נמצא קובץ עבור {last_name}")

            # ── מייל ───────────────────────────────────────────────────────
            status_email = "—"
            if channel in ("email", "both") and "@" in email_addr and email_addr.lower() != 'nan':
                try:
                    subject = render(email_data["subject"], first_name, last_name, details, email_addr)
                    body_html = render(email_data["body"], first_name, last_name, details, email_addr)
                    send_email(email_server, GMAIL_USER, email_addr, subject, body_html, pdf_to_send)
                    status_email = "הצלחה"
                    print(f"מייל נשלח: {last_name}")
                except Exception as e:
                    status_email = f"שגיאה ({e})"
                    print(f"שגיאה במייל {last_name}: {e}")

            # ── וואטסאפ ────────────────────────────────────────────────────
            status_wa = "—"
            if channel in ("whatsapp", "both") and phone and phone.lower() != 'nan' and len(phone) >= 7:
                try:
                    wa_text = render(wa_template, first_name, last_name, details, email_addr)
                    send_whatsapp(phone, wa_text, pdf_to_send)
                    status_wa = "הצלחה"
                    print(f"וואטסאפ נשלח: {last_name}")
                except Exception as e:
                    status_wa = f"שגיאה ({e})"
                    print(f"שגיאה בוואטסאפ {last_name}: {e}")

            report_lines.append(f"{last_name} | מייל: {status_email} | וואטסאפ: {status_wa}\n")

        except Exception as e:
            report_lines.append(f"שגיאה כללית בשורה {index + 2}: {e}\n")
            print(f"שגיאה כללית בשורה {index + 2}: {e}")

    # ══ שלב 8: שמירת דוח ════════════════════════════════════════════════════
    report_path = os.path.join(os.path.dirname(BASE_DIR), f"Report_{timestamp}.txt")
    with open(report_path, "w", encoding="utf-8") as f:
        f.writelines(report_lines)

    messagebox.showinfo("סיום", f"התהליך הסתיים!\nדוח נשמר ב:\n{report_path}")


if __name__ == "__main__":
    main()