import json
import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk, filedialog, simpledialog
from PIL import Image, ImageTk
from urllib.request import urlopen
from io import BytesIO

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

from license_manager import (
    ensure_license,
    verify_license,
    schedule_periodic_license_check,
)


APP = "بوابة الضرائب المصرية"
# Use the executable's directory if the app is frozen (e.g., packaged with PyInstaller), otherwise use the script's directory
BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).parent
CONFIG = BASE / "config.json"

DEFAULTS = {
    "url": "https://eservice.incometax.gov.eg/etax/account/login",
    "user_field": "#lUserName",
    "pass_field": "#Pass",
    "captcha_field": "#CaptchaInputText",
    "invoice": {"url": "", "user_field": "", "pass_field": "", "captcha_field": ""},
    "nafeza": {"url": "", "user_field": "", "pass_field": "", "captcha_field": ""}
}

SERVICES = [("nafeza", "النافذة"), ("invoice", "الفاتورة"), ("tax", "اقرار ضريبي")]
LABELS = dict(SERVICES)

# Theme
BG = "#F4F7FB"
WHITE = "#FFFFFF"
PRIMARY = "#173B63"
ACCENT = "#2878D0"
TEXT = "#24364B"
MUTED = "#718198"
BORDER = "#E1E8F0"
# List to store all loaded client data from the Excel file
clients = []
shown = []
search_after_id = None
last_query = None
list_rows = []
# Path to the currently selected Excel file, or None if no file is selected
selected_file = None
active_clients = set()
active_lock = threading.Lock()

# --------------------------------------------------
# Configuration
# --------------------------------------------------

def load_config():
    if not CONFIG.exists():
        CONFIG.write_text(
            json.dumps(DEFAULTS, indent=2),
            encoding="utf-8"
        )

    return json.loads(CONFIG.read_text(encoding="utf-8"))


def service_config(service):
    cfg = load_config()
    return cfg if service == "tax" else cfg.get(service, DEFAULTS[service])


# --------------------------------------------------
# Excel
# --------------------------------------------------

def text(value):
    if value is None:
        return ""

    if isinstance(value, float) and value.is_integer():
        value = int(value)

    return str(value)


def load_clients(file_path):
    book = load_workbook(file_path, read_only=True, data_only=True)

    try:
        rows = book.active.iter_rows(values_only=True)

        header = [text(h).strip().lower() for h in next(rows, [])]

        missing = {"name", "username", "pass"} - set(header)

        if missing:
            raise ValueError(
                "أعمدة ناقصة: " + ", ".join(sorted(missing))
            )

        result = []

        for row in rows:
            item = {key: text(value) for key, value in zip(header, row)}

            if item.get("name", "").strip():
                item["_search_name"] = item["name"].casefold()
                result.append(item)

        return result

    finally:
        book.close()


def import_excel():
    global selected_file

    file_path = filedialog.askopenfilename(
        title="اختر ملف العملاء",
        filetypes=[("ملفات Excel", "*.xlsx *.xlsm"), ("كل الملفات", "*.*")]
    )
    if not file_path:
        return

    status_var.set("جارٍ قراءة ملف العملاء…")
    import_button.configure(state="disabled")
    reload_button.configure(state="disabled")

    def work():
        try:
            loaded = load_clients(file_path)
            if not loaded:
                root.after(0, lambda: import_failed("لا يوجد عملاء في الملف المختار."))
                return
            root.after(0, lambda: import_succeeded(file_path, loaded))
        except Exception as exc:
            root.after(0, lambda err=str(exc): import_failed(f"تعذر استيراد الملف:\n\n{err}"))

    threading.Thread(target=work, daemon=True).start()


def import_succeeded(file_path, loaded):
    global selected_file, last_query
    selected_file = Path(file_path)
    clients[:] = loaded
    file_var.set(f"الملف: {selected_file.name}")
    last_query = None
    show_names()
    status_var.set("تم استيراد الملف بنجاح")
    import_button.configure(state="normal")
    reload_button.configure(state="normal")


def import_failed(message):
    status_var.set("جاهز")
    import_button.configure(state="normal")
    reload_button.configure(state="normal")
    messagebox.showerror(APP, message)


def reload_excel():
    if selected_file is None:
        messagebox.showinfo(APP, "من فضلك استورد ملف Excel أولاً.")
        return
    if import_button.instate(["disabled"]):
        return

    path = selected_file
    status_var.set("جارٍ تحديث البيانات…")
    import_button.configure(state="disabled")
    reload_button.configure(state="disabled")

    def work():
        try:
            loaded = load_clients(path)
            if not loaded:
                raise ValueError("لا يوجد عملاء في الملف المختار.")
            root.after(0, lambda: reload_succeeded(loaded))
        except Exception as exc:
            root.after(0, lambda err=str(exc): import_failed(f"تعذر تحديث البيانات:\n\n{err}"))

    threading.Thread(target=work, daemon=True).start()


def reload_succeeded(loaded):
    global last_query
    clients[:] = loaded
    last_query = None
    show_names()
    status_var.set("تم تحديث البيانات بنجاح")
    import_button.configure(state="normal")
    reload_button.configure(state="normal")


# --------------------------------------------------
# Playwright
# --------------------------------------------------

def browse(user, password, cfg):

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=False)

        page = browser.new_page(no_viewport=True)

        page.goto(cfg["url"], wait_until="domcontentloaded", timeout=60000)

        def field(key):
            return page.locator(cfg[key] + " >> visible=true").first

        field("user_field").fill(user)
        field("pass_field").fill(password)

        if cfg.get("captcha_field"):
            try:
                field("captcha_field").focus(timeout=3000)
            except Exception:
                pass

        page.wait_for_event("close", timeout=0)


def client_credentials(client, service):
    if service != "tax" and f"{service}_user" in client:
        return client[f"{service}_user"].strip(), client.get(f"{service}_pass", "")
    return client.get("username", "").strip(), client.get("pass", "")


def open_client(client, service):
    name = client["name"]
    title = f"{name} - {LABELS[service]}"

    try:
        cfg = dict(service_config(service))
    except Exception as exc:
        messagebox.showerror(APP, f"خطأ في ملف config.json:\n\n{exc}")
        return

    if service == "tax" and client.get("url", "").strip():
        cfg["url"] = client["url"].strip()

    if not all(cfg.get(key) for key in ("url", "user_field", "pass_field")):
        messagebox.showinfo(APP, f"لم يتم إعداد رابط {LABELS[service]} بعد.")
        return

    user, password = client_credentials(client, service)
    if not user or not password:
        messagebox.showwarning(APP, f"بيانات الدخول ناقصة: {title}")
        return

    key = (name, service)

    with active_lock:
        if key in active_clients:
            status_var.set(f"{title}: مفتوح بالفعل")
            return

        active_clients.add(key)

    status_var.set(f"جارٍ فتح: {title}")

    def work():
        try:
            browse(user, password, cfg)

        except Exception as e:
            message = f"{title}: {e}"

            root.after(
                0,
                lambda msg=message: messagebox.showerror(APP, msg)
            )

        finally:
            with active_lock:
                active_clients.discard(key)

            root.after(0, lambda: status_var.set("جاهز"))

    threading.Thread(target=work, daemon=True).start()


# --------------------------------------------------
# Search and List
# --------------------------------------------------

def show_names(*_):
    """Refresh client rows and their three service shortcut cells."""
    global selected_index, last_query, search_after_id
    search_after_id = None
    query = search_var.get().strip().casefold()
    if query == last_query:
        return
    last_query = query
    shown[:] = [c for c in clients if query in c.get("_search_name", c["name"].casefold())]
    selected_index = None
    current_rows = names.get_children()
    if current_rows:
        names.delete(*current_rows)
    for index, client in enumerate(shown):
        values = [f"↗  {label}" for _service, label in SERVICES] + [client["name"]]
        names.insert(
            "",
            tk.END,
            iid=str(index),
            values=values,
            tags=("even" if index % 2 == 0 else "odd",)
        )
    count_var.set(f"عرض {len(shown)} من {len(clients)} عميل")


def schedule_show_names(*_):
    """Debounce input so filtering/rendering runs after typing pauses."""
    global search_after_id
    if search_after_id is not None:
        root.after_cancel(search_after_id)
    search_after_id = root.after(120, show_names)


def get_selected_client():
    selection = names.selection()
    if not selection:
        return None
    index = int(selection[0])
    return shown[index] if index < len(shown) else None


def on_open():
    """Open the tax-service login for the selected client."""
    client = get_selected_client()
    if client:
        open_client(client, "tax")
    else:
        messagebox.showinfo(APP, "من فضلك اختر عميلاً أولاً.")


def on_click(event):
    row = names.identify_row(event.y)
    if not row or names.identify_region(event.x, event.y) != "cell":
        return
    column = int(names.identify_column(event.x)[1:]) - 1
    if column < len(SERVICES):
        open_client(shown[int(row)], SERVICES[column][0])


def on_hover(event):
    row = names.identify_row(event.y)
    is_service_cell = (
        row
        and names.identify_region(event.x, event.y) == "cell"
        and int(names.identify_column(event.x)[1:]) - 1 < len(SERVICES)
    )
    names.configure(cursor="hand2" if is_service_cell else "arrow")


def on_enter(_):
    client = get_selected_client()
    if client:
        open_client(client, "tax")
    return "break"


def on_select(_):
    client = get_selected_client()

    if client:
        status_var.set(f"{client['name']}")


def clear_search():
    search_var.set("")
    search_entry.focus_set()


# --------------------------------------------------
# Main Window
# --------------------------------------------------

root = tk.Tk()
root.state("zoomed")

root.title(APP)
window_width = min(600, root.winfo_screenwidth() - 40)
window_height = min(720, root.winfo_screenheight() - 80)
root.geometry(f"{window_width}x{window_height}")
root.minsize(min(500, window_width), min(570, window_height))
root.configure(bg=BG)

root.option_add("*Font", ("Tahoma", 12))

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Primary.TButton",
    background=ACCENT,
    foreground=WHITE,
    font=("Tahoma", 10, "bold"),
    padding=(16, 11),
    borderwidth=0
)

style.map(
    "Primary.TButton",
    background=[("disabled", "#A9BED4"), ("pressed", "#1B5FA5"), ("active", "#1D62AD")],
    foreground=[("disabled", "#F5F7FA")]
)

style.configure(
    "Secondary.TButton",
    background="#E9F0F7",
    foreground=PRIMARY,
    font=("Tahoma", 10, "bold"),
    padding=(14, 11),
    borderwidth=0
)

style.map(
    "Secondary.TButton",
    background=[("pressed", "#D4E1EE"), ("active", "#DCE7F2")]
)

style.configure(
    "Treeview",
    background=WHITE,
    fieldbackground=WHITE,
    foreground=TEXT,
    font=("Tahoma", 10),
    rowheight=42,
    borderwidth=0,
    relief="flat"
)
style.configure(
    "Treeview.Heading",
    background="#EDF2F8",
    foreground=PRIMARY,
    font=("Tahoma", 10, "bold"),
    padding=(8, 11),
    relief="flat"
)
style.map("Treeview.Heading", background=[("active", "#E3EBF4")])
style.map(
    "Treeview",
    background=[("selected", ACCENT)],
    foreground=[("selected", WHITE)]
)


# --------------------------------------------------
# Header
# --------------------------------------------------

LOGO_URL = "https://eservice.incometax.gov.eg/ETax/images/logo.png"
LOGO_FILE = BASE / "logo.png"

header = tk.Frame(root, bg=PRIMARY, height=128)
header.pack(fill="x")
header.pack_propagate(False)

# Header layout
header_content = tk.Frame(header, bg=PRIMARY)
header_content.pack(fill="both", expand=True, padx=30)

# Logo
logo_label = tk.Label(header_content, bg=PRIMARY)
logo_label.pack(side="left", padx=(5, 20), pady=10)


def load_logo():
    try:
        if LOGO_FILE.exists():
            image_data = LOGO_FILE.read_bytes()
        else:
            with urlopen(LOGO_URL, timeout=10) as response:
                image_data = response.read()

            # Cache downloaded logo locally
            LOGO_FILE.write_bytes(image_data)

        image = Image.open(BytesIO(image_data)).convert("RGBA")
        image.thumbnail((85, 85), Image.Resampling.LANCZOS)

        logo_photo = ImageTk.PhotoImage(image)

        logo_label.configure(image=logo_photo)
        logo_label.image = logo_photo

    except Exception as e:
        print(f"Logo loading failed: {e}")


# Title
title_frame = tk.Frame(header_content, bg=PRIMARY)
title_frame.pack(side="left", expand=True, fill="both")

tk.Label(
    title_frame,
    text="بوابة الضرائب المصرية",
    bg=PRIMARY,
    fg=WHITE,
    font=("Tahoma", 21, "bold")
).pack(anchor="center", pady=(34, 5))

tk.Label(
    title_frame,
    text="إدارة بيانات العملاء وتسجيل الدخول بسهولة",
    bg=PRIMARY,
    fg="#B9CCE4",
    font=("Tahoma", 11)
).pack()

# Load logo
load_logo()


# --------------------------------------------------
# Content
# --------------------------------------------------

content = tk.Frame(root, bg=BG)
content.pack(fill="both", expand=True, padx=30, pady=22)


# Excel Import Section

tk.Label(
    content,
    text="ملف بيانات العملاء",
    bg=BG,
    fg=TEXT,
    font=("Tahoma", 11, "bold")
).pack(anchor="e", pady=(0, 9))

file_frame = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1,
    bd=0
)

file_frame.pack(fill="x", pady=(0, 8))

file_var = tk.StringVar(value="لم يتم استيراد أي ملف")

tk.Label(
    file_frame,
    textvariable=file_var,
    bg=WHITE,
    fg=MUTED,
    font=("Tahoma", 10),
    anchor="e"
).pack(fill="x", padx=14, pady=12)

excel_actions = tk.Frame(content, bg=BG)
excel_actions.pack(fill="x", pady=(0, 20))

import_button = ttk.Button(
    excel_actions,
    text="📂  استيراد ملف Excel",
    style="Primary.TButton",
    command=import_excel
)
import_button.pack(side="right", expand=True, fill="x", padx=(5, 0))

reload_button = ttk.Button(
    excel_actions,
    text="↻  تحديث البيانات",
    style="Secondary.TButton",
    command=reload_excel
)
reload_button.pack(side="right", expand=True, fill="x", padx=(0, 5))


# Search Section

tk.Label(
    content,
    text="البحث عن عميل",
    bg=BG,
    fg=TEXT,
    font=("Tahoma", 11, "bold")
).pack(anchor="e", pady=(0, 9))

search_frame = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1,
    bd=0
)

search_frame.pack(fill="x", pady=(0, 18))

search_var = tk.StringVar()

search_entry = tk.Entry(
    search_frame,
    textvariable=search_var,
    font=("Tahoma", 12),
    bg=WHITE,
    fg=TEXT,
    relief="flat",
    justify="right",
    insertbackground=ACCENT
)

search_entry.pack(side="right", fill="x", expand=True, padx=14, pady=13)

tk.Button(
    search_frame,
    text="✕",
    command=clear_search,
    bg=WHITE,
    fg=MUTED,
    relief="flat",
    font=("Tahoma", 12),
    cursor="hand2"
).pack(side="left", padx=10)


# Client Directory

list_header = tk.Frame(content, bg=BG)
list_header.pack(fill="x", pady=(0, 9))

tk.Label(
    list_header,
    text="قائمة العملاء",
    bg=BG,
    fg=TEXT,
    font=("Tahoma", 11, "bold")
).pack(side="right")

count_var = tk.StringVar(value="عرض 0 من 0 عميل")

tk.Label(
    list_header,
    textvariable=count_var,
    bg=BG,
    fg=MUTED,
    font=("Tahoma", 9)
).pack(side="left")

# # Open Button

# ttk.Button(
#     content,
#     text="فتح حساب العميل",
#     style="Primary.TButton",
#     command=on_open,
#     padding=(12, 10),
#     cursor="hand2",
# ).pack(side="bottom", fill="x", pady=(15, 5))


# Client list with three highlighted service shortcuts per row
list_container = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1,
    bd=0
)
list_container.pack(fill="both", expand=True)

scrollbar = ttk.Scrollbar(list_container, orient="vertical")
scrollbar.pack(side="right", fill="y")

columns = [service for service, _label in SERVICES] + ["name"]
names = ttk.Treeview(list_container, columns=columns, show="headings", selectmode="browse", yscrollcommand=scrollbar.set)
for service, label in SERVICES:
    names.heading(service, text=label, anchor="center")
    names.column(service, width=105, minwidth=88, stretch=False, anchor="center")
names.heading("name", text="اسم العميل", anchor="e")
names.column("name", width=180, minwidth=120, anchor="e")
names.pack(side="left", fill="both", expand=True, padx=8, pady=8)
scrollbar.config(command=names.yview)
names.tag_configure("even", background=WHITE)
names.tag_configure("odd", background="#F8FAFD")

selected_index = None

# --------------------------------------------------
# Footer
# --------------------------------------------------

footer = tk.Frame(root, bg="#E8EDF4", height=40)

footer.pack(fill="x", side="bottom")
footer.pack_propagate(False)

status_var = tk.StringVar(value="جاهز")

# Application Status
tk.Label(
    footer,
    textvariable=status_var,
    bg="#E8EDF4",
    fg=MUTED,
    font=("Segoe UI", 12),
    anchor="e"
).pack(side="right", fill="y", padx=15)

# Copyright
tk.Label(
    footer,
    text="© 2026 Mohamed Ahmed",
    bg="#E8EDF4",
    fg=MUTED,
    font=("Segoe UI", 9),
    anchor="w"
).pack(side="left", fill="y", padx=15)


# --------------------------------------------------
# Events
# --------------------------------------------------

search_var.trace_add("write", schedule_show_names)

names.bind("<ButtonRelease-1>", on_click)
names.bind("<Motion>", on_hover)
names.bind("<<TreeviewSelect>>", on_select)
names.bind("<Double-Button-1>", lambda _: on_open())
root.bind("<Return>", on_enter)

search_entry.focus_set()

# --------------------------------------------------
# License activation
# --------------------------------------------------

root.withdraw()

if ensure_license(root):
    root.deiconify()
    schedule_periodic_license_check(root)
    root.mainloop()
else:
    root.destroy()
