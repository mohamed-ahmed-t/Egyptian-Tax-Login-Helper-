
import json
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk, filedialog
from PIL import Image, ImageTk
from urllib.request import urlopen
from io import BytesIO

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright


APP = "بوابة الضرائب المصرية"
BASE = Path(sys.executable if getattr(sys, "frozen", False) else __file__).parent
CONFIG = BASE / "config.json"

DEFAULTS = {
    "url": "https://eservice.incometax.gov.eg/etax/account/login",
    "user_field": "#lUserName",
    "pass_field": "#Pass",
    "captcha_field": "#CaptchaInputText"
}

# Theme
BG = "#F3F6FB"
WHITE = "#FFFFFF"
PRIMARY = "#17365D"
ACCENT = "#2878D0"
TEXT = "#25344A"
MUTED = "#718096"
BORDER = "#DFE6EF"

clients = []
shown = []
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
    book = load_workbook(
        file_path,
        read_only=True,
        data_only=True
    )

    try:
        rows = book.active.iter_rows(values_only=True)

        header = [
            text(h).strip().lower()
            for h in next(rows, [])
        ]

        missing = {"name", "username", "pass"} - set(header)

        if missing:
            raise ValueError(
                "Missing columns: " + ", ".join(sorted(missing))
            )

        result = []

        for row in rows:
            item = {
                key: text(value)
                for key, value in zip(header, row)
            }

            if item.get("name", "").strip():
                result.append(item)

        return result

    finally:
        book.close()


def import_excel():
    global selected_file

    file_path = filedialog.askopenfilename(
        title="Select Clients Excel File",
        filetypes=[
            ("Excel Files", "*.xlsx *.xlsm"),
            ("All Files", "*.*")
        ]
    )

    if not file_path:
        return

    try:
        new_clients = load_clients(file_path)

        if not new_clients:
            messagebox.showwarning(
                APP,
                "No clients found in the selected Excel file."
            )
            return

        selected_file = Path(file_path)

        clients.clear()
        clients.extend(new_clients)

        file_var.set(f"File: {selected_file.name}")

        show_names()

        status_var.set("Excel imported successfully")

    except Exception as e:
        messagebox.showerror(
            APP,
            f"Could not import Excel file:\n\n{e}"
        )


def reload_excel():
    if selected_file is None:
        messagebox.showinfo(
            APP,
            "Please import an Excel file first."
        )
        return

    try:
        new_clients = load_clients(selected_file)

        clients.clear()
        clients.extend(new_clients)

        show_names()

        status_var.set("Excel refreshed successfully")

    except Exception as e:
        messagebox.showerror(
            APP,
            f"Could not reload Excel file:\n\n{e}"
        )


# --------------------------------------------------
# Playwright
# --------------------------------------------------

def browse(user, password, url):
    cfg = load_config()

    with sync_playwright() as p:
        browser = p.chromium.launch(
            channel="msedge",
            headless=False
        )

        page = browser.new_page(no_viewport=True)

        page.goto(url or cfg["url"])

        def field(key):
            return page.locator(
                cfg[key] + " >> visible=true"
            ).first

        field("user_field").fill(user)
        field("pass_field").fill(password)

        try:
            field("captcha_field").focus(timeout=3000)
        except Exception:
            pass

        page.wait_for_event("close", timeout=0)


def open_client(client):
    name = client["name"]

    with active_lock:
        if name in active_clients:
            status_var.set(f"{name} is already opening.")
            return

        active_clients.add(name)

    status_var.set(f"Opening: {name}")

    def work():
        try:
            browse(
                client.get("username", "").strip(),
                client.get("pass", ""),
                client.get("url", "").strip()
            )

        except Exception as e:
            message = f"{name}: {e}"

            root.after(
                0,
                lambda msg=message: messagebox.showerror(
                    APP, msg
                )
            )

        finally:
            with active_lock:
                active_clients.discard(name)

            root.after(
                0,
                lambda: status_var.set("Ready")
            )

    threading.Thread(
        target=work,
        daemon=True
    ).start()


# --------------------------------------------------
# Search and List
# --------------------------------------------------

def show_names(*_):
    query = search_var.get().strip().lower()

    shown.clear()

    shown.extend(
        c for c in clients
        if query in c["name"].lower()
    )

    names.delete(0, tk.END)

    for index, client in enumerate(shown, start=1):
        names.insert(
            tk.END,
            f"{index:02d}   {client['name']}"
        )

    count_var.set(
        f"Showing {len(shown)} of {len(clients)} clients"
    )


def get_selected_client():
    selection = names.curselection()

    if not selection:
        return None

    index = selection[0]

    if index < len(shown):
        return shown[index]

    return None


def on_open():
    client = get_selected_client()

    if client:
        open_client(client)
    else:
        messagebox.showinfo(
            APP,
            "Please select a client first."
        )


def on_enter(_):
    on_open()
    return "break"


def on_select(_):
    client = get_selected_client()

    if client:
        status_var.set(f"Selected: {client['name']}")


def clear_search():
    search_var.set("")
    search_entry.focus_set()


# --------------------------------------------------
# Main Window
# --------------------------------------------------

root = tk.Tk()

root.title(APP)
root.geometry("600x720")
root.minsize(500, 570)
root.configure(bg=BG)

root.option_add("*Font", ("Segoe UI", 10))

style = ttk.Style()
style.theme_use("clam")

style.configure(
    "Primary.TButton",
    background=ACCENT,
    foreground=WHITE,
    font=("Segoe UI", 10, "bold"),
    padding=(16, 10),
    borderwidth=0
)

style.map(
    "Primary.TButton",
    background=[("active", "#1D62AD")]
)

style.configure(
    "Secondary.TButton",
    background="#E7EDF5",
    foreground=PRIMARY,
    font=("Segoe UI", 10, "bold"),
    padding=(14, 10),
    borderwidth=0
)

style.map(
    "Secondary.TButton",
    background=[("active", "#D7E2EF")]
)


# --------------------------------------------------
# Header
# --------------------------------------------------

# --------------------------------------------------
# Header
# --------------------------------------------------

LOGO_URL = "https://eservice.incometax.gov.eg/ETax/images/logo.png"
LOGO_FILE = BASE / "logo.png"

header = tk.Frame(root, bg=PRIMARY, height=115)
header.pack(fill="x")
header.pack_propagate(False)

# Header layout
header_content = tk.Frame(header, bg=PRIMARY)
header_content.pack(fill="both", expand=True, padx=25)

# Logo
logo_label = tk.Label(
    header_content,
    bg=PRIMARY
)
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
    font=("Segoe UI", 19, "bold")
).pack(anchor="center", pady=(30, 3))

tk.Label(
    title_frame,
    text="إدارة بيانات العملاء وتسجيل الدخول بسهولة",
    bg=PRIMARY,
    fg="#B9CCE4",
    font=("Segoe UI", 12)
).pack()

# Load logo
load_logo()


# --------------------------------------------------
# Content
# --------------------------------------------------

content = tk.Frame(root, bg=BG)
content.pack(fill="both", expand=True, padx=25, pady=20)


# Excel Import Section

tk.Label(
    content,
    text="Excel File Management",
    bg=BG,
    fg=TEXT,
    font=("Segoe UI", 12, "bold")
).pack(anchor="w", pady=(0, 8))

file_frame = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

file_frame.pack(fill="x", pady=(0, 8))

file_var = tk.StringVar(value="No Excel file imported")

tk.Label(
    file_frame,
    textvariable=file_var,
    bg=WHITE,
    fg=MUTED,
    font=("Segoe UI", 9),
    anchor="w"
).pack(fill="x", padx=12, pady=10)

excel_actions = tk.Frame(content, bg=BG)
excel_actions.pack(fill="x", pady=(0, 18))

ttk.Button(
    excel_actions,
    text="📂  Import Excel",
    style="Primary.TButton",
    command=import_excel
).pack(side="left", expand=True, fill="x", padx=(0, 5))

ttk.Button(
    excel_actions,
    text="↻  Reload Excel",
    style="Secondary.TButton",
    command=reload_excel
).pack(side="left", expand=True, fill="x", padx=(5, 0))


# Search Section

tk.Label(
    content,
    text="Search Clients",
    bg=BG,
    fg=TEXT,
    font=("Segoe UI", 12, "bold")
).pack(anchor="w", pady=(0, 8))

search_frame = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

search_frame.pack(fill="x", pady=(0, 18))

search_var = tk.StringVar()

search_entry = tk.Entry(
    search_frame,
    textvariable=search_var,
    font=("Segoe UI", 12),
    bg=WHITE,
    fg=TEXT,
    relief="flat",
    insertbackground=ACCENT
)

search_entry.pack(
    side="left",
    fill="x",
    expand=True,
    padx=12,
    pady=12
)

tk.Button(
    search_frame,
    text="✕",
    command=clear_search,
    bg=WHITE,
    fg=MUTED,
    relief="flat",
    font=("Segoe UI", 12),
    cursor="hand2"
).pack(side="right", padx=8)


# Client Directory

list_header = tk.Frame(content, bg=BG)
list_header.pack(fill="x", pady=(0, 8))

tk.Label(
    list_header,
    text="Client Directory",
    bg=BG,
    fg=TEXT,
    font=("Segoe UI", 12, "bold")
).pack(side="left")

count_var = tk.StringVar(value="Showing 0 of 0 clients")

tk.Label(
    list_header,
    textvariable=count_var,
    bg=BG,
    fg=MUTED,
    font=("Segoe UI", 9)
).pack(side="right")


# Client List

list_container = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

list_container.pack(fill="both", expand=True)

scrollbar = ttk.Scrollbar(
    list_container,
    orient="vertical"
)

scrollbar.pack(side="right", fill="y")

names = tk.Listbox(
    list_container,
    font=("Segoe UI", 11),
    bg=WHITE,
    fg=TEXT,
    selectbackground=ACCENT,
    selectforeground=WHITE,
    activestyle="none",
    relief="flat",
    borderwidth=0,
    highlightthickness=0,
    yscrollcommand=scrollbar.set
)

names.pack(
    side="left",
    fill="both",
    expand=True,
    padx=8,
    pady=8
)

scrollbar.config(command=names.yview)


# Open Button

ttk.Button(
    content,
    text="Open Selected Client",
    style="Primary.TButton",
    command=on_open,
    padding=(12, 10),
    cursor="hand2",
).pack(fill="x", pady=(15, 5))

# --------------------------------------------------
# Footer
# --------------------------------------------------

footer = tk.Frame(
    root,
    bg="#E8EDF4",
    height=40
)

footer.pack(fill="x", side="bottom")
footer.pack_propagate(False)

status_var = tk.StringVar(value="Ready")

# Application Status
tk.Label(
    footer,
    textvariable=status_var,
    bg="#E8EDF4",
    fg=MUTED,
    font=("Segoe UI", 9),
    anchor="w"
).pack(side="left", fill="y", padx=15)

# Copyright
tk.Label(
    footer,
    text="© 2026 Mohamed Ahmed",
    bg="#E8EDF4",
    fg=MUTED,
    font=("Segoe UI", 9),
    anchor="e"
).pack(side="right", fill="y", padx=15)


# --------------------------------------------------
# Events
# --------------------------------------------------

search_var.trace_add("write", show_names)

names.bind("<Double-Button-1>", lambda _: on_open())
names.bind("<Return>", on_enter)
names.bind("<<ListboxSelect>>", on_select)

search_entry.focus_set()

root.mainloop()
