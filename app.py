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
                result.append(item)

        return result

    finally:
        book.close()


def import_excel():
    global selected_file

    file_path = filedialog.askopenfilename(
        title="اختر ملف العملاء",
        filetypes=[
            ("ملفات Excel", "*.xlsx *.xlsm"),
            ("كل الملفات", "*.*")
        ]
    )

    if not file_path:
        return

    try:
        new_clients = load_clients(file_path)

        if not new_clients:
            messagebox.showwarning(APP, "لا يوجد عملاء في الملف المختار.")
            return

        selected_file = Path(file_path)

        clients.clear()
        clients.extend(new_clients)

        file_var.set(f"الملف: {selected_file.name}")

        show_names()

        status_var.set("تم استيراد الملف بنجاح")

    except Exception as e:
        messagebox.showerror(APP, f"تعذر استيراد الملف:\n\n{e}")


def reload_excel():
    if selected_file is None:
        messagebox.showinfo(APP, "من فضلك استورد ملف Excel أولاً.")
        return

    try:
        new_clients = load_clients(selected_file)

        clients.clear()
        clients.extend(new_clients)

        show_names()

        status_var.set("تم تحديث البيانات بنجاح")

    except Exception as e:
        messagebox.showerror(APP, f"تعذر تحديث البيانات:\n\n{e}")


# --------------------------------------------------
# Playwright
# --------------------------------------------------

def browse(user, password, url):
    cfg = load_config()

    with sync_playwright() as p:
        browser = p.chromium.launch(channel="msedge", headless=False)

        page = browser.new_page(no_viewport=True)

        page.goto(url or cfg["url"])

        def field(key):
            return page.locator(cfg[key] + " >> visible=true").first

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
            status_var.set(f"{name}: مفتوح بالفعل")
            return

        active_clients.add(name)

    status_var.set(f"جارٍ فتح: {name}")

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
                lambda msg=message: messagebox.showerror(APP, msg)
            )

        finally:
            with active_lock:
                active_clients.discard(name)

            root.after(0, lambda: status_var.set("جاهز"))

    threading.Thread(target=work, daemon=True).start()


# --------------------------------------------------
# Search and List
# --------------------------------------------------

def show_names(*_):
    query = search_var.get().strip().lower()

    shown.clear()

    shown.extend(c for c in clients if query in c["name"].lower())

    for widget in names_inner.winfo_children():
        widget.destroy()

    global selected_index
    selected_index = None

    for index, client in enumerate(shown):
        row = tk.Frame(names_inner, bg=WHITE)
        row.pack(fill="x", pady=7, padx=8)

        label = tk.Label(
            row,
            text=client["name"],
            bg=WHITE,
            fg=TEXT,
            font=("Tahoma", 12),
            anchor="e",
            justify="right",
            padx=12,
            pady=10,
            cursor="hand2"
        )
        label.pack(fill="x")

        def select_row(_event=None, row_index=index):
            select_name(row_index)

        row.bind("<Button-1>", select_row)
        label.bind("<Button-1>", select_row)
        label.bind("<Double-Button-1>", lambda _event: on_open())

    names_canvas.configure(scrollregion=names_canvas.bbox("all"))
    names_canvas.yview_moveto(0)

    count_var.set(f"عرض {len(shown)} من {len(clients)} عميل")


def get_selected_client():
    if selected_index is None:
        return None

    if selected_index < len(shown):
        return shown[selected_index]

    return None


def select_name(index):
    global selected_index
    selected_index = index

    for row_index, row in enumerate(names_inner.winfo_children()):
        bg = ACCENT if row_index == index else WHITE
        fg = WHITE if row_index == index else TEXT
        row.configure(bg=bg)

        label = row.winfo_children()[0]
        label.configure(bg=bg, fg=fg)

    client = get_selected_client()
    if client:
        status_var.set(f"العميل المختار: {client['name']}")


def on_open():
    client = get_selected_client()

    if client:
        open_client(client)
    else:
        messagebox.showinfo(APP, "من فضلك اختر عميلاً أولاً.")


def on_enter(_):
    on_open()
    return "break"


def on_select(_):
    client = get_selected_client()

    if client:
        status_var.set(f"العميل المختار: {client['name']}")


def clear_search():
    search_var.set("")
    search_entry.focus_set()


# --------------------------------------------------
# Main Window
# --------------------------------------------------

root = tk.Tk()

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
    padding=(16, 10),
    borderwidth=0
)

style.map("Primary.TButton", background=[("active", "#1D62AD")])

style.configure(
    "Secondary.TButton",
    background="#E7EDF5",
    foreground=PRIMARY,
    font=("Tahoma", 10, "bold"),
    padding=(14, 10),
    borderwidth=0
)

style.map("Secondary.TButton", background=[("active", "#D7E2EF")])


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
    font=("Tahoma", 19, "bold")
).pack(anchor="center", pady=(30, 3))

tk.Label(
    title_frame,
    text="إدارة بيانات العملاء وتسجيل الدخول بسهولة",
    bg=PRIMARY,
    fg="#B9CCE4",
    font=("Tahoma", 12)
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
    text="ملف بيانات العملاء",
    bg=BG,
    fg=TEXT,
    font=("Tahoma", 12, "bold")
).pack(anchor="e", pady=(0, 8))

file_frame = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

file_frame.pack(fill="x", pady=(0, 8))

file_var = tk.StringVar(value="لم يتم استيراد أي ملف")

tk.Label(
    file_frame,
    textvariable=file_var,
    bg=WHITE,
    fg=MUTED,
    font=("Tahoma", 9),
    anchor="e"
).pack(fill="x", padx=12, pady=10)

excel_actions = tk.Frame(content, bg=BG)
excel_actions.pack(fill="x", pady=(0, 18))

ttk.Button(
    excel_actions,
    text="📂  استيراد ملف Excel",
    style="Primary.TButton",
    command=import_excel
).pack(side="right", expand=True, fill="x", padx=(5, 0))

ttk.Button(
    excel_actions,
    text="↻  تحديث البيانات",
    style="Secondary.TButton",
    command=reload_excel
).pack(side="right", expand=True, fill="x", padx=(0, 5))


# Search Section

tk.Label(
    content,
    text="البحث عن عميل",
    bg=BG,
    fg=TEXT,
    font=("Tahoma", 10, "bold")
).pack(anchor="e", pady=(0, 8))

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
    font=("Tahoma", 12),
    bg=WHITE,
    fg=TEXT,
    relief="flat",
    justify="right",
    insertbackground=ACCENT
)

search_entry.pack(side="right", fill="x", expand=True, padx=12, pady=12)

tk.Button(
    search_frame,
    text="✕",
    command=clear_search,
    bg=WHITE,
    fg=MUTED,
    relief="flat",
    font=("Tahoma", 12),
    cursor="hand2"
).pack(side="left", padx=8)


# Client Directory

list_header = tk.Frame(content, bg=BG)
list_header.pack(fill="x", pady=(0, 8))

tk.Label(
    list_header,
    text="قائمة العملاء",
    bg=BG,
    fg=TEXT,
    font=("Tahoma", 10, "bold")
).pack(side="right")

count_var = tk.StringVar(value="عرض 0 من 0 عميل")

tk.Label(
    list_header,
    textvariable=count_var,
    bg=BG,
    fg=MUTED,
    font=("Tahoma", 9)
).pack(side="left")

# Open Button

ttk.Button(
    content,
    text="فتح حساب العميل",
    style="Primary.TButton",
    command=on_open,
    padding=(12, 10),
    cursor="hand2",
).pack(side="bottom", fill="x", pady=(15, 5))


# Client List

list_container = tk.Frame(
    content,
    bg=WHITE,
    highlightbackground=BORDER,
    highlightthickness=1
)

list_container.pack(fill="both", expand=True)

scrollbar = ttk.Scrollbar(list_container, orient="vertical")
scrollbar.pack(side="right", fill="y")

names_canvas = tk.Canvas(
    list_container,
    bg=WHITE,
    relief="flat",
    borderwidth=0,
    highlightthickness=0,
    yscrollcommand=scrollbar.set
)

names_inner = tk.Frame(names_canvas, bg=WHITE)
names_canvas_window = names_canvas.create_window(
    (0, 0),
    window=names_inner,
    anchor="nw"
)

names_canvas.pack(side="left", fill="both", expand=True, padx=8, pady=8)

names_inner.bind(
    "<Configure>",
    lambda _event: names_canvas.configure(scrollregion=names_canvas.bbox("all"))
)

names_canvas.bind(
    "<Configure>",
    lambda event: names_canvas.itemconfigure(names_canvas_window, width=event.width)
)

scrollbar.config(command=names_canvas.yview)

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

search_var.trace_add("write", show_names)

names_canvas.bind("<Double-Button-1>", lambda _: on_open())
root.bind("<Return>", on_enter)

search_entry.focus_set()

root.mainloop()
