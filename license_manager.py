
"""Online license activation for Egyptian Tax Portal."""

import json
import os
import threading
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, simpledialog

import certifi

# Configure SSL before importing the licensing SDK.
os.environ["SSL_CERT_FILE"] = certifi.where()

from licensing.methods import Key, Helpers
from license_config import PRODUCT_ID, ACCESS_TOKEN, PUBLIC_KEY


APP_NAME = "بوابة الضرائب المصرية"
CHECK_INTERVAL_MS = 24 * 60 * 60 * 1000  # 24 hours

import sys

if sys.platform == "win32":
    app_data_dir = Path(os.environ.get("LOCALAPPDATA", Path.home()))
elif sys.platform == "darwin":
    app_data_dir = Path.home() / "Library" / "Application Support"
else:
    app_data_dir = Path.home() / ".config"

APP_DATA = app_data_dir / "EgyptianTaxPortal"
LICENSE_STATE = APP_DATA / "license.json"


def _machine_code():
    code = Helpers.GetMachineCode(v=2)

    if not code:
        raise RuntimeError("تعذر قراءة معرّف الجهاز.")

    return code


def verify_license(license_key):
    """Activate and verify the license online."""

    if not license_key or not license_key.strip():
        return False, "من فضلك أدخل كود التفعيل.", None

    try:
        result = Key.activate(
            token=ACCESS_TOKEN,
            rsa_pub_key=PUBLIC_KEY,
            product_id=PRODUCT_ID,
            key=license_key.strip(),
            machine_code=_machine_code(),
        )

        license_obj, message = result

        if license_obj is None:
            return False, message or "تعذر تفعيل الترخيص.", None

        # Check whether the license is blocked.
        if getattr(license_obj, "block", False):
            return False, "هذا الترخيص موقوف. تواصل مع الدعم.", None

        # Check device activation.
        if not Helpers.IsOnRightMachine(license_obj, v=2):
            return False, "هذا الترخيص غير مرتبط بهذا الجهاز.", None

        # Correct Python SDK expiration check.
        if not Helpers.HasNotExpired(license_obj):
            return False, "انتهت صلاحية الاشتراك. يرجى التجديد.", None

        expiry = getattr(license_obj, "expires", None)

        return (
            True,
            "تم التحقق من الترخيص بنجاح.",
            str(expiry) if expiry else "غير محدد",
        )

    except Exception as exc:
        return (
            False,
            f"تعذر الاتصال بخادم التراخيص أو التحقق من المفتاح:\n{exc}",
            None,
        )


def _load_saved_key():
    try:
        data = json.loads(
            LICENSE_STATE.read_text(encoding="utf-8")
        )
        return data.get("license_key", "").strip()

    except (OSError, ValueError, AttributeError):
        return ""


def _save_key(license_key):
    APP_DATA.mkdir(parents=True, exist_ok=True)

    LICENSE_STATE.write_text(
        json.dumps(
            {"license_key": license_key.strip()},
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )


def ensure_license(root):
    """Require successful online verification before opening the app."""

    saved_key = _load_saved_key()

    if saved_key:
        ok, message, expiry = verify_license(saved_key)

        if ok:
            return True

        messagebox.showwarning(
            APP_NAME,
            message,
            parent=root,
        )

    while True:
        key = simpledialog.askstring(
            "تفعيل البرنامج",
            "أدخل كود التفعيل (License Key):",
            parent=root,
            show="*",
        )

        if key is None:
            return False

        key = key.strip()

        ok, message, expiry = verify_license(key)

        if ok:
            try:
                _save_key(key)

            except OSError as exc:
                messagebox.showerror(
                    APP_NAME,
                    f"تم التفعيل، لكن تعذر حفظ بيانات الترخيص محليًا:\n{exc}",
                    parent=root,
                )

            messagebox.showinfo(
                APP_NAME,
                f"تم تفعيل البرنامج بنجاح.\nتاريخ الانتهاء: {expiry}",
                parent=root,
            )

            return True

        messagebox.showerror(
            "فشل التفعيل",
            message,
            parent=root,
        )


def schedule_periodic_license_check(root):
    """Revalidate online every 24 hours."""

    def run_check():
        key = _load_saved_key()
        ok, message, _expiry = verify_license(key)

        if ok:
            root.after(CHECK_INTERVAL_MS, worker)

        else:
            def stop_app():
                messagebox.showerror(
                    "تعذر التحقق من الترخيص",
                    f"تم إيقاف البرنامج لحماية الترخيص.\n\n{message}",
                    parent=root,
                )
                root.destroy()

            root.after(0, stop_app)

    def worker():
        threading.Thread(
            target=run_check,
            daemon=True,
        ).start()

    root.after(CHECK_INTERVAL_MS, worker)
