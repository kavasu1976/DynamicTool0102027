"""One passcode for every Delete option (Half Margin Verification, PBNR)."""
import hmac

# Plain-text passcode, kept here on purpose so the owner can change it in one place.
DELETE_PASSCODE = "29022004"


def verify_delete_passcode(value) -> bool:
    return hmac.compare_digest(str(value or "").strip().encode("utf-8"),
                               DELETE_PASSCODE.encode("utf-8"))


def ask_delete_passcode(parent, action="delete this data") -> bool:
    """Ask for the delete passcode. True only when it is correct; nothing is deleted
    unless the caller gets True."""
    from tkinter import messagebox, simpledialog      # imported here so tests run headless
    value = simpledialog.askstring(
        "Password required", f"Enter the passcode to {action}:", show="*", parent=parent)
    if value is None:
        return False
    if not verify_delete_passcode(value):
        messagebox.showerror("Incorrect passcode",
                             "The passcode is incorrect. No data was deleted.", parent=parent)
        return False
    return True
