"""Entry point: python main.py   (or the built Dynamic-tool.exe)"""
import traceback

from app import paths


def main():
    try:
        from app.launcher import run      # main menu -> the tools
        run()
    except Exception:
        log = paths.data_dir() / "error.log"
        log.write_text(traceback.format_exc(), encoding="utf-8")
        try:
            from tkinter import messagebox
            messagebox.showerror("KAVASU Dynamic Tool",
                                 f"The application hit an error.\nDetails saved in:\n{log}")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
