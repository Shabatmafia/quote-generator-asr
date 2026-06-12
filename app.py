"""Quote Generator — one-click desktop app for non-technical staff.

What the user experiences:
  - The app opens and (when possible) automatically finds the newest
    JotForm export in Downloads/Desktop — no file dialog needed.
  - A clean list of customer names. Nothing technical anywhere.
  - Click a name -> one big "Generate Quote" button.
  - "Quote Created Successfully" -> "Open File" button.
  - Quotes always land in the Desktop "Quotes" folder.

Engineering notes:
  - Only tkinter is imported at startup so the window appears in well
    under 2 seconds even as a PyInstaller onefile exe; pandas/python-pptx
    load in background threads.
  - Every action is guarded by a busy flag, every worker catches all
    exceptions, and report_callback_exception is overridden — no raw
    Python error can ever reach the screen. Details are logged to
    Desktop/Quotes/error_log.txt for the administrator.
"""

from __future__ import annotations

import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

APP_TITLE = "Quote Generator"

# Friendly, high-contrast palette (easy to read for older users)
ACCENT = "#1f6feb"
ACCENT_DARK = "#175bc4"
GREEN = "#1a7f37"
GREEN_DARK = "#14632b"
RED = "#c0392b"
GREY = "#666666"
BG = "#f5f6f8"


class QuoteApp(tk.Tk):
    """Main window. Screens: 'home' (only if auto-detect fails) and 'list'."""

    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("520x640")
        self.minsize(440, 520)
        self.configure(bg=BG)

        self.rows: list = []                 # loaded submissions
        self.generated_indices: set = set()  # rows generated this session
        self.last_output_path = None         # most recent quote file
        self.source_name = ""                # friendly name of loaded file
        self._busy = False

        self._build_home_screen()
        self._build_list_screen()
        self._show_home(searching=True)

        # Try to find and load the newest JotForm export automatically so
        # the user can skip file selection entirely.
        threading.Thread(target=self._autodetect_worker, daemon=True).start()

    # ------------------------------------------------------------------
    # Safety net: never show a raw Python traceback
    # ------------------------------------------------------------------
    def report_callback_exception(self, exc_type, exc, tb) -> None:  # noqa: N802
        self._log(exc)
        messagebox.showinfo(
            APP_TITLE,
            "Something didn't work just now.\n\nPlease try again.",
        )

    @staticmethod
    def _log(exc) -> None:
        """Technical details go to Desktop/Quotes/error_log.txt, never the UI."""
        try:
            import proposal_generator as gen
            gen._log_error(exc)
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Screen 1: home — big button (shown only if auto-detect fails)
    # ------------------------------------------------------------------
    def _build_home_screen(self) -> None:
        self.home = tk.Frame(self, bg=BG)
        inner = tk.Frame(self.home, bg=BG)
        inner.place(relx=0.5, rely=0.42, anchor="center")

        tk.Label(inner, text="Quote Generator", bg=BG,
                 font=("Segoe UI", 24, "bold")).pack(pady=(0, 30))

        self.btn_load_big = tk.Button(
            inner, text="Open Quote List", command=self.browse_excel,
            font=("Segoe UI", 17, "bold"), bg=ACCENT, fg="white",
            activebackground=ACCENT_DARK, activeforeground="white",
            relief="flat", padx=48, pady=20, cursor="hand2",
        )
        self.btn_load_big.pack()

        self.home_status = tk.Label(inner, text="", bg=BG,
                                    font=("Segoe UI", 12), fg=GREY)
        self.home_status.pack(pady=(24, 0))

    # ------------------------------------------------------------------
    # Screen 2: customer names + one big Generate button
    # ------------------------------------------------------------------
    def _build_list_screen(self) -> None:
        self.listscreen = tk.Frame(self, bg=BG)

        tk.Label(self.listscreen, text="Click a customer,\nthen press Generate Quote",
                 bg=BG, font=("Segoe UI", 15, "bold"), justify="center",
                 ).pack(pady=(18, 10))

        # Plain list of names — no table, no columns, no headers
        list_holder = tk.Frame(self.listscreen, bg=BG)
        list_holder.pack(fill="both", expand=True, padx=24)

        self.listbox = tk.Listbox(
            list_holder, font=("Segoe UI", 14), activestyle="none",
            selectbackground=ACCENT, selectforeground="white",
            highlightthickness=1, highlightcolor="#cccccc", relief="flat",
            bg="white",
        )
        sb = tk.Scrollbar(list_holder, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=sb.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", self._on_select)

        # The one action button
        self.btn_generate = tk.Button(
            self.listscreen, text="Generate Quote", command=self.generate_selected,
            font=("Segoe UI", 16, "bold"), bg="#a9c4f5", fg="white",
            activebackground=ACCENT_DARK, activeforeground="white",
            relief="flat", padx=40, pady=14, cursor="hand2",
        )
        self.btn_generate.pack(pady=(14, 4))

        # Result area (hidden until a quote is created)
        self.result_frame = tk.Frame(self.listscreen, bg=BG)
        self.result_label = tk.Label(self.result_frame, text="", bg=BG,
                                     font=("Segoe UI", 13, "bold"))
        self.result_label.pack(pady=(4, 8))
        self.btn_open_file = tk.Button(
            self.result_frame, text="Open File", command=self.open_last_file,
            font=("Segoe UI", 13, "bold"), bg=GREEN, fg="white",
            activebackground=GREEN_DARK, activeforeground="white",
            relief="flat", padx=30, pady=10, cursor="hand2",
        )
        self.btn_open_file.pack()

        # Tiny, unobtrusive escape hatch at the very bottom
        footer = tk.Frame(self.listscreen, bg=BG)
        footer.pack(side="bottom", fill="x", pady=(2, 8))
        self.source_label = tk.Label(footer, text="", bg=BG,
                                     font=("Segoe UI", 9), fg=GREY)
        self.source_label.pack()
        change = tk.Label(footer, text="use a different file", bg=BG,
                          font=("Segoe UI", 9, "underline"), fg=GREY,
                          cursor="hand2")
        change.pack()
        change.bind("<Button-1>", lambda _e: self.browse_excel())

    # ------------------------------------------------------------------
    # Screen switching
    # ------------------------------------------------------------------
    def _show_home(self, searching: bool = False) -> None:
        self.listscreen.pack_forget()
        self.home.pack(fill="both", expand=True)
        self.home_status.configure(
            text="Looking for your newest quote list…" if searching else ""
        )

    def _show_list(self) -> None:
        self.home.pack_forget()
        self.listscreen.pack(fill="both", expand=True)

    def _show_result(self, message: str, ok: bool) -> None:
        self.result_label.configure(text=message, fg=GREEN if ok else RED)
        if ok:
            self.btn_open_file.pack()
        else:
            self.btn_open_file.pack_forget()
        self.result_frame.pack(pady=(0, 6))

    def _hide_result(self) -> None:
        self.result_frame.pack_forget()

    def _set_generate_enabled(self, enabled: bool) -> None:
        """The button is always clickable-looking only when it will work."""
        if enabled:
            self.btn_generate.configure(bg=ACCENT, state="normal")
        else:
            # Light blue + disabled: clearly inactive, can't be misused
            self.btn_generate.configure(bg="#a9c4f5", state="disabled")

    # ------------------------------------------------------------------
    # Auto-detection of the newest JotForm export
    # ------------------------------------------------------------------
    def _autodetect_worker(self) -> None:
        try:
            import data_loader
            for candidate in data_loader.find_export_candidates():
                try:
                    rows = data_loader.load_submissions(candidate)
                except Exception:
                    continue  # not a valid export — quietly try the next one
                self.after(0, self._on_load_done, rows, candidate.name)
                return
        except Exception as exc:
            self._log(exc)
        # Nothing found: show the big button and let the user pick a file
        self.after(0, self._show_home, False)

    # ------------------------------------------------------------------
    # Manual file selection (escape hatch / fallback)
    # ------------------------------------------------------------------
    def browse_excel(self) -> None:
        if self._busy:
            return
        path = filedialog.askopenfilename(
            title="Choose the quote list (Excel file from JotForm)",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")],
        )
        if not path:
            return
        self._busy = True
        self.home_status.configure(text="Loading…")
        threading.Thread(target=self._load_worker, args=(path,), daemon=True).start()

    def _load_worker(self, path: str) -> None:
        try:
            import data_loader
            rows = data_loader.load_submissions(path)
        except Exception as exc:
            friendly = (
                str(exc)
                if exc.__class__.__name__ == "ExcelLoadError"
                else "Wrong file selected — please export from JotForm again."
            )
            self._log(exc)
            self.after(0, self._on_load_failed, friendly)
            return
        import os.path
        self.after(0, self._on_load_done, rows, os.path.basename(path))

    def _on_load_failed(self, friendly_message: str) -> None:
        self._busy = False
        self.home_status.configure(text="")
        messagebox.showinfo(APP_TITLE, friendly_message)

    def _on_load_done(self, rows: list, source_name: str) -> None:
        """Fill the list with customer names only."""
        import data_loader
        self._busy = False
        self.rows = rows
        self.source_name = source_name
        self.generated_indices.clear()
        self.last_output_path = None
        self._hide_result()

        self.listbox.delete(0, "end")
        for i, row in enumerate(rows):
            name = data_loader.display_value(row.get("Client Name")) or f"Customer {i + 1}"
            company = data_loader.get_optional(row, "Company Name") or ""
            label = f"  {name}" + (f"   ({company})" if company else "")
            self.listbox.insert("end", label)

        self.source_label.configure(text=source_name)
        self._set_generate_enabled(False)
        self._show_list()

    # ------------------------------------------------------------------
    # Selection
    # ------------------------------------------------------------------
    def _selected_index(self):
        sel = self.listbox.curselection()
        return sel[0] if sel else None

    def _on_select(self, _event=None) -> None:
        self._hide_result()
        self._set_generate_enabled(not self._busy and self._selected_index() is not None)

    # ------------------------------------------------------------------
    # Quote generation
    # ------------------------------------------------------------------
    def generate_selected(self) -> None:
        idx = self._selected_index()
        if idx is None or self._busy:
            return
        row = self.rows[idx]

        import data_loader
        import proposal_generator as gen

        # Rows missing essential data are explained, never crash
        if data_loader.missing_required_fields(row):
            messagebox.showinfo(
                APP_TITLE,
                "This customer's information is incomplete, so a quote "
                "can't be created for them.",
            )
            return

        # Duplicate check — simple yes/no in plain language
        name = data_loader.display_value(row.get("Client Name"))
        try:
            existing = gen.existing_quotes_for_row(row, gen.default_output_dir())
        except Exception:
            existing = []
        if idx in self.generated_indices or existing:
            if not messagebox.askyesno(
                APP_TITLE,
                f"A quote for {name} was already created.\n\nMake another one?",
            ):
                return

        self._busy = True
        self._hide_result()
        self.btn_generate.configure(text="Creating…")
        self._set_generate_enabled(False)
        threading.Thread(target=self._generate_worker, args=(idx, row), daemon=True).start()

    def _generate_worker(self, idx: int, row) -> None:
        try:
            import proposal_generator as gen
            output_path = gen.generate_quote(row)
        except Exception as exc:
            friendly = (
                str(exc)
                if exc.__class__.__name__ == "QuoteGenerationError"
                else "The quote could not be created. Please try again."
            )
            self._log(exc)
            self.after(0, self._on_generate_done, idx, None, friendly)
            return
        self.after(0, self._on_generate_done, idx, output_path, None)

    def _on_generate_done(self, idx: int, output_path, error) -> None:
        self._busy = False
        self.btn_generate.configure(text="Generate Quote")
        self._set_generate_enabled(self._selected_index() is not None)

        if error:
            self._show_result("Quote could not be created", ok=False)
            messagebox.showinfo(APP_TITLE, error)
            return

        self.generated_indices.add(idx)
        self.last_output_path = output_path
        self._show_result("✓  Quote Created Successfully", ok=True)

    # ------------------------------------------------------------------
    # Opening the result
    # ------------------------------------------------------------------
    def open_last_file(self) -> None:
        if not self.last_output_path:
            return
        try:
            if sys.platform == "win32":
                os.startfile(self.last_output_path)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                import subprocess
                subprocess.Popen(["open", str(self.last_output_path)])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", str(self.last_output_path)])
        except Exception as exc:
            self._log(exc)
            messagebox.showinfo(
                APP_TITLE,
                "The file couldn't open automatically.\n\n"
                "You can find it in the 'Quotes' folder on your Desktop.",
            )


def main() -> None:
    app = QuoteApp()
    app.mainloop()


if __name__ == "__main__":
    main()
