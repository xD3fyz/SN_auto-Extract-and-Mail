"""Tkinter desktop interface for SN AutoMail."""

from __future__ import annotations

import contextlib
import io
import os
import queue
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from tkinter import BooleanVar, IntVar, StringVar, Tk, filedialog, messagebox, ttk

from .cli import main as cli_main


@dataclass
class RunResult:
    exit_code: int
    output: str


class QueueWriter(io.TextIOBase):
    def __init__(self, messages: "queue.Queue[str]") -> None:
        super().__init__()
        self.messages = messages

    def writable(self) -> bool:
        return True

    def write(self, text: str) -> int:
        if text:
            self.messages.put(text)
        return len(text)

    def flush(self) -> None:  # pragma: no cover - no buffered state
        return None


class AutoMailApp(ttk.Frame):
    def __init__(self, master: Tk) -> None:
        super().__init__(master, padding=12)
        self.master = master
        self.messages: "queue.Queue[str | RunResult]" = queue.Queue()
        self.worker: threading.Thread | None = None

        self.input_path = StringVar(value="")
        self.output_path = StringVar(value="")
        self.template_path = StringVar(value="")
        self.contacts_csv_path = StringVar(value="")
        self.csv_log_path = StringVar(value="")
        self.limit = IntVar(value=0)
        self.delay = StringVar(value="1.2")
        self.max_pages = IntVar(value=4)
        self.dry_run = BooleanVar(value=True)
        self.send_mail = BooleanVar(value=False)
        self.subject = StringVar(value="Business inquiry")
        self.smtp_host = StringVar(value=os.getenv("SMTP_HOST", ""))
        self.smtp_port = IntVar(value=int(os.getenv("SMTP_PORT", "587")))
        self.smtp_user = StringVar(value=os.getenv("SMTP_USER", ""))
        self.smtp_pass = StringVar(value=os.getenv("SMTP_PASS", ""))
        self.smtp_ssl = BooleanVar(value=os.getenv("SMTP_SSL", "0") == "1")
        self.smtp_starttls = BooleanVar(value=os.getenv("SMTP_STARTTLS", "1") == "1")
        self.sender = StringVar(value=os.getenv("MAIL_FROM", ""))
        self.reply_to = StringVar(value=os.getenv("MAIL_REPLY_TO", ""))
        self.sender_name = StringVar(value=os.getenv("MAIL_SENDER_NAME", ""))

        self._build_ui()
        self._poll_messages()

    def _build_ui(self) -> None:
        self.master.title("SN AutoMail")
        self.master.minsize(920, 700)
        self.grid(row=0, column=0, sticky="nsew")
        self.master.columnconfigure(0, weight=1)
        self.master.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(4, weight=1)

        files = ttk.LabelFrame(self, text="Files", padding=10)
        files.grid(row=0, column=0, sticky="ew")
        files.columnconfigure(1, weight=1)
        self._path_row(files, 0, "Input workbook", self.input_path, self._browse_input)
        self._path_row(files, 1, "Output workbook", self.output_path, self._browse_output)
        self._path_row(files, 2, "Template", self.template_path, self._browse_template)
        self._path_row(files, 3, "Contacts CSV", self.contacts_csv_path, self._browse_contacts_csv)
        self._path_row(files, 4, "Run log CSV", self.csv_log_path, self._browse_log_csv)

        options = ttk.LabelFrame(self, text="Run options", padding=10)
        options.grid(row=1, column=0, sticky="ew", pady=(10, 0))
        for col in range(8):
            options.columnconfigure(col, weight=1 if col in (1, 3, 5, 7) else 0)
        ttk.Label(options, text="Limit").grid(row=0, column=0, sticky="w")
        ttk.Spinbox(options, from_=0, to=100000, textvariable=self.limit, width=10).grid(row=0, column=1, sticky="w", padx=(6, 16))
        ttk.Label(options, text="Delay").grid(row=0, column=2, sticky="w")
        ttk.Entry(options, textvariable=self.delay, width=10).grid(row=0, column=3, sticky="w", padx=(6, 16))
        ttk.Label(options, text="Max pages").grid(row=0, column=4, sticky="w")
        ttk.Spinbox(options, from_=1, to=20, textvariable=self.max_pages, width=10).grid(row=0, column=5, sticky="w", padx=(6, 16))
        ttk.Checkbutton(options, text="Dry run", variable=self.dry_run).grid(row=0, column=6, sticky="w", padx=(0, 16))
        ttk.Checkbutton(options, text="Send mail", variable=self.send_mail).grid(row=0, column=7, sticky="w")
        ttk.Label(options, text="Subject").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(options, textvariable=self.subject).grid(row=1, column=1, columnspan=7, sticky="ew", padx=(6, 0), pady=(8, 0))

        smtp = ttk.LabelFrame(self, text="SMTP", padding=10)
        smtp.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        for col in range(6):
            smtp.columnconfigure(col, weight=1 if col in (1, 3, 5) else 0)
        self._entry_row(smtp, 0, "Host", self.smtp_host, 0)
        self._entry_row(smtp, 0, "Port", self.smtp_port, 2, width=8)
        self._entry_row(smtp, 0, "User", self.smtp_user, 4)
        self._entry_row(smtp, 1, "Password", self.smtp_pass, 0, show="*")
        self._entry_row(smtp, 1, "Sender", self.sender, 2)
        self._entry_row(smtp, 1, "Reply-To", self.reply_to, 4)
        self._entry_row(smtp, 2, "Sender name", self.sender_name, 0)
        ttk.Checkbutton(smtp, text="SSL", variable=self.smtp_ssl).grid(row=2, column=2, sticky="w", padx=(12, 4), pady=(8, 0))
        ttk.Checkbutton(smtp, text="STARTTLS", variable=self.smtp_starttls).grid(row=2, column=3, sticky="w", padx=(12, 4), pady=(8, 0))

        actions = ttk.Frame(self)
        actions.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        actions.columnconfigure(0, weight=1)
        self.run_button = ttk.Button(actions, text="Start", command=self._start)
        self.run_button.grid(row=0, column=1, sticky="e")
        ttk.Button(actions, text="Clear log", command=self._clear_log).grid(row=0, column=2, sticky="e", padx=(8, 0))

        log_frame = ttk.LabelFrame(self, text="Log", padding=10)
        log_frame.grid(row=4, column=0, sticky="nsew", pady=(10, 0))
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        self.log = self._make_log_widget(log_frame)

    def _make_log_widget(self, parent: ttk.Frame):
        import tkinter as tk

        text = tk.Text(parent, wrap="word", height=18, state="disabled")
        scroll = ttk.Scrollbar(parent, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        text.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        return text

    def _path_row(self, parent: ttk.Frame, row: int, label: str, variable: StringVar, command) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=3)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", padx=(8, 8), pady=3)
        ttk.Button(parent, text="Browse", command=command).grid(row=row, column=2, sticky="e", pady=3)

    def _entry_row(self, parent: ttk.Frame, row: int, label: str, variable, col: int, width: int | None = None, show: str | None = None) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="w", pady=(0 if row == 0 else 8, 0))
        ttk.Entry(parent, textvariable=variable, width=width, show=show).grid(row=row, column=col + 1, sticky="ew", padx=(6, 12), pady=(0 if row == 0 else 8, 0))

    def _browse_input(self) -> None:
        path = filedialog.askopenfilename(filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")])
        if path:
            self.input_path.set(path)

    def _browse_output(self) -> None:
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel workbooks", "*.xlsx"), ("All files", "*.*")])
        if path:
            self.output_path.set(path)

    def _browse_template(self) -> None:
        path = filedialog.askopenfilename(filetypes=[("Text files", "*.txt"), ("All files", "*.*")])
        if path:
            self.template_path.set(path)

    def _browse_contacts_csv(self) -> None:
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if path:
            self.contacts_csv_path.set(path)

    def _browse_log_csv(self) -> None:
        path = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if path:
            self.csv_log_path.set(path)

    def _start(self) -> None:
        if self.worker and self.worker.is_alive():
            return
        try:
            argv = self._build_argv()
        except ValueError as exc:
            messagebox.showerror("Invalid options", str(exc))
            return
        self._append_log("Command: sn-automail " + " ".join(argv) + "\n")
        self.run_button.configure(state="disabled")
        self.worker = threading.Thread(target=self._run_cli, args=(argv,), daemon=True)
        self.worker.start()

    def _build_argv(self) -> list[str]:
        argv: list[str] = []
        self._add_path(argv, "--input", self.input_path.get())
        self._add_path(argv, "--output", self.output_path.get())
        self._add_path(argv, "--template", self.template_path.get())
        self._add_path(argv, "--contacts-csv", self.contacts_csv_path.get())
        self._add_path(argv, "--csv-log", self.csv_log_path.get())
        argv.extend(["--limit", str(max(int(self.limit.get()), 0))])
        delay = self.delay.get().strip() or "0"
        try:
            float(delay)
        except ValueError as exc:
            raise ValueError("Delay must be a number.") from exc
        argv.extend(["--delay", delay])
        argv.extend(["--max-pages", str(max(int(self.max_pages.get()), 1))])
        if self.subject.get().strip():
            argv.extend(["--subject", self.subject.get().strip()])
        if self.dry_run.get():
            argv.append("--dry-run")
        if self.send_mail.get():
            argv.append("--send")
        self._add_text(argv, "--smtp-host", self.smtp_host.get())
        argv.extend(["--smtp-port", str(int(self.smtp_port.get()))])
        self._add_text(argv, "--smtp-user", self.smtp_user.get())
        self._add_text(argv, "--smtp-pass", self.smtp_pass.get())
        if self.smtp_ssl.get():
            argv.append("--smtp-ssl")
        if self.smtp_starttls.get():
            argv.append("--smtp-starttls")
        self._add_text(argv, "--sender", self.sender.get())
        self._add_text(argv, "--reply-to", self.reply_to.get())
        self._add_text(argv, "--sender-name", self.sender_name.get())
        return argv

    def _run_cli(self, argv: list[str]) -> None:
        writer = QueueWriter(self.messages)
        exit_code = 0
        try:
            with contextlib.redirect_stdout(writer), contextlib.redirect_stderr(writer):
                exit_code = cli_main(argv)
        except SystemExit as exc:
            exit_code = int(exc.code or 0) if isinstance(exc.code, int) else 1
        except Exception:
            exit_code = 1
            self.messages.put(traceback.format_exc())
        self.messages.put(RunResult(exit_code=exit_code, output=""))

    def _poll_messages(self) -> None:
        while True:
            try:
                message = self.messages.get_nowait()
            except queue.Empty:
                break
            if isinstance(message, RunResult):
                self._append_log(f"\nFinished with exit code {message.exit_code}\n")
                self.run_button.configure(state="normal")
            else:
                self._append_log(message)
        self.after(100, self._poll_messages)

    def _append_log(self, text: str) -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    @staticmethod
    def _add_path(argv: list[str], flag: str, value: str) -> None:
        text = value.strip()
        if text:
            argv.extend([flag, str(Path(text))])

    @staticmethod
    def _add_text(argv: list[str], flag: str, value: str) -> None:
        text = value.strip()
        if text:
            argv.extend([flag, text])


def main() -> int:
    root = Tk()
    try:
        ttk.Style().theme_use("vista")
    except Exception:
        pass
    AutoMailApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
