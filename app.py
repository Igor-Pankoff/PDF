"""Приложение «Итоговая стоимость филиалов» на Python (Tkinter)."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, ttk

from excel_export import export_summary
from pdf_parser import VAT_RATE, branch_key, list_pdf_files, parse_pdf_file, round2

APP_NAME = "Итоговая стоимость филиалов"

BG = "#f4f6f9"
WHITE = "#ffffff"
TEXT = "#1c2733"
MUTED = "#64748b"
BORDER = "#dbe3ec"
PRIMARY = "#1f4e79"
PRIMARY_HOVER = "#163b5c"
SUCCESS = "#1e7e4f"
SUCCESS_HOVER = "#16633d"
DANGER = "#b42318"
WARN_TEXT = "#8a5300"
ROW_ALT = "#fbfcfe"

FONT = ("Segoe UI", 10)
FONT_SMALL = ("Segoe UI", 9)
FONT_BOLD = ("Segoe UI", 10, "bold")
FONT_TITLE = ("Segoe UI", 15, "bold")


def config_dir() -> Path:
    base = os.environ.get("APPDATA") or os.environ.get("XDG_CONFIG_HOME")
    root = Path(base) if base else Path.home() / ".config"
    return root / "detailization-summary"


CONFIG_FILE = config_dir() / "config.json"


def read_config() -> dict:
    try:
        with CONFIG_FILE.open(encoding="utf-8") as handle:
            data = json.load(handle)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def write_config(config: dict) -> None:
    try:
        CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
        with CONFIG_FILE.open("w", encoding="utf-8") as handle:
            json.dump(config, handle, ensure_ascii=False, indent=2)
    except OSError as exc:
        print(f"Не удалось сохранить настройки: {exc}", file=sys.stderr)


def format_money(value: float | None) -> str:
    if value is None:
        return "—"
    text = f"{value:,.2f}".replace(",", "\u00a0")
    return text.replace(".", ",")


def scan_directory(input_dir: str) -> dict:
    """Читает все PDF каталога и складывает суммы по филиалам."""
    files = list_pdf_files(input_dir, False)
    by_branch: dict[str, dict] = {}
    errors: list[dict] = []
    diagnostics: list[dict] = []

    for file_path in files:
        try:
            parsed = parse_pdf_file(file_path)

            if not parsed["rows"]:
                errors.append(
                    {
                        "file_name": parsed["file_name"],
                        "error": "Не найдены строки «Итого по филиалу» или «Итого по договору».",
                        "sample": parsed["sample_lines"][:10],
                    }
                )

            for row in parsed["rows"]:
                key = branch_key(row["branch"])
                item = by_branch.get(key)
                if item is None:
                    item = {
                        "branch": row["branch"],
                        "amount": None,
                        "sources": [],
                        "notes": [],
                    }
                    by_branch[key] = item
                if row["amount"] is not None:
                    item["amount"] = (item["amount"] or 0) + row["amount"]
                if parsed["file_name"] not in item["sources"]:
                    item["sources"].append(parsed["file_name"])
                if row["note"] and row["note"] not in item["notes"]:
                    item["notes"].append(row["note"])

            for message in parsed["warnings"]:
                diagnostics.append({"file_name": parsed["file_name"], "message": message})
        except Exception as exc:  # noqa: BLE001 - файл может быть повреждён
            errors.append({"file_name": Path(file_path).name, "error": str(exc)})

    items = []
    for item in by_branch.values():
        amount = None if item["amount"] is None else round2(item["amount"])
        items.append(
            {
                "branch": item["branch"],
                "amount": amount,
                "with_vat": None if amount is None else round2(amount * (1 + VAT_RATE / 100)),
                "file_name": ", ".join(item["sources"]),
                "sources": item["sources"],
                "warning": " ".join(item["notes"]) or None,
            }
        )
    items.sort(key=lambda row: row["branch"].lower())

    return {
        "files_count": len(files),
        "items": items,
        "errors": errors,
        "diagnostics": diagnostics,
    }


class SummaryApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_NAME)
        self.geometry("1100x760")
        self.minsize(900, 600)
        self.configure(bg=BG)

        self.config_data = read_config()
        self.items: list[dict] = []
        self.bz_values: dict[str, tk.StringVar] = {}
        self.busy = False
        self._bz_timer: str | None = None
        self._last_export: Path | None = None

        self.input_var = tk.StringVar(value=self.config_data.get("inputDir") or "")
        self.output_var = tk.StringVar(value=self.config_data.get("outputDir") or "")
        self.status_var = tk.StringVar(value="")

        self._build_ui()
        self._load_bz_values()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------- интерфейс ----------

    def _build_ui(self) -> None:
        header = tk.Frame(self, bg=PRIMARY, padx=28, pady=16)
        header.pack(fill="x")
        tk.Label(header, text=APP_NAME, bg=PRIMARY, fg=WHITE, font=FONT_TITLE).pack(anchor="w")
        tk.Label(
            header,
            text="Источник — детализации в формате PDF. НДС рассчитывается автоматически (22%).",
            bg=PRIMARY,
            fg="#dbe7f2",
            font=FONT_SMALL,
        ).pack(anchor="w", pady=(4, 0))

        body = tk.Frame(self, bg=BG, padx=22, pady=16)
        body.pack(fill="both", expand=True)

        card = tk.Frame(body, bg=WHITE, highlightbackground=BORDER, highlightthickness=1, padx=18, pady=16)
        card.pack(fill="x")

        self._dir_row(
            card,
            "Входной каталог с PDF-детализациями",
            self.input_var,
            self._browse_input,
        )
        self._dir_row(
            card,
            "Исходящий каталог для итоговой таблицы",
            self.output_var,
            self._browse_output,
        )

        actions = tk.Frame(card, bg=WHITE)
        actions.pack(fill="x", pady=(6, 0))

        self.btn_scan = tk.Button(
            actions,
            text="Собрать данные из PDF",
            command=self.scan,
            bg=PRIMARY,
            fg=WHITE,
            activebackground=PRIMARY_HOVER,
            activeforeground=WHITE,
            relief="flat",
            bd=0,
            padx=16,
            pady=7,
            font=FONT_BOLD,
            cursor="hand2",
        )
        self.btn_scan.pack(side="left")

        self.btn_export = tk.Button(
            actions,
            text="Сохранить таблицу в Excel",
            command=self.export_xlsx,
            bg=SUCCESS,
            fg=WHITE,
            activebackground=SUCCESS_HOVER,
            activeforeground=WHITE,
            relief="flat",
            bd=0,
            padx=16,
            pady=7,
            font=FONT_BOLD,
            cursor="hand2",
            state="disabled",
        )
        self.btn_export.pack(side="left", padx=(10, 0))

        self.status_label = tk.Label(
            actions, textvariable=self.status_var, bg=WHITE, fg=MUTED, font=FONT
        )
        self.status_label.pack(side="left", padx=(14, 0))

        table_card = tk.Frame(
            body, bg=WHITE, highlightbackground=BORDER, highlightthickness=1, padx=18, pady=14
        )
        table_card.pack(fill="both", expand=True, pady=(16, 0))

        head = tk.Frame(table_card, bg=WHITE)
        head.pack(fill="x", pady=(0, 8))
        tk.Label(head, text="Итоговая таблица", bg=WHITE, fg=TEXT, font=("Segoe UI", 11, "bold")).pack(
            side="left"
        )
        self.summary_label = tk.Label(head, text="", bg=WHITE, fg=MUTED, font=FONT_SMALL)
        self.summary_label.pack(side="right")

        table_holder = tk.Frame(table_card, bg=WHITE)
        table_holder.pack(fill="both", expand=True)

        self.canvas = tk.Canvas(table_holder, bg=WHITE, highlightthickness=0, bd=0)
        scrollbar = ttk.Scrollbar(table_holder, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.rows_frame = tk.Frame(self.canvas, bg=WHITE)
        self._canvas_window = self.canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        self.rows_frame.bind(
            "<Configure>",
            lambda _event: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.bind(
            "<Configure>",
            lambda event: self.canvas.itemconfigure(self._canvas_window, width=event.width),
        )
        self.canvas.bind("<Enter>", lambda _event: self.canvas.bind_all("<MouseWheel>", self._on_wheel))
        self.canvas.bind("<Leave>", lambda _event: self.canvas.unbind_all("<MouseWheel>"))

        for column, weight in ((0, 0), (1, 1), (2, 0), (3, 0), (4, 0)):
            self.rows_frame.grid_columnconfigure(column, weight=weight)

        self.messages = tk.Text(
            table_card,
            height=6,
            bg="#fbfcfe",
            fg=MUTED,
            font=FONT_SMALL,
            relief="flat",
            highlightthickness=1,
            highlightbackground=BORDER,
            wrap="word",
            padx=8,
            pady=6,
        )
        self.messages.pack(fill="x", pady=(10, 0))
        self.messages.tag_configure("error", foreground=DANGER, background="#fdecea")
        self.messages.tag_configure("warn", foreground=WARN_TEXT, background="#fff6e5")
        self.messages.tag_configure("ok", foreground=SUCCESS, background="#e8f5ee")
        self.messages.configure(state="disabled")

        self.render_table()

    def _dir_row(
        self,
        parent: tk.Widget,
        label: str,
        variable: tk.StringVar,
        command,
    ) -> None:
        wrapper = tk.Frame(parent, bg=WHITE)
        wrapper.pack(fill="x", pady=(0, 12))
        tk.Label(wrapper, text=label, bg=WHITE, fg=TEXT, font=FONT_BOLD).pack(anchor="w", pady=(0, 4))
        row = tk.Frame(wrapper, bg=WHITE)
        row.pack(fill="x")
        entry = tk.Entry(
            row,
            textvariable=variable,
            font=FONT,
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=PRIMARY,
        )
        entry.pack(side="left", fill="x", expand=True, ipady=5)
        entry.bind("<Return>", lambda _event: self.scan())
        tk.Button(
            row,
            text="Обзор…",
            command=command,
            bg="#eef2f7",
            fg=TEXT,
            activebackground="#e2e8f0",
            relief="flat",
            bd=0,
            padx=14,
            pady=5,
            font=FONT,
            cursor="hand2",
        ).pack(side="left", padx=(8, 0))

    # ---------- таблица ----------

    def _on_wheel(self, event) -> None:
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _clear_table(self) -> None:
        for child in self.rows_frame.winfo_children():
            child.destroy()

    def render_table(self) -> None:
        self._clear_table()

        header = tk.Frame(self.rows_frame, bg="#f0f4f8")
        header.grid(row=0, column=0, columnspan=5, sticky="ew")
        header.grid_columnconfigure(1, weight=1)
        titles = (("№", 4, "center"), ("Филиал", 30, "w"), ("Итоговая стоимость", 20, "e"),
                  ("С НДС 22%", 18, "e"), ("БЗ", 26, "w"))
        for column, (title, width, anchor) in enumerate(titles):
            tk.Label(
                header,
                text=title.upper(),
                bg="#f0f4f8",
                fg="#3b4a5a",
                font=("Segoe UI", 8, "bold"),
                anchor=anchor,
                width=width,
            ).grid(row=0, column=column, sticky="ew", padx=8, pady=7)

        if not self.items:
            empty = tk.Label(
                self.rows_frame,
                text="Укажите входной каталог и нажмите «Собрать данные из PDF».",
                bg=WHITE,
                fg=MUTED,
                font=FONT,
                pady=28,
            )
            empty.grid(row=1, column=0, columnspan=5, sticky="ew")
            self.summary_label.configure(text="")
            self.btn_export.configure(state="disabled")
            return

        for index, item in enumerate(self.items, start=1):
            self._render_row(index, item)

        total_amount = round2(sum(item["amount"] or 0 for item in self.items))
        total_vat = round2(sum(item["with_vat"] or 0 for item in self.items))

        footer = tk.Frame(self.rows_frame, bg="#f7f9fc")
        footer.grid(row=len(self.items) + 1, column=0, columnspan=5, sticky="ew", pady=(2, 0))
        footer.grid_columnconfigure(1, weight=1)
        values = (("", 4, "center"), ("Итого", 30, "w"), (format_money(total_amount), 20, "e"),
                  (format_money(total_vat), 18, "e"), ("", 26, "w"))
        for column, (value, width, anchor) in enumerate(values):
            tk.Label(
                footer,
                text=value,
                bg="#f7f9fc",
                fg=TEXT,
                font=FONT_BOLD,
                anchor=anchor,
                width=width,
            ).grid(row=0, column=column, sticky="ew", padx=8, pady=8)

        missing = sum(1 for item in self.items if item["amount"] is None)
        summary = f"Филиалов: {len(self.items)}"
        if missing:
            summary += f" · без суммы: {missing}"
        self.summary_label.configure(text=summary)
        self.btn_export.configure(state="normal" if not self.busy else "disabled")

    def _render_row(self, index: int, item: dict) -> None:
        bg = WHITE if index % 2 else ROW_ALT
        row = tk.Frame(self.rows_frame, bg=bg)
        row.grid(row=index, column=0, columnspan=5, sticky="ew")
        row.grid_columnconfigure(1, weight=1)

        tk.Label(row, text=str(index), bg=bg, fg=MUTED, font=FONT, width=4, anchor="center").grid(
            row=0, column=0, sticky="ew", padx=8, pady=6
        )

        branch_cell = tk.Frame(row, bg=bg)
        branch_cell.grid(row=0, column=1, sticky="ew", padx=8, pady=6)
        tk.Label(branch_cell, text=item["branch"], bg=bg, fg=TEXT, font=FONT_BOLD, anchor="w").pack(
            fill="x"
        )
        tk.Label(branch_cell, text=item["file_name"], bg=bg, fg=MUTED, font=FONT_SMALL, anchor="w").pack(
            fill="x"
        )
        if item.get("warning"):
            tk.Label(
                branch_cell,
                text=item["warning"],
                bg="#fff6e5",
                fg=WARN_TEXT,
                font=("Segoe UI", 8),
                anchor="w",
                padx=5,
                pady=1,
            ).pack(anchor="w", pady=(3, 0))

        if item["amount"] is None:
            tk.Label(row, text="не найдено", bg=bg, fg=DANGER, font=FONT_SMALL, width=20, anchor="e").grid(
                row=0, column=2, sticky="ew", padx=8
            )
        else:
            tk.Label(
                row,
                text=format_money(item["amount"]),
                bg=bg,
                fg=TEXT,
                font=FONT,
                width=20,
                anchor="e",
            ).grid(row=0, column=2, sticky="ew", padx=8)

        tk.Label(
            row,
            text=format_money(item["with_vat"]),
            bg=bg,
            fg=TEXT,
            font=FONT,
            width=18,
            anchor="e",
        ).grid(row=0, column=3, sticky="ew", padx=8)

        entry = tk.Entry(
            row,
            textvariable=self._bz_var(item["branch"]),
            font=FONT,
            relief="solid",
            bd=1,
            highlightthickness=1,
            highlightbackground=BORDER,
            highlightcolor=PRIMARY,
            width=26,
        )
        entry.grid(row=0, column=4, sticky="ew", padx=8, pady=6, ipady=3)

        tk.Frame(self.rows_frame, bg=BORDER, height=1).grid(
            row=index, column=0, columnspan=5, sticky="sew"
        )

    # ---------- БЗ ----------

    def _load_bz_values(self) -> None:
        stored = self.config_data.get("bzByBranch") or {}
        if isinstance(stored, dict):
            for branch, value in stored.items():
                self._bz_var(str(branch)).set(str(value))

    def _bz_var(self, branch: str) -> tk.StringVar:
        variable = self.bz_values.get(branch)
        if variable is None:
            existing = (self.config_data.get("bzByBranch") or {}).get(branch, "")
            variable = tk.StringVar(value=str(existing))
            variable.trace_add("write", lambda *_args: self._schedule_bz_save())
            self.bz_values[branch] = variable
        return variable

    def bz_for(self, branch: str) -> str:
        variable = self.bz_values.get(branch)
        return variable.get().strip() if variable else ""

    def _schedule_bz_save(self) -> None:
        if self._bz_timer is not None:
            self.after_cancel(self._bz_timer)
        self._bz_timer = self.after(400, self._save_bz)

    def _save_bz(self) -> None:
        self._bz_timer = None
        self.config_data["bzByBranch"] = {
            branch: variable.get() for branch, variable in self.bz_values.items() if variable.get()
        }
        write_config(self.config_data)

    def _save_dirs(self) -> None:
        self.config_data["inputDir"] = self.input_var.get().strip()
        self.config_data["outputDir"] = self.output_var.get().strip()
        write_config(self.config_data)

    def _on_close(self) -> None:
        if self._bz_timer is not None:
            self.after_cancel(self._bz_timer)
            self._save_bz()
        self._save_dirs()
        self.destroy()

    # ---------- действия ----------

    def _browse_input(self) -> None:
        chosen = filedialog.askdirectory(
            title="Выберите входной каталог с PDF",
            initialdir=self.input_var.get().strip() or None,
        )
        if chosen:
            self.input_var.set(os.path.normpath(chosen))
            self._save_dirs()

    def _browse_output(self) -> None:
        chosen = filedialog.askdirectory(
            title="Выберите исходящий каталог",
            initialdir=self.output_var.get().strip() or None,
        )
        if chosen:
            self.output_var.set(os.path.normpath(chosen))
            self._save_dirs()

    def _set_status(self, text: str, kind: str = "") -> None:
        self.status_var.set(text)
        self.status_label.configure(fg={"error": DANGER, "ok": SUCCESS}.get(kind, MUTED))

    def _clear_messages(self) -> None:
        self.messages.configure(state="normal")
        self.messages.delete("1.0", "end")
        self.messages.configure(state="disabled")

    def _add_message(self, text: str, kind: str = "") -> None:
        self.messages.configure(state="normal")
        self.messages.insert("end", text + "\n", kind)
        self.messages.configure(state="disabled")
        self.messages.see("end")

    def _set_busy(self, busy: bool) -> None:
        self.busy = busy
        state = "disabled" if busy else "normal"
        self.btn_scan.configure(state=state, text="Обработка…" if busy else "Собрать данные из PDF")
        export_state = "disabled" if busy or not self.items else "normal"
        self.btn_export.configure(state=export_state)

    def scan(self) -> None:
        if self.busy:
            return
        self._clear_messages()
        input_dir = self.input_var.get().strip()
        if not input_dir:
            self._set_status("Укажите входной каталог.", "error")
            return
        if not Path(input_dir).is_dir():
            self._set_status(f"Входной каталог не найден: {input_dir}", "error")
            return

        self._save_dirs()
        self._set_busy(True)
        self._set_status("Читаю PDF…")
        threading.Thread(target=self._scan_worker, args=(input_dir,), daemon=True).start()

    def _scan_worker(self, input_dir: str) -> None:
        try:
            result = scan_directory(input_dir)
        except Exception as exc:  # noqa: BLE001 - показываем ошибку в окне
            self.after(0, lambda: self._scan_failed(str(exc)))
            return
        self.after(0, lambda: self._scan_done(result))

    def _scan_failed(self, message: str) -> None:
        self._set_busy(False)
        self._set_status(message, "error")

    def _scan_done(self, result: dict) -> None:
        self.items = result["items"]
        self._last_export = None
        self.render_table()

        files_count = result["files_count"]
        if files_count == 0:
            self._set_status("В каталоге нет PDF-файлов.", "error")
            self._add_message("Во входном каталоге не найдено файлов с расширением .pdf.", "warn")
        elif not self.items:
            self._set_status("Не удалось обработать PDF.", "error")
        else:
            missing = sum(1 for item in self.items if item["amount"] is None)
            text = f"Файлов: {files_count} · филиалов: {len(self.items)}"
            if missing:
                text += f" · без суммы: {missing}"
            self._set_status(text, "error" if missing else "ok")

        for error in result["errors"]:
            text = f"Файл «{error['file_name']}»: {error['error']}"
            if error.get("sample"):
                text += "\nПервые строки PDF: " + " | ".join(error["sample"])
            self._add_message(text, "error")

        for diagnostic in result["diagnostics"]:
            self._add_message(f"Файл «{diagnostic['file_name']}»: {diagnostic['message']}", "warn")

        for item in self.items:
            if item["amount"] is None:
                self._add_message(f"Филиал «{item['branch']}»: не найдена итоговая сумма.", "warn")
            elif item["warning"]:
                self._add_message(f"Филиал «{item['branch']}»: {item['warning']}", "warn")

        self._set_busy(False)

    def export_xlsx(self) -> None:
        if self.busy or not self.items:
            return
        output_dir = self.output_var.get().strip()
        if not output_dir:
            self._set_status("Выберите исходящий каталог.", "error")
            return

        self._save_dirs()
        self._save_bz()
        rows = [
            {
                "branch": item["branch"],
                "amount": item["amount"],
                "bz": self.bz_for(item["branch"]),
            }
            for item in self.items
        ]
        self._clear_messages()
        self._set_busy(True)
        self._set_status("Сохраняю таблицу…")
        threading.Thread(
            target=self._export_worker, args=(rows, output_dir), daemon=True
        ).start()

    def _export_worker(self, rows: list[dict], output_dir: str) -> None:
        try:
            path = export_summary(rows, output_dir, VAT_RATE)
        except Exception as exc:  # noqa: BLE001 - показываем ошибку в окне
            self.after(0, lambda: self._export_failed(str(exc)))
            return
        self.after(0, lambda: self._export_done(path))

    def _export_failed(self, message: str) -> None:
        self._set_busy(False)
        self._set_status(message, "error")
        self._add_message(message, "error")

    def _export_done(self, path: Path) -> None:
        self._last_export = path
        self._set_busy(False)
        self._set_status("Таблица сохранена.", "ok")
        self._add_message(f"Файл сохранён: {path}", "ok")
        self._add_message("Нажмите «Открыть папку с файлом», чтобы показать результат.", "ok")
        self._show_folder_button(path)

    def _show_folder_button(self, path: Path) -> None:
        button = tk.Button(
            self.messages,
            text="Открыть папку с файлом",
            command=lambda: self._open_folder(path),
            bg="#eef2f7",
            fg=TEXT,
            relief="flat",
            bd=0,
            padx=10,
            pady=4,
            font=FONT_SMALL,
            cursor="hand2",
        )
        self.messages.configure(state="normal")
        self.messages.window_create("end", window=button)
        self.messages.insert("end", "\n")
        self.messages.configure(state="disabled")
        self.messages.see("end")

    def _open_folder(self, path: Path) -> None:
        folder = path.parent
        try:
            if os.name == "nt":
                subprocess.Popen(["explorer", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except OSError as exc:
            self._add_message(f"Не удалось открыть папку: {exc}", "error")


def main() -> int:
    app = SummaryApp()
    app.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
