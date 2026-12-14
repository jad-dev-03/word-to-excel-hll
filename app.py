"""Minimal Tkinter interface for the offline Word-to-Excel converter."""

from __future__ import annotations

import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from converter import (
    DocumentReadError,
    NoQuestionsFoundError,
    UnsupportedLayoutError,
    convert_documents,
)
from quizxl.settings import LEVEL_CHOICES, Settings


class ConverterApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        root.title("Bilingual Question Paper Converter")
        root.columnconfigure(1, weight=1)

        self.paper_path = tk.StringVar()
        self.key_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.level = tk.StringVar(value="EASY")
        self.lock_options = tk.BooleanVar(value=True)
        self.status = tk.StringVar(value="Select the question paper, answer key, and output file.")

        self._file_row(0, "Question Paper (.docx)", self.paper_path, self._browse_paper)
        self._file_row(1, "Answer Key (.docx)", self.key_path, self._browse_key)
        self._file_row(2, "Output file (.xlsx)", self.output_path, self._browse_output)

        ttk.Label(root, text="Level").grid(row=3, column=0, sticky="w", padx=8, pady=5)
        ttk.Combobox(
            root,
            textvariable=self.level,
            values=LEVEL_CHOICES,
            state="readonly",
            width=20,
        ).grid(row=3, column=1, sticky="w", padx=4, pady=5)
        ttk.Checkbutton(
            root,
            text="Lock option cells (Excel text prefix)",
            variable=self.lock_options,
        ).grid(row=4, column=0, columnspan=3, sticky="w", padx=8, pady=5)

        ttk.Button(root, text="Convert", command=self._convert).grid(
            row=5, column=0, columnspan=3, pady=(8, 6)
        )
        ttk.Label(root, textvariable=self.status).grid(
            row=6, column=0, columnspan=3, sticky="w", padx=8, pady=4
        )

        ttk.Label(root, text="Warnings").grid(row=7, column=0, columnspan=3, sticky="w", padx=8)
        warning_frame = ttk.Frame(root)
        warning_frame.grid(row=8, column=0, columnspan=3, sticky="nsew", padx=8, pady=(2, 8))
        root.rowconfigure(8, weight=1)
        warning_frame.rowconfigure(0, weight=1)
        warning_frame.columnconfigure(0, weight=1)
        self.warning_text = tk.Text(warning_frame, height=10, wrap="word", state="disabled")
        scrollbar = ttk.Scrollbar(warning_frame, orient="vertical", command=self.warning_text.yview)
        self.warning_text.configure(yscrollcommand=scrollbar.set)
        self.warning_text.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

    def _file_row(self, row: int, label: str, variable: tk.StringVar, command) -> None:
        ttk.Label(self.root, text=label).grid(row=row, column=0, sticky="w", padx=8, pady=5)
        ttk.Entry(self.root, textvariable=variable).grid(
            row=row, column=1, sticky="ew", padx=4, pady=5
        )
        ttk.Button(self.root, text="Browse...", command=command).grid(
            row=row, column=2, padx=8, pady=5
        )

    def _browse_paper(self) -> None:
        path = filedialog.askopenfilename(
            title="Select question paper",
            filetypes=[("Word documents", "*.docx")],
        )
        if path:
            self.paper_path.set(path)
            paper = Path(path)
            self.output_path.set(str(paper.with_name(f"{paper.stem}_converted.xlsx")))

    def _browse_key(self) -> None:
        path = filedialog.askopenfilename(
            title="Select answer key",
            filetypes=[("Word documents", "*.docx")],
        )
        if path:
            self.key_path.set(path)

    def _browse_output(self) -> None:
        paper = Path(self.paper_path.get()) if self.paper_path.get() else None
        initial_dir = str(paper.parent) if paper else None
        initial_file = (
            f"{paper.stem}_converted.xlsx"
            if paper
            else "converted.xlsx"
        )
        path = filedialog.asksaveasfilename(
            title="Save converted workbook",
            defaultextension=".xlsx",
            initialdir=initial_dir,
            initialfile=initial_file,
            filetypes=[("Excel workbooks", "*.xlsx")],
        )
        if path:
            self.output_path.set(path)

    def _set_warnings(self, warnings: list[str]) -> None:
        self.warning_text.configure(state="normal")
        self.warning_text.delete("1.0", "end")
        self.warning_text.insert("1.0", "\n".join(warnings) if warnings else "No issues found")
        self.warning_text.configure(state="disabled")

    def _convert(self) -> None:
        paper = self.paper_path.get().strip()
        key = self.key_path.get().strip()
        output = self.output_path.get().strip()
        if not paper or not key or not output:
            self.status.set("Choose both Word files and an output file.")
            return
        if Path(output).exists() and not messagebox.askyesno(
            "Overwrite file?", f"{output} already exists. Replace it?"
        ):
            return

        self.status.set("Converting…")
        self.root.update_idletasks()
        settings = Settings(
            level=self.level.get(),
            lock_option_cells=bool(self.lock_options.get()),
        )
        try:
            result = convert_documents(paper, key, output, settings)
        except (DocumentReadError, NoQuestionsFoundError, UnsupportedLayoutError) as exc:
            messagebox.showerror("Conversion failed", str(exc))
            self.status.set("Conversion failed.")
            return
        except PermissionError:
            messagebox.showerror(
                "Output file is unavailable",
                "Close the output workbook if it is open in Excel, then try again.",
            )
            self.status.set("Conversion failed.")
            return
        except OSError as exc:
            messagebox.showerror(
                "Conversion failed", f"Could not write or read a file: {exc}"
            )
            self.status.set(f"Conversion failed: {exc}")
            return
        except Exception as exc:
            messagebox.showerror(
                "Unexpected error",
                f"The conversion could not be completed.\n\n{type(exc).__name__}: {exc}",
            )
            self.status.set("Conversion failed.")
            return

        self.status.set(
            f"Done: {result.question_count} questions written (layout: {result.layout})"
        )
        self._set_warnings(result.warnings)


def main() -> None:
    root = tk.Tk()
    root.minsize(720, 440)
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
