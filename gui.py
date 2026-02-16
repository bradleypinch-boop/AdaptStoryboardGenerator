"""Tkinter GUI for the Adapt SCORM Storyboard Generator."""
from __future__ import annotations

import threading
import queue
from typing import Tuple
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from generator import generate_storyboard

class UILogger:
    """Simple logger that pushes messages onto the GUI queue."""
    def __init__(self, q: "queue.Queue[Tuple[str, str]]"):
        self.q = q
    def info(self, msg: str) -> None:
        self.q.put(("INFO", msg))
    def warn(self, msg: str) -> None:
        self.q.put(("WARN", msg))
    def error(self, msg: str) -> None:
        self.q.put(("ERROR", msg))

class StoryboardApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Adapt SCORM Storyboard Generator")
        self.geometry("820x620")
        self.minsize(820, 620)

        self.log_q: "queue.Queue[Tuple[str,str]]" = queue.Queue()

        self.scorm_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.schema_var = tk.StringVar()

        self._build_ui()
        self._poll_log_queue()

    def _build_ui(self) -> None:
        pad = {"padx": 10, "pady": 0}

        frm = ttk.Frame(self)
        frm.pack(fill="both", expand=True, **pad)

        title = ttk.Label(frm, text="Generate a Word Storyboard from an Adapt-authored SCORM ZIP", font=("Arial", 14, "bold"))
        title.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 1))
        disclaimer_text = (
            "This Application creates a Word Docx file storyboard in the language of the course you are using. \n"
            "Although every attempt was made to ensure all of the courses are captured and displayed the output should be checked against the course for accuracy. "
            "If a new feature is being used, if this is not working for a cpomponent you are using it is because a handler was not created.\n"
            "A tool was created that uses the informatoin from a properties.schema file that is part of the component.\n"
            "Put the components properties.schema file in the space provided. Note: that part of the code is still a work in progress."
            "Good luck and I hope this is a useful tool for you."
        )
        disclaimer = ttk.Label(frm, text=disclaimer_text, wraplength=780, justify="left")
        disclaimer.grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 1))


        # SCORM
        ttk.Label(frm, text="SCORM ZIP (Adapt export):").grid(row=2, column=0, sticky="w")
        scorm_entry = ttk.Entry(frm, textvariable=self.scorm_var, width=80)
        scorm_entry.grid(row=2, column=1, sticky="we")
        ttk.Button(frm, text="Browse…", command=self._browse_scorm).grid(row=2, column=2, sticky="e")

        # Output
        ttk.Label(frm, text="Output DOCX file:").grid(row=3, column=0, sticky="w")
        out_entry = ttk.Entry(frm, textvariable=self.out_var, width=80)
        out_entry.grid(row=3, column=1, sticky="we")
        ttk.Button(frm, text="Browse…", command=self._browse_output).grid(row=3, column=2, sticky="e")

        # Schema (optional)
        ttk.Label(frm, text="Adapt Properties Schema (optional file/folder):").grid(row=4, column=0, sticky="w")
        schema_entry = ttk.Entry(frm, textvariable=self.schema_var, width=80)
        schema_entry.grid(row=4, column=1, sticky="we")
        btns = ttk.Frame(frm)
        btns.grid(row=4, column=2, sticky="e")
        ttk.Button(btns, text="Schema File…", command=self._browse_schema_file).pack(side="left", padx=(0,6))
        ttk.Button(btns, text="Schema Folder…", command=self._browse_schema_folder).pack(side="left")

        # Actions
        self.run_btn = ttk.Button(frm, text="Generate Storyboard", command=self._run_clicked)
        self.run_btn.grid(row=5, column=0, sticky="w", pady=(10, 6))

        self.pb = ttk.Progressbar(frm, mode="indeterminate")
        self.pb.grid(row=5, column=1, columnspan=2, sticky="we", pady=(10, 6))

        # Log
        ttk.Label(frm, text="Log:").grid(row=6, column=0, sticky="w", pady=(10, 0))
        self.log_text = tk.Text(frm, height=20, wrap="word")
        self.log_text.grid(row=7, column=0, columnspan=3, sticky="nsew", pady=(0, 6))

        # Scrollbar
        sb = ttk.Scrollbar(frm, command=self.log_text.yview)
        sb.grid(row=7, column=3, sticky="ns")
        self.log_text.configure(yscrollcommand=sb.set)

        # Grid weights
        frm.columnconfigure(1, weight=1)
        frm.rowconfigure(6, weight=1)

        # Small footer
        footer = ttk.Label(frm, text="              Created by bradley.pinch@hrsdc-rhdcc.gc.ca          ", foreground="#555")
        footer.grid(row=9, column=2, columnspan=4, sticky="w")

    def _browse_scorm(self) -> None:
        p = filedialog.askopenfilename(title="Select SCORM ZIP", filetypes=[("ZIP files", "*.zip"), ("All files", "*.*")])
        if p:
            self.scorm_var.set(p)
            # Suggest output
            if not self.out_var.get().strip():
                suggested = str(Path(p).with_suffix("")) + "_Storyboard.docx"
                self.out_var.set(suggested)

    def _browse_output(self) -> None:
        p = filedialog.asksaveasfilename(
            title="Save Storyboard DOCX",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")]
        )
        if p:
            self.out_var.set(p)

    def _browse_schema_file(self) -> None:
        p = filedialog.askopenfilename(
            title="Select Adapt Properties Schema ZIP (optional)",
            filetypes=[("Schema ZIP", "*.zip"), ("All files", "*.*")]
        )
        if p:
            self.schema_var.set(p)

    def _browse_schema_folder(self) -> None:
        p = filedialog.askdirectory(title="Select Schema Folder (optional)")
        if p:
            self.schema_var.set(p)

    def _append_log(self, level: str, msg: str) -> None:
        self.log_text.insert("end", f"[{level}] {msg}\n")
        self.log_text.see("end")

    def _poll_log_queue(self) -> None:
        try:
            while True:
                level, msg = self.log_q.get_nowait()
                self._append_log(level, msg)
        except queue.Empty:
            pass
        self.after(150, self._poll_log_queue)

    def _run_clicked(self) -> None:
        scorm = self.scorm_var.get().strip()
        outp = self.out_var.get().strip()
        schema = self.schema_var.get().strip()

        if not scorm:
            messagebox.showerror("Missing input", "Please select a SCORM ZIP file.")
            return
        if not outp:
            messagebox.showerror("Missing output", "Please select an output DOCX path.")
            return

        self.run_btn.config(state="disabled")
        self.pb.start(10)
        self._append_log("INFO", "Starting storyboard generation…")

        worker = threading.Thread(
            target=self._worker_generate,
            args=(Path(scorm), Path(outp), Path(schema) if schema else None),
            daemon=True
        )
        worker.start()

    def _worker_generate(self, scorm: Path, outp: Path, schema: Optional[Path]) -> None:
        logger = UILogger(self.log_q)
        try:
            generate_storyboard(scorm, outp, schema, logger)
            self.log_q.put(("INFO", f"Done. Output saved to: {outp}"))
            def _prompt_exit():
                if messagebox.askyesno("Complete", f"Storyboard created:\n{outp}\n\nWould you like to exit the application?"):
                    self.destroy()
            self.after(0, _prompt_exit)
        except Exception as e:
            self.log_q.put(("ERROR", str(e)))
            self.after(0, lambda e=e: messagebox.showerror("Error", str(e)))
        finally:
            self.after(0, self._unlock_ui)

    def _unlock_ui(self) -> None:
        self.pb.stop()
        self.run_btn.config(state="normal")


def main() -> None:
    app = StoryboardApp()
    app.mainloop()
