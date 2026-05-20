"""Generate Document from Template (GDT) - desktop GUI.

A small Tkinter app that lets the user:
  1. Pick a Word template (.docx) that holds the letterhead / logo.
  2. Pick the source documents (multiple files or a whole folder).
  3. Pick an output folder.
  4. Choose options (mode, margins, PDF export, overwrite, name suffix).
  5. Press "Run" to batch-apply the template across all documents.

Requires Microsoft Word installed on the local machine (pywin32).
"""

from __future__ import annotations

import queue
import sys
import threading
import traceback
from pathlib import Path
from tkinter import (
    BooleanVar, StringVar, Tk, filedialog, messagebox, ttk, END, DISABLED,
    NORMAL, N, S, E, W, scrolledtext,
)

from merger import (
    MergeOptions, collect_sources, run_merge, SUPPORTED_INPUT_EXTS,
)


APP_TITLE = "Generate Document from Template (GDT)"
DOCX_FILE_TYPES = [("Word documents", "*.docx;*.doc"), ("All files", "*.*")]


class GDTApp:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("780x640")
        self.root.minsize(720, 560)

        self.template_var = StringVar()
        self.output_dir_var = StringVar()
        self.mode_var = StringVar(value="header_footer")
        self.apply_margins_var = BooleanVar(value=True)
        self.export_pdf_var = BooleanVar(value=False)
        self.overwrite_var = BooleanVar(value=True)
        self.suffix_var = StringVar(value="")
        self.single_header_var = BooleanVar(value=True)
        self.remove_watermarks_var = BooleanVar(value=False)

        self.sources: list[Path] = []
        self._worker: threading.Thread | None = None
        self._log_q: "queue.Queue[tuple[str, object]]" = queue.Queue()

        self._build_ui()
        self.root.after(80, self._drain_log_queue)

    # ----------------------------------------------------------- UI
    def _build_ui(self) -> None:
        pad = {"padx": 8, "pady": 6}
        outer = ttk.Frame(self.root)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(4, weight=1)

        # --- Template
        tpl_frame = ttk.LabelFrame(outer, text="1. Template (letterhead + logo)")
        tpl_frame.grid(row=0, column=0, sticky=(N, S, E, W), **pad)
        tpl_frame.columnconfigure(0, weight=1)
        ttk.Entry(tpl_frame, textvariable=self.template_var
                  ).grid(row=0, column=0, sticky=(E, W), padx=6, pady=6)
        ttk.Button(tpl_frame, text="Browse...", command=self._browse_template
                   ).grid(row=0, column=1, padx=6, pady=6)

        # --- Sources
        src_frame = ttk.LabelFrame(
            outer, text="2. Source documents to apply the template over")
        src_frame.grid(row=1, column=0, sticky=(N, S, E, W), **pad)
        src_frame.columnconfigure(0, weight=1)

        btn_row = ttk.Frame(src_frame)
        btn_row.grid(row=0, column=0, columnspan=2, sticky=(E, W), padx=6, pady=4)
        ttk.Button(btn_row, text="Add files...",
                   command=self._add_files).pack(side="left", padx=(0, 6))
        ttk.Button(btn_row, text="Add folder...",
                   command=self._add_folder).pack(side="left", padx=6)
        ttk.Button(btn_row, text="Remove selected",
                   command=self._remove_selected).pack(side="left", padx=6)
        ttk.Button(btn_row, text="Clear all",
                   command=self._clear_sources).pack(side="left", padx=6)
        self.count_label = ttk.Label(btn_row, text="0 documents")
        self.count_label.pack(side="right")

        list_frame = ttk.Frame(src_frame)
        list_frame.grid(row=1, column=0, columnspan=2, sticky=(N, S, E, W),
                        padx=6, pady=(0, 6))
        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)
        self.source_list = ttk.Treeview(list_frame, columns=("path",),
                                        show="headings", height=7,
                                        selectmode="extended")
        self.source_list.heading("path", text="Path")
        self.source_list.column("path", anchor="w")
        self.source_list.grid(row=0, column=0, sticky=(N, S, E, W))
        yscroll = ttk.Scrollbar(list_frame, orient="vertical",
                                command=self.source_list.yview)
        yscroll.grid(row=0, column=1, sticky=(N, S))
        self.source_list.configure(yscrollcommand=yscroll.set)

        # --- Output
        out_frame = ttk.LabelFrame(outer, text="3. Output folder")
        out_frame.grid(row=2, column=0, sticky=(N, S, E, W), **pad)
        out_frame.columnconfigure(0, weight=1)
        ttk.Entry(out_frame, textvariable=self.output_dir_var
                  ).grid(row=0, column=0, sticky=(E, W), padx=6, pady=6)
        ttk.Button(out_frame, text="Browse...", command=self._browse_output_dir
                   ).grid(row=0, column=1, padx=6, pady=6)

        # --- Options
        opt_frame = ttk.LabelFrame(outer, text="4. Options")
        opt_frame.grid(row=3, column=0, sticky=(N, S, E, W), **pad)
        for c in range(4):
            opt_frame.columnconfigure(c, weight=1)

        ttk.Label(opt_frame, text="Mode:").grid(row=0, column=0, sticky=W,
                                                padx=6, pady=4)
        ttk.Radiobutton(
            opt_frame,
            text="Header/Footer (template provides header & footer)",
            variable=self.mode_var, value="header_footer",
        ).grid(row=0, column=1, columnspan=3, sticky=W, padx=6, pady=2)
        ttk.Radiobutton(
            opt_frame,
            text="Body (use template as base, append document content)",
            variable=self.mode_var, value="body",
        ).grid(row=1, column=1, columnspan=3, sticky=W, padx=6, pady=2)

        ttk.Checkbutton(opt_frame, text="Apply page margins from template",
                        variable=self.apply_margins_var
                        ).grid(row=2, column=0, columnspan=2, sticky=W,
                               padx=6, pady=2)
        ttk.Checkbutton(opt_frame, text="Also export PDF",
                        variable=self.export_pdf_var
                        ).grid(row=2, column=2, sticky=W, padx=6, pady=2)
        ttk.Checkbutton(opt_frame, text="Overwrite existing files",
                        variable=self.overwrite_var
                        ).grid(row=2, column=3, sticky=W, padx=6, pady=2)

        ttk.Checkbutton(
            opt_frame,
            text="Use a single header on every page (ignore template's "
                 "different first-page / odd-even headers)",
            variable=self.single_header_var,
        ).grid(row=3, column=0, columnspan=3, sticky=W, padx=6, pady=2)
        ttk.Checkbutton(opt_frame, text="Strip watermarks from output",
                        variable=self.remove_watermarks_var
                        ).grid(row=3, column=3, sticky=W, padx=6, pady=2)

        ttk.Label(opt_frame, text="Filename suffix:").grid(
            row=4, column=0, sticky=W, padx=6, pady=4)
        ttk.Entry(opt_frame, textvariable=self.suffix_var, width=20).grid(
            row=4, column=1, sticky=W, padx=6, pady=4)
        ttk.Label(opt_frame, text="(e.g. _branded -> doc1_branded.docx)",
                  foreground="#666").grid(row=4, column=2, columnspan=2,
                                          sticky=W, padx=6, pady=4)

        # --- Run + Progress + Log
        run_frame = ttk.Frame(outer)
        run_frame.grid(row=4, column=0, sticky=(N, S, E, W), **pad)
        run_frame.columnconfigure(0, weight=1)
        run_frame.rowconfigure(2, weight=1)

        ctrl = ttk.Frame(run_frame)
        ctrl.grid(row=0, column=0, sticky=(E, W))
        self.run_button = ttk.Button(ctrl, text="Run", command=self._on_run)
        self.run_button.pack(side="left")
        ttk.Button(ctrl, text="Open output folder",
                   command=self._open_output).pack(side="left", padx=(8, 0))
        self.status_label = ttk.Label(ctrl, text="Idle")
        self.status_label.pack(side="right")

        self.progress = ttk.Progressbar(run_frame, mode="determinate")
        self.progress.grid(row=1, column=0, sticky=(E, W), pady=(8, 6))

        self.log = scrolledtext.ScrolledText(run_frame, height=10, wrap="word",
                                             font=("Consolas", 9))
        self.log.grid(row=2, column=0, sticky=(N, S, E, W))
        self.log.configure(state=DISABLED)

    # --------------------------------------------------------- Helpers
    def _log(self, msg: str) -> None:
        self.log.configure(state=NORMAL)
        self.log.insert(END, msg.rstrip() + "\n")
        self.log.see(END)
        self.log.configure(state=DISABLED)

    def _set_running(self, running: bool) -> None:
        self.run_button.configure(state=DISABLED if running else NORMAL)
        self.status_label.configure(text="Running..." if running else "Idle")

    def _refresh_count(self) -> None:
        self.count_label.configure(text=f"{len(self.sources)} documents")

    def _add_paths(self, paths: list[Path]) -> None:
        existing = {p.resolve() for p in self.sources}
        added = 0
        for p in collect_sources(paths):
            if p.resolve() not in existing:
                self.sources.append(p)
                existing.add(p.resolve())
                self.source_list.insert("", END, values=(str(p),))
                added += 1
        self._refresh_count()
        if added:
            self._log(f"Added {added} document(s).")

    # ------------------------------------------------------- Browse handlers
    def _browse_template(self) -> None:
        path = filedialog.askopenfilename(
            title="Select template",
            filetypes=DOCX_FILE_TYPES,
        )
        if path:
            self.template_var.set(path)
            if not self.output_dir_var.get():
                default_out = Path(path).parent / "GDT_Output"
                self.output_dir_var.set(str(default_out))

    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Select source documents",
            filetypes=DOCX_FILE_TYPES,
        )
        if paths:
            self._add_paths([Path(p) for p in paths])

    def _add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select folder of documents")
        if folder:
            self._add_paths([Path(folder)])

    def _remove_selected(self) -> None:
        selected = self.source_list.selection()
        if not selected:
            return
        remove_paths = {
            self.source_list.item(i, "values")[0] for i in selected
        }
        self.sources = [p for p in self.sources if str(p) not in remove_paths]
        for i in selected:
            self.source_list.delete(i)
        self._refresh_count()

    def _clear_sources(self) -> None:
        self.sources.clear()
        for i in self.source_list.get_children():
            self.source_list.delete(i)
        self._refresh_count()

    def _browse_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="Select output folder")
        if folder:
            self.output_dir_var.set(folder)

    def _open_output(self) -> None:
        out = self.output_dir_var.get().strip()
        if not out:
            messagebox.showinfo(APP_TITLE, "No output folder set.")
            return
        p = Path(out)
        p.mkdir(parents=True, exist_ok=True)
        try:
            import os
            os.startfile(str(p))  # type: ignore[attr-defined]
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Cannot open folder:\n{exc}")

    # --------------------------------------------------------- Run job
    def _validate(self) -> MergeOptions | None:
        tpl = self.template_var.get().strip()
        if not tpl or not Path(tpl).is_file():
            messagebox.showerror(APP_TITLE, "Please choose a valid template file.")
            return None
        if Path(tpl).suffix.lower() not in SUPPORTED_INPUT_EXTS:
            messagebox.showerror(APP_TITLE,
                                 "Template must be a Word document (.docx/.doc).")
            return None
        if not self.sources:
            messagebox.showerror(APP_TITLE,
                                 "Please add at least one source document.")
            return None
        out = self.output_dir_var.get().strip()
        if not out:
            messagebox.showerror(APP_TITLE, "Please choose an output folder.")
            return None
        out_path = Path(out)
        try:
            out_path.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            messagebox.showerror(APP_TITLE,
                                 f"Cannot create output folder:\n{exc}")
            return None

        tpl_resolved = Path(tpl).resolve()
        if any(p.resolve() == tpl_resolved for p in self.sources):
            if not messagebox.askyesno(
                APP_TITLE,
                "The template is in the list of source documents.\n"
                "Continue anyway?",
            ):
                return None

        suffix = self.suffix_var.get().strip()
        if suffix and not suffix.startswith(("_", "-", " ")):
            suffix = "_" + suffix

        return MergeOptions(
            template_path=Path(tpl),
            source_paths=list(self.sources),
            output_dir=out_path,
            mode=self.mode_var.get(),
            apply_margins=self.apply_margins_var.get(),
            export_pdf=self.export_pdf_var.get(),
            overwrite=self.overwrite_var.get(),
            output_suffix=suffix,
            single_header_for_all_pages=self.single_header_var.get(),
            remove_watermarks=self.remove_watermarks_var.get(),
        )

    def _on_run(self) -> None:
        if self._worker is not None and self._worker.is_alive():
            return
        opts = self._validate()
        if opts is None:
            return

        self.progress.configure(maximum=len(opts.source_paths), value=0)
        self._set_running(True)
        self._log("=" * 60)
        self._log(f"Template: {opts.template_path}")
        self._log(f"Output:   {opts.output_dir}")
        self._log(f"Mode:     {opts.mode}  "
                  f"margins={opts.apply_margins}  "
                  f"single_header={opts.single_header_for_all_pages}  "
                  f"strip_watermarks={opts.remove_watermarks}  "
                  f"pdf={opts.export_pdf}  "
                  f"overwrite={opts.overwrite}")
        self._log(f"Documents: {len(opts.source_paths)}")
        self._log("-" * 60)

        self._worker = threading.Thread(target=self._run_worker, args=(opts,),
                                        daemon=True)
        self._worker.start()

    def _run_worker(self, opts: MergeOptions) -> None:
        def progress(done: int, total: int, msg: str) -> None:
            self._log_q.put(("progress", (done, total, msg)))

        try:
            results = run_merge(opts, progress=progress)
            self._log_q.put(("done", results))
        except Exception:
            self._log_q.put(("error", traceback.format_exc()))

    def _drain_log_queue(self) -> None:
        try:
            while True:
                kind, payload = self._log_q.get_nowait()
                if kind == "progress":
                    done, total, msg = payload
                    self.progress.configure(value=done, maximum=total)
                    self._log(msg)
                elif kind == "done":
                    results = payload
                    ok = sum(1 for r in results if r.ok)
                    failed = len(results) - ok
                    self._log("-" * 60)
                    self._log(f"Finished. OK: {ok}   Failed: {failed}")
                    self._set_running(False)
                    if failed == 0:
                        messagebox.showinfo(
                            APP_TITLE,
                            f"Done. {ok} document(s) generated.")
                    else:
                        messagebox.showwarning(
                            APP_TITLE,
                            f"Done with errors.\nOK: {ok}\nFailed: {failed}\n"
                            "See the log for details.")
                elif kind == "error":
                    self._log("ERROR:\n" + str(payload))
                    self._set_running(False)
                    messagebox.showerror(APP_TITLE,
                                         "Unexpected error. See log for details.")
        except queue.Empty:
            pass
        self.root.after(80, self._drain_log_queue)


def main() -> int:
    root = Tk()
    try:
        style = ttk.Style()
        if "vista" in style.theme_names():
            style.theme_use("vista")
    except Exception:
        pass
    GDTApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
