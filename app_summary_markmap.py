"""
app_summary_markmap.py — Tkinter GUI for generating Markmap mind maps from documents.

Accepts multiple documents (.pdf, .xlsx, .xls, .docx), shows live chunking progress,
produces .md + .html mind map files via markmap-cli.

Usage:
    python app_summary_markmap.py
"""

import os
import queue
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk

from langchain_core.messages import HumanMessage
from langchain_ollama import ChatOllama

from summary_markmap import (
    CHUNK_SIZE,
    CHUNK_SUMMARY_PROMPT,
    MINDMAP_PROMPT,
    extract_text,
    merge_into_chunks,
    postprocess,
)


class MindMapApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Document Mind Map Generator")
        self.root.geometry("860x720")
        self.root.resizable(True, True)

        self._q: queue.Queue = queue.Queue()
        self._worker: threading.Thread | None = None
        self._cancel = threading.Event()

        self._build_ui()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self):
        # ── Configuration ──────────────────────────────────────────────
        cfg = ttk.LabelFrame(self.root, text="Configuration", padding=8)
        cfg.pack(fill=tk.X, padx=8, pady=(8, 4))

        # Model row
        model_row = ttk.Frame(cfg)
        model_row.pack(fill=tk.X, pady=2)
        ttk.Label(model_row, text="Model:").pack(side=tk.LEFT, padx=(0, 4))
        self.model_var = tk.StringVar(value="llama3.1:8b")
        ttk.Entry(model_row, textvariable=self.model_var, width=26).pack(side=tk.LEFT)

        # Output dir row
        out_row = ttk.Frame(cfg)
        out_row.pack(fill=tk.X, pady=2)
        ttk.Label(out_row, text="Output Dir:").pack(side=tk.LEFT, padx=(0, 4))
        self.outdir_var = tk.StringVar(value="")
        ttk.Entry(out_row, textvariable=self.outdir_var, width=55).pack(
            side=tk.LEFT, padx=(0, 4), fill=tk.X, expand=True
        )
        ttk.Button(out_row, text="Browse", command=self._browse_outdir).pack(side=tk.LEFT)
        ttk.Label(out_row, text="(leave blank = same dir as each file)", foreground="gray").pack(
            side=tk.LEFT, padx=(6, 0)
        )

        # ── Documents ──────────────────────────────────────────────────
        docs_frame = ttk.LabelFrame(self.root, text="Documents", padding=8)
        docs_frame.pack(fill=tk.BOTH, expand=False, padx=8, pady=4)

        list_row = ttk.Frame(docs_frame)
        list_row.pack(fill=tk.BOTH, expand=True)

        # Listbox + scrollbar
        list_box_frame = ttk.Frame(list_row)
        list_box_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb = ttk.Scrollbar(list_box_frame)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.files_lb = tk.Listbox(
            list_box_frame,
            height=7,
            yscrollcommand=sb.set,
            selectmode=tk.EXTENDED,
            activestyle="dotbox",
        )
        self.files_lb.pack(fill=tk.BOTH, expand=True)
        sb.config(command=self.files_lb.yview)

        # Buttons to the right
        btn_col = ttk.Frame(list_row)
        btn_col.pack(side=tk.LEFT, padx=(6, 0), anchor=tk.N)
        ttk.Button(btn_col, text="Add Files", width=16, command=self._add_files).pack(pady=2)
        ttk.Button(btn_col, text="Remove Selected", width=16, command=self._remove_selected).pack(pady=2)
        ttk.Button(btn_col, text="Clear All", width=16, command=self._clear_files).pack(pady=2)

        # ── Action buttons ─────────────────────────────────────────────
        action_frame = ttk.Frame(self.root)
        action_frame.pack(fill=tk.X, padx=8, pady=4)
        self.gen_btn = ttk.Button(
            action_frame, text="Generate Mind Maps", command=self._start_generation
        )
        self.gen_btn.pack(side=tk.LEFT, padx=(0, 6))
        self.cancel_btn = ttk.Button(
            action_frame, text="Cancel", command=self._cancel_generation, state=tk.DISABLED
        )
        self.cancel_btn.pack(side=tk.LEFT)

        # ── Progress log ───────────────────────────────────────────────
        log_frame = ttk.LabelFrame(self.root, text="Progress Log", padding=8)
        log_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        self.log = scrolledtext.ScrolledText(
            log_frame,
            state=tk.DISABLED,
            wrap=tk.WORD,
            bg="#1e1e1e",
            fg="#d4d4d4",
            font=("Consolas", 9),
            insertbackground="white",
        )
        self.log.pack(fill=tk.BOTH, expand=True)

        # Colour tags
        self.log.tag_config("header",  foreground="#dcdcaa", font=("Consolas", 9, "bold"))
        self.log.tag_config("info",    foreground="#9cdcfe")
        self.log.tag_config("success", foreground="#4ec9b0")
        self.log.tag_config("warn",    foreground="#ce9178")
        self.log.tag_config("error",   foreground="#f44747")

        # ── Status bar ─────────────────────────────────────────────────
        status_bar = ttk.Frame(self.root)
        status_bar.pack(fill=tk.X, padx=8, pady=(0, 6))
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(status_bar, textvariable=self.status_var, anchor=tk.W).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        ttk.Button(status_bar, text="Clear Log", command=self._clear_log).pack(side=tk.RIGHT)

    # ------------------------------------------------------------------
    # File management
    # ------------------------------------------------------------------

    def _browse_outdir(self):
        d = filedialog.askdirectory(title="Select Output Directory")
        if d:
            self.outdir_var.set(d)

    def _add_files(self):
        paths = filedialog.askopenfilenames(
            title="Select Documents",
            filetypes=[
                ("Supported documents", "*.pdf *.xlsx *.xls *.docx"),
                ("PDF files", "*.pdf"),
                ("Excel files", "*.xlsx *.xls"),
                ("Word files", "*.docx"),
                ("All files", "*.*"),
            ],
        )
        existing = set(self.files_lb.get(0, tk.END))
        for p in paths:
            if p not in existing:
                self.files_lb.insert(tk.END, p)

    def _remove_selected(self):
        for i in reversed(self.files_lb.curselection()):
            self.files_lb.delete(i)

    def _clear_files(self):
        self.files_lb.delete(0, tk.END)

    # ------------------------------------------------------------------
    # Log helpers
    # ------------------------------------------------------------------

    def _log(self, text: str, tag: str = "info"):
        self.log.config(state=tk.NORMAL)
        self.log.insert(tk.END, text + "\n", tag)
        self.log.see(tk.END)
        self.log.config(state=tk.DISABLED)

    def _clear_log(self):
        self.log.config(state=tk.NORMAL)
        self.log.delete(1.0, tk.END)
        self.log.config(state=tk.DISABLED)

    def _set_status(self, text: str):
        self.status_var.set(text)

    # ------------------------------------------------------------------
    # Generation control
    # ------------------------------------------------------------------

    def _start_generation(self):
        files = list(self.files_lb.get(0, tk.END))
        if not files:
            messagebox.showwarning("No files", "Please add at least one document.")
            return

        model = self.model_var.get().strip()
        if not model:
            messagebox.showwarning("No model", "Please enter a model name.")
            return

        outdir = self.outdir_var.get().strip()
        if outdir and not os.path.isdir(outdir):
            messagebox.showerror("Bad output dir", f"Directory does not exist:\n{outdir}")
            return

        self._cancel.clear()
        self.gen_btn.config(state=tk.DISABLED)
        self.cancel_btn.config(state=tk.NORMAL)

        self._worker = threading.Thread(
            target=self._worker_thread,
            args=(files, model, outdir or None),
            daemon=True,
        )
        self._worker.start()
        self.root.after(100, self._poll_queue)

    def _cancel_generation(self):
        self._cancel.set()
        self._set_status("Cancelling — waiting for current LLM call to finish...")

    def _poll_queue(self):
        """Drain the queue and update the UI; reschedule itself until 'done' arrives."""
        try:
            while True:
                msg = self._q.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self._log(msg[1], msg[2] if len(msg) > 2 else "info")
                elif kind == "status":
                    self._set_status(msg[1])
                elif kind == "done":
                    self.gen_btn.config(state=tk.NORMAL)
                    self.cancel_btn.config(state=tk.DISABLED)
                    self._set_status("Done")
                    return  # stop rescheduling
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    # ------------------------------------------------------------------
    # Worker thread — runs entirely off the main thread
    # ------------------------------------------------------------------

    def _worker_thread(self, files: list[str], model_name: str, outdir: str | None):
        q = self._q
        llm = ChatOllama(model=model_name, num_ctx=16384)
        total = len(files)

        for file_idx, file_path in enumerate(files, 1):
            if self._cancel.is_set():
                q.put(("log", "Cancelled by user.", "warn"))
                break

            filename = os.path.basename(file_path)
            stem = os.path.splitext(filename)[0]

            # Determine output paths
            base_dir = outdir if outdir else os.path.dirname(os.path.abspath(file_path))
            md_path   = os.path.join(base_dir, stem + "_mindmap.md")
            html_path = os.path.join(base_dir, stem + "_mindmap.html")

            q.put(("log", "", "info"))
            q.put(("log", f"{'─' * 60}", "header"))
            q.put(("log", f"  [{file_idx}/{total}]  {filename}", "header"))
            q.put(("log", f"{'─' * 60}", "header"))
            q.put(("status", f"Processing {filename}  ({file_idx} of {total})"))

            try:
                # ── Step 1: Extract text ───────────────────────────────
                q.put(("log", f"  Extracting text...", "info"))
                raw_chunks = extract_text(file_path)

                if not raw_chunks:
                    q.put(("log", "  No extractable content found. Skipping.", "warn"))
                    continue

                total_chars = sum(len(c) for c in raw_chunks)
                q.put((
                    "log",
                    f"  {total_chars:,} chars across {len(raw_chunks)} section(s).",
                    "info",
                ))

                if self._cancel.is_set():
                    q.put(("log", "Cancelled.", "warn"))
                    break

                # ── Step 2: Summarise ──────────────────────────────────
                if total_chars <= CHUNK_SIZE:
                    q.put(("log", "  Mode: single-shot (document fits in one pass)", "info"))
                    q.put(("status", f"[{file_idx}/{total}] {filename} — generating mind map..."))
                    content = "\n\n".join(raw_chunks)
                    mindmap_md = self._llm_call(llm, MINDMAP_PROMPT.format(content=content))

                else:
                    chunks = merge_into_chunks(raw_chunks)
                    n = len(chunks)
                    q.put(("log", f"  Mode: map-reduce  ({n} chunks)", "info"))

                    summaries = []
                    for i, chunk in enumerate(chunks, 1):
                        if self._cancel.is_set():
                            break
                        q.put((
                            "log",
                            f"  [{filename}]  chunk {i}/{n}  ({len(chunk):,} chars) → summarising...",
                            "info",
                        ))
                        q.put(("status", f"[{file_idx}/{total}] {filename} — chunk {i} of {n}"))
                        summaries.append(
                            self._llm_call(llm, CHUNK_SUMMARY_PROMPT.format(chunk=chunk))
                        )

                    if self._cancel.is_set():
                        q.put(("log", "Cancelled.", "warn"))
                        break

                    q.put(("log", f"  [{filename}]  building final mind map from {len(summaries)} summaries...", "info"))
                    q.put(("status", f"[{file_idx}/{total}] {filename} — building mind map..."))
                    combined = "\n\n".join(summaries)
                    mindmap_md = self._llm_call(llm, MINDMAP_PROMPT.format(content=combined))

                # ── Step 3: Post-process and save .md ─────────────────
                mindmap_md = postprocess(mindmap_md, file_path)
                with open(md_path, "w", encoding="utf-8") as fh:
                    fh.write(mindmap_md)
                q.put(("log", f"  Saved markdown:  {md_path}", "success"))

                # ── Step 4: Run markmap-cli → .html ───────────────────
                q.put(("log", f"  Running markmap-cli → {html_path}", "info"))
                q.put(("status", f"[{file_idx}/{total}] {filename} — generating HTML..."))

                result = subprocess.run(
                    f'npx markmap-cli "{md_path}" --output "{html_path}"',
                    capture_output=True,
                    text=True,
                    shell=True,
                )
                if result.returncode == 0:
                    q.put(("log", f"  Saved HTML:      {html_path}", "success"))
                else:
                    err = (result.stderr or result.stdout).strip()
                    q.put(("log", f"  markmap-cli failed (exit {result.returncode}):", "error"))
                    q.put(("log", f"  {err}", "error"))

            except Exception as exc:
                q.put(("log", f"  ERROR: {exc}", "error"))
                continue

        q.put(("log", "", "info"))
        if self._cancel.is_set():
            q.put(("log", "Processing cancelled.", "warn"))
        else:
            q.put(("log", "All documents processed.", "success"))
        q.put(("done",))

    @staticmethod
    def _llm_call(llm: ChatOllama, prompt: str) -> str:
        return llm.invoke([HumanMessage(content=prompt)]).content


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    root = tk.Tk()
    app = MindMapApp(root)
    root.mainloop()
