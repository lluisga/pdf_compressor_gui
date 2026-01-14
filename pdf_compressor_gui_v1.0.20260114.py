"""
Download & install: https://ghostscript.com/releases/gsdnld.html
Run the app
python pdf_compressor_gui.py
 """

import os
import shutil
import subprocess
import threading
import queue
import time
import tempfile
import tkinter as tk
from tkinter import filedialog, ttk, messagebox

# ------------------------ Ghostscript utils ------------------------

def find_ghostscript():
    """
    Try to locate Ghostscript executable across platforms.
    Returns the executable path or None if not found.
    """
    candidates = ["gswin64c", "gswin32c", "gs"]  # Windows 64/32, then Linux/macOS
    for name in candidates:
        path = shutil.which(name)
        if path:
            return path
    return None

def build_gs_command(gs_path, input_file, output_file, quality):
    """
    Build the Ghostscript command for PDF compression.
    """
    return [
        gs_path,
        "-sDEVICE=pdfwrite",
        "-dCompatibilityLevel=1.4",
        f"-dPDFSETTINGS={quality}",  # /screen | /ebook | /printer | /prepress | /default
        "-dNOPAUSE",
        "-dBATCH",
        "-dQUIET",
        f"-sOutputFile={output_file}",
        input_file
    ]

# ----------------------- Cross-platform helpers --------------------

def open_in_explorer(path: str):
    """Open a folder in the OS file explorer."""
    if not path:
        return
    try:
        if os.name == "nt":  # Windows
            os.startfile(path)
        elif sys.platform == "darwin":  # macOS
            subprocess.Popen(["open", path])
        else:  # Linux and others
            subprocess.Popen(["xdg-open", path])
    except Exception as e:
        messagebox.showerror("Open Folder", f"Could not open folder:\n{path}\n\n{e}")

def format_duration(seconds: float) -> str:
    """Format seconds as H:MM:SS."""
    seconds = max(0, int(seconds))
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h > 0:
        return f"{h}:{m:02d}:{s:02d}"
    return f"{m}:{s:02d}"

# ----------------------------- GUI App -----------------------------

class PDFCompressorApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF Batch Compressor")
        self.geometry("800x600")
        self.resizable(False, False)

        self.queue = queue.Queue()
        self.worker_thread = None
        self.cancel_event = threading.Event()
        self.gs_path = None
        self.start_time = None

        self._build_ui()
        self.after(100, self._process_queue)  # periodic queue processing

    # ------------------------- UI Layout -------------------------

    def _build_ui(self):
        title = tk.Label(self, text="PDF Batch Compressor", font=("Segoe UI", 16, "bold"))
        title.pack(pady=10)

        form = tk.Frame(self)
        form.pack(padx=12, pady=4, fill="x")

        # Variables
        self.source_var = tk.StringVar()
        self.target_var = tk.StringVar()
        self.quality_var = tk.StringVar(value="/ebook")
        self.skip_existing_var = tk.BooleanVar(value=True)
        self.copy_original_if_not_smaller_var = tk.BooleanVar(value=True)

        # Source
        tk.Label(form, text="Source folder:").grid(row=0, column=0, sticky="w", pady=4)
        tk.Entry(form, textvariable=self.source_var, width=70).grid(row=0, column=1, padx=6)
        tk.Button(form, text="Browse…", command=self._pick_source).grid(row=0, column=2, padx=(4, 0))

        # Target
        tk.Label(form, text="Output folder:").grid(row=1, column=0, sticky="w", pady=4)
        tk.Entry(form, textvariable=self.target_var, width=70).grid(row=1, column=1, padx=6)
        target_btns = tk.Frame(form)
        target_btns.grid(row=1, column=2, sticky="w")
        tk.Button(target_btns, text="Browse…", command=self._pick_target).pack(side="left", padx=(0, 4))
        self.open_btn = tk.Button(target_btns, text="Open", command=self._open_output, state="disabled")
        self.open_btn.pack(side="left")

        # Quality
        tk.Label(form, text="Compression level:").grid(row=2, column=0, sticky="w", pady=(6, 4))
        quality_combo = ttk.Combobox(
            form,
            textvariable=self.quality_var,
            values=["/screen", "/ebook", "/printer", "/prepress", "/default"],
            state="readonly",
            width=20
        )
        quality_combo.grid(row=2, column=1, sticky="w", padx=6, pady=(6, 4))

        # Options
        opts = tk.Frame(self)
        opts.pack(padx=12, pady=(0, 6), anchor="w")
        ttk.Checkbutton(
            opts,
            text="Skip file if output already exists",
            variable=self.skip_existing_var
        ).pack(anchor="w")
        ttk.Checkbutton(
            opts,
            text="If compressed is NOT smaller, copy original into output",
            variable=self.copy_original_if_not_smaller_var
        ).pack(anchor="w")

        # Buttons
        btns = tk.Frame(self)
        btns.pack(pady=6)
        self.start_btn = tk.Button(btns, text="Start Compression", width=20, bg="#2563EB", fg="white",
                                   command=self._start)
        self.start_btn.grid(row=0, column=0, padx=6)
        self.cancel_btn = tk.Button(btns, text="Cancel", width=12, state="disabled",
                                    command=self._cancel)
        self.cancel_btn.grid(row=0, column=1, padx=6)

        # Progress area
        prog_frame = tk.Frame(self)
        prog_frame.pack(padx=12, fill="x")
        self.progress = ttk.Progressbar(prog_frame, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", pady=(4, 2))
        self.progress_label = tk.Label(prog_frame, text="Ready")
        self.progress_label.pack(anchor="w")
        self.stats_label = tk.Label(prog_frame, text="")
        self.stats_label.pack(anchor="w")

        # Log area
        log_frame = tk.Frame(self)
        log_frame.pack(padx=12, pady=8, fill="both", expand=True)
        self.log_box = tk.Text(log_frame, height=18, wrap="word")
        self.log_box.pack(side="left", fill="both", expand=True)
        scroll = tk.Scrollbar(log_frame, command=self.log_box.yview)
        scroll.pack(side="right", fill="y")
        self.log_box.configure(yscrollcommand=scroll.set)

        # Footer
        footer = tk.Label(self, text="Outputs always go to the selected folder. Powered by Ghostscript.", fg="#6B7280")
        footer.pack(pady=(2, 8))

        # Watch output path to enable/disable 'Open' button
        self.target_var.trace_add("write", lambda *args: self._update_open_btn())

    # ------------------------- UI Helpers -------------------------

    def _pick_source(self):
        folder = filedialog.askdirectory()
        if folder:
            self.source_var.set(folder)

    def _pick_target(self):
        folder = filedialog.askdirectory()
        if folder:
            self.target_var.set(folder)

    def _open_output(self):
        path = self.target_var.get().strip('"')
        if os.path.isdir(path):
            open_in_explorer(path)

    def _update_open_btn(self):
        path = self.target_var.get().strip('"')
        self.open_btn.config(state="normal" if path else "disabled")

    def _log(self, text):
        self.log_box.insert(tk.END, text + "\n")
        self.log_box.see(tk.END)

    def _set_status(self, text):
        self.progress_label.config(text=text)

    def _set_stats(self, text):
        self.stats_label.config(text=text)

    def _toggle_controls(self, running: bool):
        self.start_btn.config(state="disabled" if running else "normal")
        self.cancel_btn.config(state="normal" if running else "disabled")
        # Disable Open button while running to avoid race conditions
        self.open_btn.config(state="disabled" if running else ("normal" if self.target_var.get() else "disabled"))

    # ------------------------- Workflow ---------------------------

    def _start(self):
        source = self.source_var.get().strip('"')
        target = self.target_var.get().strip('"')
        quality = self.quality_var.get()

        # Validate inputs
        if not source or not os.path.isdir(source):
            messagebox.showerror("Error", "Please select a valid source folder.")
            return
        if not target:
            messagebox.showerror("Error", "Please select a valid output folder.")
            return
        if os.path.abspath(source) == os.path.abspath(target):
            messagebox.showerror("Error", "Output folder must be different from the source folder.")
            return
        os.makedirs(target, exist_ok=True)

        # Find Ghostscript
        self.gs_path = find_ghostscript()
        if not self.gs_path:
            messagebox.showerror(
                "Ghostscript not found",
                "Ghostscript executable was not found on your system.\n\n"
                "Install it from https://ghostscript.com/releases/ and then try again.\n\n"
                "On Windows it is usually 'gswin64c.exe', on macOS/Linux it's 'gs'."
            )
            return

        # Build list of PDFs first (so we can size the progress bar and ETA)
        pdfs = []
        for root, _, files in os.walk(source):
            for f in files:
                if f.lower().endswith(".pdf"):
                    src = os.path.join(root, f)
                    rel = os.path.relpath(root, source)
                    out_dir = os.path.join(target, rel)
                    out_file = os.path.join(out_dir, f)
                    pdfs.append((src, out_dir, out_file))

        if not pdfs:
            messagebox.showinfo("No PDFs found", "No PDF files were found in the selected source folder.")
            return

        # Reset UI
        self.log_box.delete("1.0", tk.END)
        self.progress.config(value=0, maximum=len(pdfs))
        self._set_status(f"Queued {len(pdfs)} file(s).")
        self._set_stats("")
        self._toggle_controls(running=True)
        self.cancel_event.clear()
        self.start_time = time.time()

        # Start worker thread
        self.worker_thread = threading.Thread(
            target=self._worker,
            args=(pdfs, quality, self.skip_existing_var.get(), self.copy_original_if_not_smaller_var.get()),
            daemon=True
        )
        self.worker_thread.start()

    def _cancel(self):
        if self.worker_thread and self.worker_thread.is_alive():
            self.cancel_event.set()
            self._set_status("Cancelling…")
            self._log("⚠️ Cancel requested by user.")

    # Worker runs in background thread
    def _worker(self, pdfs, quality, skip_existing, copy_original_if_not_smaller):
        completed = 0
        compressed_ok = 0
        copied_original = 0
        skipped = 0
        failed = 0

        for src, out_dir, out_file in pdfs:
            if self.cancel_event.is_set():
                break

            # Skip logic for existing output
            if skip_existing and os.path.exists(out_file):
                skipped += 1
                self.queue.put(("log", f"⏭️  Skipping (exists): {src}"))
                self.queue.put(("progress", 1))
                # Also update ETA/stats
                self.queue.put(("stats", (len(pdfs), completed + 1, time.time() - self.start_time)))
                completed += 1
                continue

            # Ensure target dir exists
            try:
                os.makedirs(out_dir, exist_ok=True)
            except Exception as e:
                failed += 1
                self.queue.put(("log", f"❌ Failed to create directory: {out_dir} | {e}"))
                self.queue.put(("progress", 1))
                self.queue.put(("stats", (len(pdfs), completed + 1, time.time() - self.start_time)))
                completed += 1
                continue

            self.queue.put(("log", f"📄 Compressing: {src}"))
            # Create a temp file for Ghostscript output
            tmp_fd, tmp_path = tempfile.mkstemp(suffix=".pdf")
            os.close(tmp_fd)  # We'll let Ghostscript write to it
            cmd = build_gs_command(self.gs_path, src, tmp_path, quality)

            try:
                # Run Ghostscript
                result = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
                if result.returncode == 0 and os.path.exists(tmp_path):
                    try:
                        orig_size = os.path.getsize(src)
                        comp_size = os.path.getsize(tmp_path)

                        if comp_size < orig_size:
                            # Use compressed
                            shutil.move(tmp_path, out_file)
                            compressed_ok += 1
                            self.queue.put(("log", f"✅ Compressed (↓ {orig_size - comp_size:,} bytes): {out_file}"))
                        else:
                            # Not smaller
                            os.remove(tmp_path)
                            if copy_original_if_not_smaller:
                                shutil.copy2(src, out_file)
                                copied_original += 1
                                self.queue.put(("log", f"➡️  Copied original (not smaller): {out_file}"))
                            else:
                                skipped += 1
                                self.queue.put(("log", f"⏭️  Skipped (not smaller): {src}"))
                    except Exception as e:
                        failed += 1
                        self.queue.put(("log", f"❌ Post-process error: {src}\n    {e}"))
                        # Clean tmp if exists
                        try:
                            if os.path.exists(tmp_path):
                                os.remove(tmp_path)
                        except Exception:
                            pass
                else:
                    failed += 1
                    err = (result.stderr or b"").decode(errors="ignore").strip()
                    self.queue.put(("log", f"❌ Ghostscript error on: {src}\n    {err}"))
                    try:
                        if os.path.exists(tmp_path):
                            os.remove(tmp_path)
                    except Exception:
                        pass

            except Exception as e:
                failed += 1
                self.queue.put(("log", f"❌ Exception on: {src}\n    {e}"))
                try:
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)
                except Exception:
                    pass

            completed += 1
            self.queue.put(("progress", 1))
            self.queue.put(("stats", (len(pdfs), completed, time.time() - self.start_time)))

            if self.cancel_event.is_set():
                break

        # Final summary
        cancelled = self.cancel_event.is_set()
        self.queue.put((
            "done",
            {
                "total": len(pdfs),
                "completed": completed,
                "compressed_ok": compressed_ok,
                "copied_original": copied_original,
                "skipped": skipped,
                "failed": failed,
                "cancelled": cancelled
            }
        ))

    # Process messages from worker thread safely in the UI thread
    def _process_queue(self):
        try:
            while True:
                kind, payload = self.queue.get_nowait()
                if kind == "log":
                    self._log(payload)
                elif kind == "progress":
                    self.progress.step(payload)
                    val = int(self.progress["value"])
                    maxv = int(self.progress["maximum"])
                    pct = int((val / maxv) * 100) if maxv else 0
                    self._set_status(f"Progress: {val}/{maxv} ({pct}%)")
                elif kind == "stats":
                    total, done, elapsed = payload
                    # ETA based on overall average duration per file
                    if done > 0:
                        avg_per_file = elapsed / done
                        remaining = max(0.0, (total - done) * avg_per_file)
                        speed = (done / elapsed) * 60.0 if elapsed > 0 else 0.0  # files/min
                        self._set_stats(
                            f"Elapsed: {format_duration(elapsed)} | "
                            f"Remaining: {format_duration(remaining)} | "
                            f"Speed: {speed:.1f} files/min"
                        )
                    else:
                        self._set_stats("Elapsed: 0:00 | Remaining: — | Speed: —")
                elif kind == "done":
                    self._finalize(payload)
        except queue.Empty:
            pass
        finally:
            self.after(100, self._process_queue)

    def _finalize(self, summary):
        self._toggle_controls(running=False)
        if summary["cancelled"]:
            self._set_status("Cancelled by user.")
            self._log("\n⚠️ Operation cancelled.")
            messagebox.showinfo(
                "Cancelled",
                f"Operation cancelled.\n\n"
                f"Total queued: {summary['total']}\n"
                f"Processed:    {summary['completed']}\n"
                f"Compressed:   {summary['compressed_ok']}\n"
                f"Copied orig.: {summary['copied_original']}\n"
                f"Skipped:      {summary['skipped']}\n"
                f"Failed:       {summary['failed']}"
            )
        else:
            self._set_status("Completed.")
            self._log(
                f"\n✅ Completed.\n"
                f"Compressed: {summary['compressed_ok']} | "
                f"Copied original: {summary['copied_original']} | "
                f"Skipped: {summary['skipped']} | "
                f"Failed: {summary['failed']}"
            )
            messagebox.showinfo(
                "Done",
                f"All tasks complete.\n\n"
                f"Total files:   {summary['total']}\n"
                f"Compressed:    {summary['compressed_ok']}\n"
                f"Copied orig.:  {summary['copied_original']}\n"
                f"Skipped:       {summary['skipped']}\n"
                f"Failed:        {summary['failed']}"
            )

# ---------------------------- Entry -------------------------------

if __name__ == "__main__":
    # Ensure sys is available for macOS detection in open_in_explorer
    import sys  # noqa: F401
    app = PDFCompressorApp()
    app.mainloop()