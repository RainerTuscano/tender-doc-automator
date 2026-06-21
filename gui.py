"""
gui.py — Tkinter + TkinterDnD2 front-end for file-to-md.

Drop zone:  drag any supported file onto the window.
Pick File:  open a file-picker dialog.
Status bar: shows success path or error message.
"""
import threading
import tkinter as tk
from tkinter import filedialog, font, ttk
from pathlib import Path

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _DND_AVAILABLE = True
except ImportError:
    _DND_AVAILABLE = False

from converter import convert, SUPPORTED_EXTENSIONS
import md_writer


# ── Palette ──────────────────────────────────────────────────────────────────
BG          = "#0f1117"
SURFACE     = "#1a1d27"
SURFACE2    = "#22263a"
ACCENT      = "#6c63ff"
ACCENT_DARK = "#4b44cc"
ACCENT_GLOW = "#8f88ff"
TEXT        = "#e8eaf6"
TEXT_DIM    = "#7b80a0"
SUCCESS     = "#43e97b"
ERROR       = "#ff6b6b"
BORDER      = "#2e3250"
DROP_IDLE   = "#1e2235"
DROP_HOVER  = "#252a45"


def _ext_filter() -> list[tuple[str, str]]:
    exts = " ".join(f"*{e}" for e in SUPPORTED_EXTENSIONS)
    return [("Supported files", exts), ("All files", "*.*")]


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self._build_ui()

    # ── UI construction ───────────────────────────────────────────────────────

    def _build_ui(self):
        self.root.title("file-to-md  ·  Markdown Converter")
        self.root.geometry("620x650")
        self.root.minsize(500, 600)
        self.root.resizable(True, True)
        self.root.configure(bg=BG)
        self.root.rowconfigure(0, weight=1)
        self.root.columnconfigure(0, weight=1)

        # ── header ────────────────────────────────────────────────────────────
        header = tk.Frame(self.root, bg=BG)
        header.pack(fill="x", padx=30, pady=(28, 0))

        title_font  = font.Font(family="Segoe UI", size=22, weight="bold")
        sub_font    = font.Font(family="Segoe UI", size=10)
        label_font  = font.Font(family="Segoe UI", size=10, weight="bold")
        drop_font   = font.Font(family="Segoe UI", size=13)
        status_font = font.Font(family="Segoe UI", size=10)
        btn_font    = font.Font(family="Segoe UI", size=11, weight="bold")
        tag_font    = font.Font(family="Segoe UI", size=8)

        tk.Label(
            header, text="file-to-md", font=title_font,
            fg=ACCENT_GLOW, bg=BG
        ).pack(side="left")

        tk.Label(
            header, text="  Markdown Converter", font=sub_font,
            fg=TEXT_DIM, bg=BG
        ).pack(side="left", pady=(8, 0))

        # ── supported-types pill row ───────────────────────────────────────────
        pills_frame = tk.Frame(self.root, bg=BG)
        pills_frame.pack(fill="x", padx=30, pady=(6, 0))

        types = ["PDF", "DOCX", "XLSX", "XLS", "PPTX", "TXT", "CSV"]
        for t in types:
            pill = tk.Label(
                pills_frame, text=t, font=tag_font,
                bg=SURFACE2, fg=TEXT_DIM,
                padx=7, pady=2, relief="flat"
            )
            pill.pack(side="left", padx=(0, 5))
            _round_corners(pill)

        # ── drop zone ─────────────────────────────────────────────────────────
        self.drop_frame = tk.Frame(
            self.root,
            bg=DROP_IDLE,
            highlightbackground=BORDER,
            highlightthickness=2,
        )
        self.drop_frame.pack(fill="both", expand=True, padx=30, pady=(18, 0), ipady=36)

        # dashed-border canvas overlay
        self.canvas = tk.Canvas(
            self.drop_frame, bg=DROP_IDLE,
            highlightthickness=0, cursor="hand2"
        )
        self.canvas.pack(fill="both", expand=True)

        self.drop_icon   = tk.Label(self.canvas, text="⬇", font=font.Font(family="Segoe UI Emoji", size=34), bg=DROP_IDLE, fg=ACCENT)
        self.drop_label  = tk.Label(self.canvas, text="Drop your file here", font=drop_font, bg=DROP_IDLE, fg=TEXT)
        self.drop_hint   = tk.Label(self.canvas, text="PDF · DOCX · XLSX · PPTX · TXT · CSV", font=sub_font, bg=DROP_IDLE, fg=TEXT_DIM)

        self.drop_icon.place(relx=0.5, rely=0.28, anchor="center")
        self.drop_label.place(relx=0.5, rely=0.52, anchor="center")
        self.drop_hint.place(relx=0.5, rely=0.70, anchor="center")

        # ── drag-and-drop registration ────────────────────────────────────────
        if _DND_AVAILABLE:
            for widget in (self.drop_frame, self.canvas,
                           self.drop_icon, self.drop_label, self.drop_hint):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>",        self._on_drop)
                widget.dnd_bind("<<DragEnter>>",   self._on_drag_enter)
                widget.dnd_bind("<<DragLeave>>",   self._on_drag_leave)

        # ── buttons row ───────────────────────────────────────────────────────
        btn_row = tk.Frame(self.root, bg=BG)
        btn_row.pack(pady=(16, 0))

        self.pick_btn = _PillButton(
            btn_row, text="  Pick File  ",
            font=btn_font,
            bg=ACCENT, fg="white",
            active_bg=ACCENT_DARK,
            command=self._pick_file
        )
        self.pick_btn.pack(side="left", padx=(0, 10))

        self.open_btn = _PillButton(
            btn_row, text="  Open Output Folder  ",
            font=btn_font,
            bg=SURFACE2, fg=TEXT_DIM,
            active_bg=BORDER,
            command=self._open_output
        )
        self.open_btn.pack(side="left")

        # ── status bar ────────────────────────────────────────────────────────
        status_bg = tk.Frame(self.root, bg=SURFACE, height=44)
        status_bg.pack(fill="x", padx=30, pady=(14, 20))
        status_bg.pack_propagate(False)

        self.status_var = tk.StringVar(value="Ready — drop a file or click Pick File")
        self.status_lbl = tk.Label(
            status_bg,
            textvariable=self.status_var,
            font=status_font,
            bg=SURFACE, fg=TEXT_DIM,
            anchor="w", padx=14
        )
        self.status_lbl.pack(fill="both", expand=True)

        # ── progress bar (indeterminate, hidden until conversion runs) ────────
        self.progress_bar = ttk.Progressbar(
            self.root, mode="indeterminate", length=400
        )
        # Not packed yet — shown/hidden dynamically

        # ── progress indicator (spinner dots) ─────────────────────────────────
        self._spinner_idx = 0
        self._spinner_id  = None
        self._timeout_id  = None

    # ── drag-and-drop callbacks ───────────────────────────────────────────────

    def _on_drag_enter(self, event):
        self._set_drop_color(DROP_HOVER, ACCENT)

    def _on_drag_leave(self, event):
        self._set_drop_color(DROP_IDLE, BORDER)

    def _on_drop(self, event):
        self._set_drop_color(DROP_IDLE, BORDER)
        raw = event.data.strip()
        # TkinterDnD wraps paths with spaces in braces
        if raw.startswith("{") and raw.endswith("}"):
            raw = raw[1:-1]
        # Take only the first file if multiple were dropped
        path = raw.split("} {")[0].strip("{}")
        self._process(path)

    def _set_drop_color(self, bg: str, border: str):
        for w in (self.drop_frame, self.canvas,
                  self.drop_icon, self.drop_label, self.drop_hint):
            try:
                w.configure(bg=bg)
            except Exception:
                pass
        self.drop_frame.configure(highlightbackground=border)

    # ── file picker ───────────────────────────────────────────────────────────

    def _pick_file(self):
        path = filedialog.askopenfilename(
            title="Choose a file to convert",
            filetypes=[
                ("Supported files", "*.pdf *.docx *.xlsx *.xls *.pptx *.txt *.csv"),
                ("All files", "*.*"),
            ]
        )
        if path:
            self._process(path)

    # ── open output folder ────────────────────────────────────────────────────

    def _open_output(self):
        import subprocess, os
        out = md_writer.OUTPUT_DIR
        out.mkdir(exist_ok=True)
        subprocess.Popen(f'explorer "{out}"', shell=True)

    # ── conversion logic ──────────────────────────────────────────────────────

    def _process(self, path: str):
        self._set_status(f"Converting  {Path(path).name} …", TEXT_DIM)
        self._start_spinner()
        self._start_progress()
        self.pick_btn.configure(state="disabled")

        self._conversion_done = False
        thread = threading.Thread(target=self._run_conversion,
                                  args=(path,), daemon=True)
        thread.start()

        # 120-second timeout watchdog
        self._timeout_id = self.root.after(
            120_000, self._on_timeout
        )

    def _run_conversion(self, path: str):
        try:
            md_content = convert(path)
            out_path   = md_writer.save(md_content, path)
            msg = f"✔  Saved to  output/{out_path.name}"
            self._conversion_done = True
            self.root.after(0, self._on_success, msg)
        except Exception as exc:
            self._conversion_done = True
            self.root.after(0, self._on_error, str(exc))

    def _on_success(self, msg: str):
        self._cancel_timeout()
        self._stop_spinner()
        self._stop_progress()
        self._set_status(msg, SUCCESS)
        self.pick_btn.configure(state="normal")
        # brief green flash on the drop zone
        self._flash_drop(SUCCESS, 300)

    def _on_error(self, msg: str):
        self._cancel_timeout()
        self._stop_spinner()
        self._stop_progress()
        self._flash_drop(ERROR, 400)
        self._set_status(f"✖  Error: {msg}", ERROR)
        self.pick_btn.configure(state="normal")
        print(f"[ERROR] {msg}")

    def _on_timeout(self):
        if not getattr(self, "_conversion_done", True):
            self._conversion_done = True
            self._on_error("Conversion timed out — file may be too large or complex.")

    def _set_status(self, text: str, color: str):
        self.status_var.set(text)
        self.status_lbl.configure(fg=color)

    def _flash_drop(self, color: str, ms: int):
        self._set_drop_color(color, color)
        self.root.after(ms, lambda: self._set_drop_color(DROP_IDLE, BORDER))

    # ── progress bar ──────────────────────────────────────────────────────────

    def _start_progress(self):
        self.progress_bar.pack(pady=(0, 12))
        self.progress_bar.start(12)  # step every 12 ms

    def _stop_progress(self):
        self.progress_bar.stop()
        self.progress_bar.pack_forget()

    # ── timeout watchdog ──────────────────────────────────────────────────────

    def _cancel_timeout(self):
        if self._timeout_id:
            self.root.after_cancel(self._timeout_id)
            self._timeout_id = None

    # ── spinner ───────────────────────────────────────────────────────────────

    _FRAMES = ["⠋", "⠙", "⠹", "⠸", "⠼", "⠴", "⠦", "⠧", "⠇", "⠏"]

    def _start_spinner(self):
        self._spinner_idx = 0
        self._tick_spinner()

    def _tick_spinner(self):
        current = self.status_var.get()
        # Replace first char if it's a spinner frame
        base = current.lstrip("".join(self._FRAMES)).lstrip()
        frame = self._FRAMES[self._spinner_idx % len(self._FRAMES)]
        self.status_var.set(f"{frame}  {base}")
        self._spinner_idx += 1
        self._spinner_id = self.root.after(80, self._tick_spinner)

    def _stop_spinner(self):
        if self._spinner_id:
            self.root.after_cancel(self._spinner_id)
            self._spinner_id = None


# ── Helper widgets ────────────────────────────────────────────────────────────

class _PillButton(tk.Label):
    """A clickable Label that looks like a pill button."""

    def __init__(self, parent, text, font, bg, fg, active_bg, command, **kw):
        super().__init__(
            parent, text=text, font=font,
            bg=bg, fg=fg,
            padx=18, pady=10,
            cursor="hand2",
            **kw
        )
        self._bg       = bg
        self._active   = active_bg
        self._cmd      = command
        self._disabled = False

        self.bind("<Enter>",           self._on_enter)
        self.bind("<Leave>",           self._on_leave)
        self.bind("<ButtonRelease-1>", self._on_click)

    def _on_enter(self, _):
        if not self._disabled:
            self.configure(bg=self._active)

    def _on_leave(self, _):
        if not self._disabled:
            self.configure(bg=self._bg)

    def _on_click(self, _):
        if not self._disabled:
            self._cmd()

    def configure(self, **kw):
        if "state" in kw:
            state = kw.pop("state")
            self._disabled = (state == "disabled")
            super().configure(fg=TEXT_DIM if self._disabled else self.cget("fg"))
        super().configure(**kw)


def _round_corners(widget):
    """No-op — Tkinter doesn't support border-radius; kept for future upgrade."""
    pass


# ── Entry point (called from main.py) ────────────────────────────────────────

def run():
    if _DND_AVAILABLE:
        root = TkinterDnD.Tk()
    else:
        root = tk.Tk()

    root.configure(bg=BG)

    # App icon (best-effort)
    try:
        root.iconbitmap(default="")
    except Exception:
        pass

    app = App(root)
    root.mainloop()
