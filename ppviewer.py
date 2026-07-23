"""PPViewer - a small .pptx viewer that reads the speaker notes aloud.

Deliberately plain Win95-era Tkinter. Run:  python ppviewer.py [file.pptx]
"""

import json
import os
import sys
import threading
import time
import tkinter as tk
from collections import OrderedDict
from tkinter import filedialog, messagebox

from PIL import Image, ImageTk

import paths
import render
import speech
import voices

# -- palette / metrics ----------------------------------------------------
# Same raised/sunken Win95 bones, lighter and roomier: the old #c0c0c0
# battleship gray plus 8pt MS Sans Serif read as harsh at modern resolutions.
BG = "#ececea"              # window / toolbar / panel background
BG_DARK = "#8d8d88"         # matte behind the slide
TROUGH = "#cfcfcb"          # slider troughs
BORDER = "#a8a8a3"
WHITE = "#ffffff"
SEL_BG = "#000080"          # unchanged: also the spoken-word highlight
SEL_FG = "#ffffff"
UI_FONT = ("Segoe UI", 9)
UI_FONT_B = ("Segoe UI", 9, "bold")
MONO_FONT = ("Consolas", 10)
# The transcript is prose to be read aloud, so it gets a proportional face,
# double spacing and page margins rather than the dense monospace box.
NOTES_FONT = ("Segoe UI", 12)
NOTES_SPACE_WRAP = 10       # extra px between wrapped lines of one paragraph
NOTES_SPACE_PARA = 14       # extra px below each paragraph
NOTES_MARGIN_X = 16
NOTES_MARGIN_Y = 10
NOTES_LOOKBACK = 2          # display lines of already-spoken text kept on screen
# Requested height in lines. Each line is now ~2x taller than the old 10pt
# monospace one, so 8 lines asked for far more room than the pane had.
NOTES_HEIGHT_LINES = 5
PAD = 4                     # breathing room between panels

# Per-user config dir, not next to the script: the program dir may be read-only
# (system-wide or bundled install), and this respects platform conventions.
CONFIG_PATH = os.path.join(paths.ensure(paths.user_config_dir()),
                           "ppviewer.cfg.json")
ZOOM_STEPS = [25, 50, 75, 100, 150, 200, 300]

# Redraw pipeline. LANCZOS ~15ms at this size, BILINEAR ~9ms, NEAREST ~4ms.
QUALITY_SETTLE = Image.LANCZOS      # navigation, zoom, and after a drag settles
QUALITY_DRAG = Image.BILINEAR       # while a drag is in flight
QUALITY_PANIC = Image.NEAREST       # fallback when drag frames overrun budget
FRAME_MS = 33                       # ~30fps cap on drag frames
SETTLE_MS = 100                     # one full-quality pass this long after the last event
SRC_CACHE_MAX = 5                   # decoded slides (~2.8MB each at 1280x720)
SCALED_CACHE_MAX = 8                # full-quality resizes, keyed by target size

# Speaking speed. 1.0x maps to BASE_WPM so configs saved by v1 stay sensible.
SPEED_MIN, SPEED_MAX, SPEED_DEFAULT = 0.5, 2.0, 1.0
BASE_WPM = 190
SPEED_PRESETS = [("0.75x  Slow", 0.75), ("1.0x  Normal", 1.0),
                 ("1.25x  Brisk", 1.25), ("1.5x  Fast", 1.5), ("2.0x  Very Fast", 2.0)]


def _snap_to_word(text, pos):
    """Walk back to the start of the word containing pos. Seeking into the
    middle of a word makes the voice speak a fragment; re-hearing a word is
    the friendlier direction to err in."""
    pos = max(0, min(len(text) - 1, pos))
    while pos > 0 and not text[pos - 1].isspace():
        pos -= 1
    return pos


def load_config():
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(cfg):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except Exception:
        pass


class PPViewer:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        self.deck = None
        self.index = 0
        self.rows = []
        self.photo = None
        self.zoom = None            # None = fit to window
        self._speaking_row = None
        # Render pipeline state
        self._src_cache = OrderedDict()   # slide index -> decoded RGB image
        self._scaled = OrderedDict()      # (index, w, h) -> full-quality resize
        self._item = None                 # persistent canvas image item
        self._canvas_size = (900, 500)
        self._last_key = None             # (slide index, w, h) actually on canvas
        self._last_filt = None
        self._dragging = False
        self._drag_filt = QUALITY_DRAG
        self._slow_frames = 0
        self._last_frame_ms = 0.0
        self._jobs = {}                   # name -> after id; see _cancel_all_jobs
        self.speed = SPEED_DEFAULT
        self._speed_sync = False          # guards Scale.set() -> command loop
        self.autoplay = False       # speaking straight through the deck
        self._scrubbing = False     # user has the seek slider grabbed
        self._notes_len = 0
        self._notes_text = ""       # exact string shown AND spoken
        self._utt = 0               # current utterance token; others are stale
        self._closing = False
        self._synth_pending = False  # neural render in progress, no audio yet
        self._hinted = False         # shown the "install LibreOffice" tip yet?

        self.backend, self.backend_label = render.detect_backend()
        self.tts = speech.SpeechEngine()

        root.title("PPViewer")
        # Fit the default window to the screen so it isn't born off-edge on a
        # small laptop; cap at the comfortable size otherwise.
        sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{min(1100, sw - 80)}x{min(760, sh - 120)}")
        root.configure(bg=BG)
        root.minsize(760, 560)      # widened below to whatever the toolbar needs

        # Order matters. A widget packed with expand=True claims the leftover
        # space at the moment it is packed, so anything packed side=BOTTOM after
        # it gets squeezed to nothing - the status bar was not being mapped at
        # all. Pack the fixed edges (toolbar, status bar) before the body.
        self._build_menu()
        self._build_toolbar()
        self._build_status()
        self._build_body()
        self._bind_keys()

        self._apply_minsize()
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.after(300, self._check_tts)
        # Paint the empty-state prompt once the canvas has real dimensions.
        root.after(120, lambda: (not self.deck) and self._empty_state())

    def _apply_minsize(self):
        """Never let the window get narrower than the toolbar needs.

        Measured rather than hardcoded: adding a button previously pushed the
        speed slider off the right edge at small widths, and a literal constant
        would go stale the next time the toolbar changes.
        """
        self.root.update_idletasks()
        needed = self.toolbar.winfo_reqwidth() + 2 * PAD + 8
        self.root.minsize(max(760, needed), 560)

    # -- chrome ------------------------------------------------------------

    def _build_menu(self):
        bar = tk.Menu(self.root, bg=BG, font=UI_FONT)

        self.file_menu = tk.Menu(bar, tearoff=0, bg=BG, font=UI_FONT)
        self.file_menu.add_command(label="Open...", accelerator="Ctrl+O",
                                   command=self.open_dialog)
        self.recent_menu = tk.Menu(self.file_menu, tearoff=0, bg=BG, font=UI_FONT)
        self.file_menu.add_cascade(label="Recent Files", menu=self.recent_menu)
        self.file_menu.add_separator()
        self.file_menu.add_command(label="Exit", command=self.on_close)
        bar.add_cascade(label="File", menu=self.file_menu)

        view = tk.Menu(bar, tearoff=0, bg=BG, font=UI_FONT)
        view.add_command(label="Zoom In", accelerator="Ctrl++",
                         command=lambda: self.bump_zoom(1))
        view.add_command(label="Zoom Out", accelerator="Ctrl+-",
                         command=lambda: self.bump_zoom(-1))
        view.add_command(label="Fit to Window", accelerator="Ctrl+0",
                         command=self.zoom_fit)
        bar.add_cascade(label="View", menu=view)

        sp = tk.Menu(bar, tearoff=0, bg=BG, font=UI_FONT)
        self.voice_menu = tk.Menu(sp, tearoff=0, bg=BG, font=UI_FONT)
        sp.add_cascade(label="Voice", menu=self.voice_menu)
        rate = tk.Menu(sp, tearoff=0, bg=BG, font=UI_FONT)
        for label, mult in SPEED_PRESETS:
            rate.add_command(label=label,
                             command=lambda m=mult: self.set_speed(m, from_menu=True))
        sp.add_cascade(label="Speed", menu=rate)
        sp.add_separator()
        sp.add_command(label="Play All Slides", accelerator="F5",
                       command=self.toggle_autoplay)
        sp.add_command(label="Stop Speaking", accelerator="Esc", command=self.stop_speech)
        bar.add_cascade(label="Speech", menu=sp)

        helpm = tk.Menu(bar, tearoff=0, bg=BG, font=UI_FONT)
        helpm.add_command(label="About", command=self.about)
        bar.add_cascade(label="Help", menu=helpm)

        self.root.config(menu=bar)
        self._refresh_recent()

    def _btn(self, parent, text, cmd, width=None):
        return tk.Button(parent, text=text, command=cmd, font=UI_FONT, bg=BG,
                         relief=tk.RAISED, bd=2, padx=9, pady=3,
                         width=width, activebackground="#f6f6f4")

    def _build_toolbar(self):
        bar = tk.Frame(self.root, bg=BG, bd=1, relief=tk.RAISED)
        bar.pack(side=tk.TOP, fill=tk.X)
        self.toolbar = bar          # _apply_minsize measures this

        self._btn(bar, "Open", self.open_dialog).pack(side=tk.LEFT, padx=3, pady=4)
        tk.Frame(bar, width=2, bg=BG_DARK).pack(side=tk.LEFT, fill=tk.Y, padx=4, pady=3)
        self.prev_btn = self._btn(bar, "<< Prev", lambda: self.goto(self.index - 1))
        self.prev_btn.pack(side=tk.LEFT, padx=3, pady=4)
        self.next_btn = self._btn(bar, "Next >>", lambda: self.goto(self.index + 1))
        self.next_btn.pack(side=tk.LEFT, padx=3, pady=4)

        tk.Label(bar, text="Go to:", font=UI_FONT, bg=BG).pack(side=tk.LEFT, padx=(10, 2))
        self.goto_var = tk.StringVar()
        e = tk.Entry(bar, textvariable=self.goto_var, width=5, font=UI_FONT,
                     relief=tk.SUNKEN, bd=2)
        e.pack(side=tk.LEFT, pady=2)
        e.bind("<Return>", self._goto_entry)

        tk.Frame(bar, width=2, bg=BG_DARK).pack(side=tk.LEFT, fill=tk.Y, padx=6, pady=3)
        self.speak_btn = self._btn(bar, "► Speak", self.speak_current)
        self.speak_btn.pack(side=tk.LEFT, padx=3, pady=4)
        self.stop_btn = self._btn(bar, "■ Stop", self.stop_speech)
        self.stop_btn.pack(side=tk.LEFT, padx=3, pady=4)
        self.stop_btn.config(state=tk.DISABLED)
        self.autoplay_btn = self._btn(bar, "►► Play All", self.toggle_autoplay)
        self.autoplay_btn.pack(side=tk.LEFT, padx=3, pady=4)

        # Speed lives in the toolbar rather than buried in the Speech menu, and
        # applies mid-utterance so you can tune it while listening.
        tk.Frame(bar, width=2, bg=BG_DARK).pack(side=tk.LEFT, fill=tk.Y, padx=6, pady=3)
        self.male_btn = self._btn(bar, "Male", lambda: self.choose_gender("male"))
        self.male_btn.pack(side=tk.LEFT, padx=(2, 1), pady=4)
        self.female_btn = self._btn(bar, "Female", lambda: self.choose_gender("female"))
        self.female_btn.pack(side=tk.LEFT, padx=(1, 2), pady=4)

        tk.Frame(bar, width=2, bg=BG_DARK).pack(side=tk.LEFT, fill=tk.Y, padx=6, pady=3)
        tk.Label(bar, text="Speed:", font=UI_FONT, bg=BG).pack(side=tk.LEFT)
        self.speed_scale = tk.Scale(
            bar, from_=SPEED_MIN, to=SPEED_MAX, resolution=0.05,
            orient=tk.HORIZONTAL, showvalue=0, length=88,
            sliderrelief=tk.RAISED, bd=2, relief=tk.SUNKEN, bg=BG,
            troughcolor=TROUGH, sliderlength=16, width=11,
            highlightthickness=0, takefocus=0, command=self._on_speed)
        self.speed_scale.pack(side=tk.LEFT, padx=(3, 2), pady=2)
        self.speed_lbl = tk.Label(bar, text="1.00x", font=UI_FONT, bg=BG, width=6)
        self.speed_lbl.pack(side=tk.LEFT)

    def _build_body(self):
        # A dismissible info strip, created here so it can sit between the
        # toolbar and the body; packed only when there's something to say.
        self.banner = tk.Frame(self.root, bg="#fbf1c7", bd=1, relief=tk.SOLID)
        self._banner_shown = False

        outer = tk.PanedWindow(self.root, orient=tk.HORIZONTAL, bg=BG,
                               sashwidth=6, sashrelief=tk.RAISED, bd=0)
        outer.pack(fill=tk.BOTH, expand=True, padx=PAD, pady=PAD)
        self._body = outer

        # --- sidebar: one row per slide, each with its own speak button ---
        side = tk.Frame(outer, bg=BG)
        tk.Label(side, text=" Slides", font=UI_FONT_B, bg=BG, anchor="w").pack(fill=tk.X)
        holder = tk.Frame(side, bg=WHITE, relief=tk.SUNKEN, bd=2)
        holder.pack(fill=tk.BOTH, expand=True)
        self.side_canvas = tk.Canvas(holder, bg=WHITE, highlightthickness=0, width=210)
        sb = tk.Scrollbar(holder, orient=tk.VERTICAL, command=self.side_canvas.yview)
        self.side_canvas.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.side_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.side_inner = tk.Frame(self.side_canvas, bg=WHITE)
        self.side_window = self.side_canvas.create_window(
            (0, 0), window=self.side_inner, anchor="nw")
        self.side_inner.bind(
            "<Configure>",
            lambda e: self.side_canvas.configure(
                scrollregion=self.side_canvas.bbox("all")))
        self.side_canvas.bind(
            "<Configure>",
            lambda e: self.side_canvas.itemconfig(self.side_window, width=e.width))
        self.side_canvas.bind("<MouseWheel>",
                              lambda e: self.side_canvas.yview_scroll(
                                  -1 * (e.delta // 120), "units"))
        outer.add(side, minsize=170, width=230)

        # --- right: slide over notes ---
        right = tk.PanedWindow(outer, orient=tk.VERTICAL, bg=BG,
                               sashwidth=6, sashrelief=tk.RAISED, bd=0)

        slide_frame = tk.Frame(right, bg=BG_DARK, relief=tk.SUNKEN, bd=2)
        self.canvas = tk.Canvas(slide_frame, bg=BG_DARK, highlightthickness=0)
        vs = tk.Scrollbar(slide_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        hs = tk.Scrollbar(slide_frame, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.pack(side=tk.RIGHT, fill=tk.Y)
        hs.pack(side=tk.BOTTOM, fill=tk.X)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.canvas.bind("<Configure>", self._on_canvas_resize)
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        right.add(slide_frame, minsize=200, height=470)

        notes_frame = tk.Frame(right, bg=BG)
        hdr = tk.Frame(notes_frame, bg=BG)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text=" Speaker Notes", font=UI_FONT_B, bg=BG).pack(side=tk.LEFT)
        self._btn(hdr, "► Speak", self.speak_current).pack(side=tk.RIGHT, padx=3, pady=3)
        self._btn(hdr, "■ Stop", self.stop_speech).pack(side=tk.RIGHT, padx=3, pady=3)

        # Built here but packed LAST (see the bottom of this method): it is the
        # expanding widget, so everything with a fixed height must be packed
        # first or it gets squeezed off the bottom.
        tw = tk.Frame(notes_frame, bg=BG)
        self.notes = tk.Text(tw, font=NOTES_FONT, bg=WHITE, relief=tk.SUNKEN, bd=2,
                             wrap=tk.WORD, height=NOTES_HEIGHT_LINES,
                             padx=NOTES_MARGIN_X, pady=NOTES_MARGIN_Y,
                             spacing2=NOTES_SPACE_WRAP, spacing3=NOTES_SPACE_PARA)
        nsb = tk.Scrollbar(tw, orient=tk.VERTICAL, command=self.notes.yview)
        self.notes.configure(yscrollcommand=nsb.set, state=tk.DISABLED)
        nsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.notes.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.notes.tag_configure("said", foreground="#707070")
        self.notes.tag_configure("spoken", background=SEL_BG, foreground=SEL_FG)
        self.notes.tag_raise("spoken")      # current word wins over the dimming
        self.notes.bind("<Button-1>", self._click_to_seek)

        # Playback scrubber: position through the notes, draggable to seek.
        seek_row = tk.Frame(notes_frame, bg=BG)
        seek_row.pack(side=tk.BOTTOM, fill=tk.X, pady=(2, 0))
        tk.Label(seek_row, text=" Position:", font=UI_FONT, bg=BG).pack(side=tk.LEFT)
        # takefocus=0 keeps arrow keys going to slide navigation instead of
        # being swallowed by the slider.
        self.seek = tk.Scale(seek_row, from_=0, to=1000, orient=tk.HORIZONTAL,
                             showvalue=0, sliderrelief=tk.RAISED, bd=2,
                             relief=tk.SUNKEN, bg=BG, troughcolor=TROUGH,
                             sliderlength=16, width=11, highlightthickness=0,
                             takefocus=0, command=self._on_scrub_move)
        self.seek.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)
        self.seek.bind("<ButtonRelease-1>", self._seek_release)
        self.seek.bind("<Button-1>", lambda e: setattr(self, "_scrubbing", True))
        self.seek_lbl = tk.Label(seek_row, text="--", font=UI_FONT, bg=BG, width=9)
        self.seek_lbl.pack(side=tk.LEFT, padx=(0, 4))

        # Packed last, after the header and scrubber rows have claimed their
        # space, so expand=True only takes what is genuinely left over.
        tw.pack(fill=tk.BOTH, expand=True)
        right.add(notes_frame, minsize=120)

        outer.add(right, stretch="always")

    def _build_status(self):
        bar = tk.Frame(self.root, bg=BG)
        bar.pack(side=tk.BOTTOM, fill=tk.X)

        def cell(width=None, weight=False):
            f = tk.Frame(bar, relief=tk.SUNKEN, bd=2, bg=BG)
            f.pack(side=tk.LEFT, fill=tk.X, expand=weight, padx=1, pady=1)
            lbl = tk.Label(f, text="", font=UI_FONT, bg=BG, anchor="w", width=width or 0)
            lbl.pack(fill=tk.X, padx=3)
            return lbl

        self.st_file = cell(weight=True)
        self.st_pos = cell(width=14)
        self.st_render = cell(width=27)
        self.st_backend = cell(width=26)
        self.st_file.config(text="  Ready - File > Open to load a .pptx")
        self.st_render.config(text=f"Render: {self.backend_label}")

    def _bind_keys(self):
        r = self.root
        r.bind("<Control-o>", lambda e: self.open_dialog())
        r.bind("<Escape>", lambda e: self.stop_speech())
        r.bind("<F5>", lambda e: self.toggle_autoplay())
        r.bind("<Control-plus>", lambda e: self.bump_zoom(1))
        r.bind("<Control-equal>", lambda e: self.bump_zoom(1))
        r.bind("<Control-minus>", lambda e: self.bump_zoom(-1))
        r.bind("<Control-0>", lambda e: self.zoom_fit())
        for key, delta in (("<Right>", 1), ("<Down>", 1), ("<Next>", 1), ("<space>", 1),
                           ("<Left>", -1), ("<Up>", -1), ("<Prior>", -1)):
            r.bind(key, lambda e, d=delta: self._nav_key(d))
        r.bind("<Home>", lambda e: self.goto(0))
        r.bind("<End>", lambda e: self.goto(len(self.deck) - 1) if self.deck else None)

    # -- timers ------------------------------------------------------------
    #
    # One registry for every after() id. The old code tracked _autoplay_job but
    # not the resize job, so a pending redraw could fire after root.destroy().

    def _schedule(self, name, ms, fn):
        self._cancel_job(name)

        def run():
            self._jobs.pop(name, None)
            if not self._closing:
                fn()

        self._jobs[name] = self.root.after(ms, run)

    def _cancel_job(self, name):
        job = self._jobs.pop(name, None)
        if job is not None:
            try:
                self.root.after_cancel(job)
            except Exception:
                pass

    def _cancel_all_jobs(self):
        for name in list(self._jobs):
            self._cancel_job(name)

    def _nav_key(self, delta):
        # Don't hijack arrows while the user is typing in the Go-to box.
        if isinstance(self.root.focus_get(), tk.Entry):
            return
        self.goto(self.index + delta)

    # -- opening -----------------------------------------------------------

    def open_dialog(self):
        path = filedialog.askopenfilename(
            title="Open Presentation",
            filetypes=[("PowerPoint Presentation", "*.pptx"),
                       ("All files", "*.*")])
        if path:
            self.open_file(path)

    def open_file(self, path):
        path = os.path.abspath(path)
        if not os.path.exists(path):
            messagebox.showerror("PPViewer", f"File not found:\n{path}")
            return
        if path.lower().endswith(".ppt"):
            messagebox.showerror(
                "PPViewer",
                "That's the old binary .ppt format, which this viewer can't read.\n\n"
                "Open it in PowerPoint and save as .pptx first.")
            return

        self.stop_speech()
        self._cancel_job("frame")
        self._cancel_job("settle")
        self._reset_image_caches()
        self.st_file.config(text=f"  Loading {os.path.basename(path)}...")
        self.root.update_idletasks()

        try:
            deck = render.Deck(path)
        except Exception as e:
            self._open_error(path, e)
            return

        if len(deck) == 0:
            messagebox.showwarning("PPViewer", "That presentation has no slides.")
            self.st_file.config(text="  Ready")
            return

        self.deck = deck
        self.index = 0
        self._build_rows()
        self._show_notes()
        self._set_busy(True)
        self.st_pos.config(text=f"Slide 1 / {len(deck)}")
        self._remember_recent(path)
        self.root.title(f"PPViewer - {os.path.basename(path)}")

        threading.Thread(target=self._render_worker, args=(deck,), daemon=True).start()

    def _open_error(self, path, e):
        name = type(e).__name__
        msg = str(e)
        if "Package not found" in msg or "not a Word file" in msg or "BadZipFile" in name:
            text = ("This doesn't look like a valid .pptx file.\n\n"
                    "It may be corrupt, password-protected, or actually a different "
                    "format with a .pptx extension.")
        elif isinstance(e, PermissionError):
            text = ("Can't read that file - it may be open in PowerPoint.\n\n"
                    "Close it there and try again.")
        else:
            text = f"Couldn't open the presentation.\n\n{name}: {msg}"
        messagebox.showerror("PPViewer", text)
        self.st_file.config(text="  Ready")

    def _render_worker(self, deck):
        def progress(msg):
            self.root.after(0, lambda: self.st_file.config(text=f"  {msg}"))

        def on_slide(i, path):
            self.root.after(0, lambda: self._on_slide_ready(deck, i))
        try:
            deck.render(self.backend, progress, on_slide)
        except Exception as e:
            self.root.after(0, lambda: self._render_failed(e))
            return
        self.root.after(0, lambda: self._render_done(deck))

    def _on_slide_ready(self, deck, i):
        """A slide's image just landed (called on the Tk thread)."""
        if deck is not self.deck or self._closing:
            return
        if i == 0:
            # First image: paint it and let the user start navigating instead of
            # staring at a blank canvas until the whole deck finishes.
            self._set_busy(False)
            self.goto(0, force=True)
        elif i == self.index:
            # The user already navigated here while it was still rendering.
            self._render_frame(QUALITY_SETTLE)

    def _render_done(self, deck):
        if deck is not self.deck:
            return
        self._set_busy(False)
        if deck.backend_label and deck.backend_label != self.backend_label:
            self.backend_label = deck.backend_label     # a tier fell back
            self.st_render.config(text=f"Render: {deck.backend_label}")
        self.st_file.config(text=f"  {os.path.basename(deck.path)}")
        if self.deck.images:
            self.goto(0, force=True)
        self._maybe_backend_hint()

    def _maybe_backend_hint(self):
        """Once per session, when stuck on the approximate renderer, point the
        user at LibreOffice - the way to get exact slides without Office. This
        is the whole value proposition for someone viewing decks on Linux.

        A non-modal banner, not a popup: a dialog would interrupt the user right
        when they want to look at the slide that just appeared."""
        if self._hinted or self.backend != "builtin":
            return
        self._hinted = True
        self._show_banner(
            "Approximate slides. Install LibreOffice (free) for exact "
            "fidelity - no Microsoft Office needed.")

    def _show_banner(self, text):
        for w in self.banner.winfo_children():
            w.destroy()
        tk.Label(self.banner, text=text, bg="#fbf1c7", fg="#665c00",
                 font=UI_FONT, anchor="w").pack(side=tk.LEFT, padx=8, pady=3)
        tk.Button(self.banner, text="✕", command=self._hide_banner,
                  font=UI_FONT, bg="#fbf1c7", relief=tk.FLAT, bd=0,
                  padx=6, activebackground="#efe0a0").pack(side=tk.RIGHT)
        if not self._banner_shown:
            self.banner.pack(side=tk.TOP, fill=tk.X, before=self._body)
            self._banner_shown = True

    def _hide_banner(self):
        if self._banner_shown:
            self.banner.pack_forget()
            self._banner_shown = False

    def _render_failed(self, e):
        self._set_busy(False)
        self.st_file.config(text="  Render failed")
        messagebox.showerror("PPViewer", f"Couldn't render the slides.\n\n{e}")

    def _set_busy(self, busy):
        state = tk.DISABLED if busy else tk.NORMAL
        for w in (self.prev_btn, self.next_btn, self.speak_btn,
                  self.autoplay_btn):
            w.config(state=state)

    # -- sidebar -----------------------------------------------------------

    def _build_rows(self):
        for child in self.side_inner.winfo_children():
            child.destroy()
        self.rows = []
        for i in range(len(self.deck)):
            has_notes = bool(self.deck.notes(i))
            row = tk.Frame(self.side_inner, bg=WHITE)
            row.pack(fill=tk.X)

            spk = tk.Button(row, text="►", font=("MS Sans Serif", 7), bg=BG,
                            relief=tk.RAISED, bd=2, width=2, padx=0, pady=0,
                            command=lambda i=i: self.speak_slide(i),
                            state=tk.NORMAL if has_notes else tk.DISABLED)
            spk.pack(side=tk.LEFT, padx=2, pady=1)

            label = f"{i + 1}. {self.deck.title(i)}"
            lbl = tk.Label(row, text=label, font=UI_FONT, bg=WHITE, anchor="w",
                           fg="#000000" if has_notes else "#606060")
            lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)
            for w in (row, lbl):
                w.bind("<Button-1>", lambda e, i=i: self.goto(i))
            self.rows.append((row, lbl, spk))
        self.side_canvas.yview_moveto(0)

    def _highlight(self):
        for i, (row, lbl, _) in enumerate(self.rows):
            sel = (i == self.index)
            bg = SEL_BG if sel else WHITE
            row.config(bg=bg)
            lbl.config(bg=bg, fg=SEL_FG if sel else
                       ("#000000" if self.deck.notes(i) else "#606060"))
        if 0 <= self.index < len(self.rows):
            row = self.rows[self.index][0]
            self.side_canvas.update_idletasks()
            top = row.winfo_y()
            height = max(1, self.side_inner.winfo_height())
            view = self.side_canvas.winfo_height()
            if top < self.side_canvas.canvasy(0) or top > self.side_canvas.canvasy(0) + view - 20:
                self.side_canvas.yview_moveto(max(0, (top - view / 2) / height))

    # -- navigation & display ---------------------------------------------

    def goto(self, i, force=False, internal=False):
        """internal=True is the auto-play chain navigating; it must not cancel
        the very playback it is driving. A parameter rather than an instance
        flag, so an exception mid-transition can't leave the guard stuck on."""
        if not self.deck:
            return
        i = max(0, min(len(self.deck) - 1, i))
        if i == self.index and not force:
            return
        if not internal:
            # Unconditional: navigating during the gap between two auto-played
            # slides must end auto-play, and there is no speech to stop then.
            self._set_autoplay(False)
            self._halt_speech()
        elif self.tts.is_speaking:
            self._halt_speech()
        self.index = i
        self.st_pos.config(text=f"Slide {i + 1} / {len(self.deck)}")
        self._highlight()
        self._show_notes()
        self._show_slide()

    def _goto_entry(self, _event):
        try:
            n = int(self.goto_var.get().strip())
        except ValueError:
            return
        self.goto(n - 1)
        self.goto_var.set("")
        self.canvas.focus_set()

    def _show_notes(self):
        text = self.deck.notes(self.index) if self.deck else ""
        # Cache the exact string that goes into the widget: word offsets only
        # map onto Tk indices while the displayed and spoken strings match.
        # The "(no notes)" placeholder must never end up here or a seek would
        # try to speak it.
        self._notes_text = text
        self._notes_len = len(text)
        self.notes.config(state=tk.NORMAL)
        self.notes.delete("1.0", tk.END)
        if text:
            self.notes.insert("1.0", text)
            self.notes.config(fg="#000000")
            self.speak_btn.config(state=tk.NORMAL)
        else:
            self.notes.insert("1.0", "(no notes on this slide)")
            self.notes.config(fg="#707070")
            self.speak_btn.config(state=tk.DISABLED)
        self.notes.config(state=tk.DISABLED)
        self.notes.yview_moveto(0)      # new slide starts at the top of its notes
        # Widen the range before resetting, since Scale clamps to its range.
        self.seek.config(to=max(1, len(text) - 1),
                         state=tk.NORMAL if text else tk.DISABLED)
        self._scrubbing = False
        self._scrub_set(0)

    # -- slide rendering ---------------------------------------------------
    #
    # Split into three so a drag frame does only the work it needs:
    #   _geometry()   pure arithmetic, no image work
    #   _place_only() move the existing item, no resample
    #   _blit()       resample + hand a new PhotoImage to the existing item

    def _reset_image_caches(self):
        """Drop every cached image and the canvas item. Without this a newly
        opened deck can paint the previous deck's slides."""
        self._src_cache.clear()
        self._scaled.clear()
        self._last_key = None
        self._last_filt = None
        if self._item is not None:
            try:
                self.canvas.delete(self._item)
            except Exception:
                pass
            self._item = None
        self.photo = None

    def _source(self, i):
        """Decoded RGB image for slide i, cached. Decoding per redraw cost ~3ms
        and left the cache PNG's file handle open on Windows."""
        img = self._src_cache.get(i)
        if img is not None:
            self._src_cache.move_to_end(i)
            return img
        try:
            with Image.open(self.deck.images[i]) as im:
                im.load()
                # Normalize once: the PowerPoint and PyMuPDF backends can emit
                # RGBA/palette PNGs, which PhotoImage would re-convert per frame.
                img = im.convert("RGB")
        except Exception:
            return None
        self._src_cache[i] = img
        while len(self._src_cache) > SRC_CACHE_MAX:
            self._src_cache.popitem(last=False)
        return img

    def _geometry(self, src):
        cw, ch = self._canvas_size
        cw, ch = max(50, cw), max(50, ch)
        if self.zoom is None:
            scale = max(0.05, min((cw - 12) / src.width, (ch - 12) / src.height))
        else:
            scale = self.zoom / 100.0
        size = (max(1, int(src.width * scale)), max(1, int(src.height * scale)))
        x = max(size[0] / 2 + 6, cw / 2)
        y = max(size[1] / 2 + 6, ch / 2)
        region = (0, 0, max(cw, size[0] + 12), max(ch, size[1] + 12))
        return size, x, y, region

    def _place_only(self, x, y, region):
        if self._item is not None:
            self.canvas.coords(self._item, x, y)
        self.canvas.configure(scrollregion=region)

    def _blit(self, src, size, x, y, region, filt):
        key = (self.index, size[0], size[1])
        img = self._scaled.get(key) if filt is QUALITY_SETTLE else None
        if img is None:
            img = src.resize(size, filt)
            if filt is QUALITY_SETTLE:      # never cache a drag-quality frame
                self._scaled[key] = img
                while len(self._scaled) > SCALED_CACHE_MAX:
                    self._scaled.popitem(last=False)
        photo = ImageTk.PhotoImage(img)
        # Bind the new image into the item BEFORE releasing the old reference:
        # PhotoImage.__del__ calls into Tk, and dropping one that is still
        # assigned blanks the item.
        if self._item is None:
            self.canvas.delete("emptystate")   # first slide clears the prompt
            self._item = self.canvas.create_image(x, y, image=photo)
        else:
            self.canvas.itemconfigure(self._item, image=photo)
            self.canvas.coords(self._item, x, y)
        self.photo = photo
        self.canvas.configure(scrollregion=region)
        self._last_key = (self.index, size[0], size[1])

    def _render_frame(self, quality=None):
        """Single entry point for every redraw."""
        if self._closing or not self.deck or not self.deck.images:
            return
        if self.index >= len(self.deck.images):
            return
        src = self._source(self.index)
        if src is None:
            return
        size, x, y, region = self._geometry(src)
        filt = quality or QUALITY_SETTLE

        # Same slide AND same size, with no quality upgrade pending: nothing to
        # resample, just reposition. The key must include the slide index -
        # keying on size alone meant navigating never swapped the image, because
        # the window doesn't change size when you change slides, so every slide
        # rendered as slide 1.
        # The early-out itself is load-bearing: it caps drag work, and it breaks
        # the loop where changing scrollregion toggles a scrollbar, which resizes
        # the canvas, which fires another <Configure>.
        key = (self.index, size[0], size[1])
        if key == self._last_key and self._item is not None \
                and not (filt is QUALITY_SETTLE and self._last_filt is not QUALITY_SETTLE):
            self._place_only(x, y, region)
            return

        t0 = time.perf_counter()
        self._blit(src, size, x, y, region, filt)
        self._last_filt = filt

        # Adaptive ladder: if drag frames overrun budget twice running, drop to
        # the cheap filter for the rest of this drag rather than guessing a
        # constant that is wrong on a 4K monitor.
        if filt is not QUALITY_SETTLE:
            over = (time.perf_counter() - t0) * 1000 > FRAME_MS
            self._slow_frames = self._slow_frames + 1 if over else 0
            if self._slow_frames >= 2:
                self._drag_filt = QUALITY_PANIC

    def _show_slide(self):
        """Full-quality redraw now. Used by navigation, zoom and first paint."""
        self._cancel_job("frame")
        # Non-resize callers have no event to latch, so read the widget.
        w, h = self.canvas.winfo_width(), self.canvas.winfo_height()
        if w > 1 and h > 1:
            self._canvas_size = (w, h)
        self._render_frame(QUALITY_SETTLE)

    def _empty_state(self):
        """Friendly prompt on the blank canvas before any deck is loaded."""
        self.canvas.delete("all")
        self._item = None
        cw = max(50, self.canvas.winfo_width())
        ch = max(50, self.canvas.winfo_height())
        self.canvas.create_text(
            cw / 2, ch / 2 - 14, text="No presentation open", tags="emptystate",
            fill="#e8e8e8", font=("Segoe UI", 16, "bold"))
        self.canvas.create_text(
            cw / 2, ch / 2 + 16, tags="emptystate",
            text="Open a .pptx  -  File › Open, Ctrl+O,\n"
                 "or pass a file on the command line",
            fill="#d0d0d0", font=("Segoe UI", 10), justify=tk.CENTER)

    def _on_canvas_resize(self, event):
        # Latch the event's size: during the Windows modal resize loop winfo_*
        # can lag behind the events being delivered.
        self._canvas_size = (event.width, event.height)
        if self._closing:
            return
        if not self.deck or not self.deck.images:
            if not self.deck:
                self._empty_state()
            return

        if self.zoom is not None:
            # Zoomed: pixel content can't change, only where it sits. Doing this
            # synchronously also fixes the old early-return, which left the image
            # off-centre and the scrollregion stale for the rest of the session.
            src = self._source(self.index)
            if src is not None:
                _, x, y, region = self._geometry(src)
                self._place_only(x, y, region)
            return

        if not self._dragging:
            self._dragging = True
            self._slow_frames = 0
            self._drag_filt = QUALITY_DRAG

        now = time.perf_counter() * 1000
        due = now - self._last_frame_ms >= FRAME_MS
        if due:
            # Synchronous: Tcl services timers from inside DefWindowProc during
            # the modal loop and they can be starved by the WM_SIZE firehose,
            # so don't rely on after() alone to make forward progress.
            self._last_frame_ms = now
            self._render_frame(self._drag_filt)
        elif "frame" not in self._jobs:
            wait = max(1, int(FRAME_MS - (now - self._last_frame_ms)))
            self._schedule("frame", wait, self._drag_frame)

        self._schedule("settle", SETTLE_MS, self._settle)

    def _drag_frame(self):
        self._last_frame_ms = time.perf_counter() * 1000
        self._render_frame(self._drag_filt)

    def _settle(self):
        """No <Configure> for SETTLE_MS: the drag is over, do one sharp pass."""
        self._dragging = False
        self._render_frame(QUALITY_SETTLE)

    def _on_wheel(self, event):
        if event.state & 0x0004:                 # Ctrl+wheel = zoom
            self.bump_zoom(1 if event.delta > 0 else -1)
            return
        bbox = self.canvas.bbox("all")
        tall = bbox and (bbox[3] - bbox[1]) > self.canvas.winfo_height() + 2
        if tall:
            self.canvas.yview_scroll(-1 * (event.delta // 120), "units")
        else:
            self.goto(self.index + (1 if event.delta < 0 else -1))

    def bump_zoom(self, direction):
        if not self.deck:
            return
        cur = self.zoom or 100
        steps = ZOOM_STEPS if direction > 0 else list(reversed(ZOOM_STEPS))
        nxt = next((s for s in steps if (s > cur if direction > 0 else s < cur)), cur)
        self.zoom = nxt
        self._show_slide()

    def zoom_fit(self):
        self.zoom = None
        self._show_slide()

    # -- speech ------------------------------------------------------------

    def _update_tts_status(self):
        """Say which engine is active and how trustworthy the highlight is, so
        the neural/exact tradeoff is visible rather than hidden."""
        if not self.tts.available:
            self.st_backend.config(text="TTS: unavailable")
            return
        timing = {"exact": "exact highlight",
                  "estimated": "estimated highlight",
                  "none": "no highlight"}.get(self.tts.word_timing, "")
        self.st_backend.config(text=f"{self.tts.driver_name} - {timing}")

    def _check_tts(self):
        """Reflect TTS availability once the worker has finished probing."""
        if not self.tts.wait_ready(0.01):
            if self.tts.error:
                for b in (self.speak_btn, self.stop_btn, self.autoplay_btn,
                          self.male_btn, self.female_btn):
                    b.config(state=tk.DISABLED)
                self.st_backend.config(text="TTS: unavailable")
                return
            self.root.after(300, self._check_tts)
            return
        self._populate_voice_menu()

        saved = self.cfg.get("voice")
        known = {v for v, _ in self.tts.voices}
        neural = [v for v, _ in self.tts.voices if v.startswith(voices.PREFIX)]
        if saved in known:
            self.set_voice(saved)
        elif neural:
            self.set_voice(neural[0])       # prefer a neural voice by default
        self._sync_gender_buttons()

        mult = self.cfg.get("speed")
        if mult is None and self.cfg.get("rate"):
            # Migrate a v1 config, which stored raw words-per-minute.
            mult = float(self.cfg["rate"]) / BASE_WPM
        self.set_speed(mult if mult else SPEED_DEFAULT, from_menu=True)

    def _populate_voice_menu(self):
        """(Re)build the Voice menu: installed voices, then any neural voices
        that could be downloaded. Called again after a download completes."""
        self.voice_menu.delete(0, tk.END)
        # Neural voices first - the ones worth reaching for. System voices stay
        # listed because they report true word boundaries, so exact highlighting
        # is still available rather than traded away for quality.
        neural = [(v, n) for v, n in self.tts.voices if v.startswith(voices.PREFIX)]
        system = [(v, n) for v, n in self.tts.voices if not v.startswith(voices.PREFIX)]
        if neural:
            self.voice_menu.add_command(label="-- Neural (estimated highlight) --",
                                        state=tk.DISABLED)
            for vid, name in neural:
                self.voice_menu.add_command(
                    label=name, command=lambda v=vid: self.set_voice(v))
        if system:
            self.voice_menu.add_command(label="-- System (exact highlight) --",
                                        state=tk.DISABLED)
            for vid, name in system:
                self.voice_menu.add_command(
                    label=name, command=lambda v=vid: self.set_voice(v))

        # Offer downloads for neural voices that aren't here yet - the feature is
        # otherwise unreachable on a fresh install.
        if voices.piper_available():
            missing = voices.missing()
            if missing:
                self.voice_menu.add_command(label="-- Download neural voices --",
                                            state=tk.DISABLED)
                for name, label, gender in missing:
                    self.voice_menu.add_command(
                        label=f"Get {label} ({gender}, ~{voices.APPROX_MB}MB)...",
                        command=lambda n=name: self._download_voice(n))
        if not self.voice_menu.index("end") and not self.tts.voices:
            self.voice_menu.add_command(label="(no voices found)", state=tk.DISABLED)

    def _download_voice(self, name):
        """Fetch a neural model on a worker thread, then reload TTS so it's
        usable. Opt-in: nothing heavy happens unless the user picks this."""
        label, gender = voices.label_for(name)
        if not messagebox.askyesno(
                "Download voice",
                f"Download the {label} neural voice?\n\n"
                f"About {voices.APPROX_MB}MB, one time, from\n"
                f"{voices.DOWNLOAD_SOURCE}.\n\n"
                "It is saved for future sessions."):
            return

        def work():
            try:
                voices.download(
                    name, on_progress=lambda m: self.root.after(
                        0, lambda: self.st_file.config(text=f"  {m}")))
                self.root.after(0, lambda: self._voice_downloaded(name))
            except Exception as e:
                self.root.after(0, lambda: self._voice_download_failed(e))

        self.st_file.config(text=f"  Downloading {label} voice...")
        threading.Thread(target=work, name="voice-dl", daemon=True).start()

    def _voice_downloaded(self, name):
        if self._closing:
            return
        self.st_file.config(text=f"  {voices.label_for(name)[0]} voice ready")
        self._reload_tts(select=voices.voice_id(name))

    def _voice_download_failed(self, e):
        if self._closing:
            return
        self.st_file.config(text="  Voice download failed")
        messagebox.showerror(
            "Download failed",
            f"Could not download the voice.\n\n{type(e).__name__}: {e}")

    def _reload_tts(self, select=None):
        """Rebuild the speech engine so a just-downloaded voice is picked up.
        The engine enumerates drivers once at startup, so a new model needs a
        fresh engine rather than a live patch - simplest and least fragile."""
        try:
            self.tts.shutdown()
        except Exception:
            pass
        if select:
            self.cfg["voice"] = select     # _check_tts selects the saved voice
        self.tts = speech.SpeechEngine()
        self.root.after(300, self._check_tts)

    def choose_gender(self, gender):
        """Male/Female toolbar buttons: pick that neural voice if it's here,
        otherwise the best system voice of that gender."""
        for name, _label, g in voices.CATALOG:
            if g == gender and voices.is_downloaded(name):
                self.set_voice(voices.voice_id(name))
                return
        want = "Mark" if gender == "male" else "Zira"
        for vid, label in self.tts.voices:
            if want in label:
                self.set_voice(vid)
                return

    def _sync_gender_buttons(self):
        """Show which gender is active, using the same pressed-in idiom as the
        sidebar speaker buttons."""
        cur = self.cfg.get("voice") or ""
        gender = ""
        name = voices.name_from_id(cur)
        if name:
            gender = voices.label_for(name)[1]
        elif "ZIRA" in cur.upper():
            gender = "female"
        elif cur:
            gender = "male"
        for g, btn in (("male", self.male_btn), ("female", self.female_btn)):
            btn.config(relief=tk.SUNKEN if g == gender else tk.RAISED)

    def set_voice(self, vid):
        self.tts.set_voice(vid)
        self.cfg["voice"] = vid
        self._sync_gender_buttons()
        self._update_tts_status()
        save_config(self.cfg)

    def set_speed(self, mult, from_menu=False):
        """Apply a speed multiplier. Takes effect immediately, including in the
        middle of an utterance - the worker applies config messages as they
        arrive, and stop()'s queue drain deliberately preserves them."""
        mult = max(SPEED_MIN, min(SPEED_MAX, float(mult)))
        self.speed = mult
        self.tts.set_rate(int(round(BASE_WPM * mult)))
        self.speed_lbl.config(text=f"{mult:.2f}x")
        if from_menu:      # keep the slider in step with the menu
            self._speed_sync = True
            try:
                self.speed_scale.set(mult)
            finally:
                self._speed_sync = False
        self.cfg["speed"] = mult
        save_config(self.cfg)

    def _on_speed(self, value):
        """Scale command fires for user drags and programmatic set() alike."""
        if self._speed_sync:
            return
        self.set_speed(float(value))

    def speak_current(self):
        self.speak_slide(self.index)

    def speak_slide(self, i):
        """Speak slide i's notes from the top (public entry: buttons, sidebar)."""
        if not self.deck or not self.tts.available:
            return
        if not self.deck.notes(i):
            return
        if i != self.index:
            self.goto(i)
        self._start_speaking(i)

    def _start_speaking(self, i, base=0):
        """Speak self._notes_text[base:], reporting positions in full-notes space.

        Every callback is marshalled with root.after(0, ...) and tagged with the
        utterance token. That ordering is what makes the token check correct:
        queued after-callbacks only run once Tk is back in mainloop, which is
        after self._utt has been assigned here.
        """
        text = self._notes_text
        if not text or not self.tts.available:
            return
        base = max(0, min(len(text) - 1, base))
        after = self.root.after
        self._utt = self.tts.speak(
            text[base:], base_offset=base,
            on_start=lambda t: after(0, lambda: self._on_speech(t, True, i)),
            on_word=lambda t, p, n: after(0, lambda: self._on_word(t, p, n)),
            on_done=lambda t, c: after(0, lambda: self._on_done(t, c, i)))
        if not self._utt:
            self._speech_ui(False, i)

    def _on_speech(self, token, speaking, row):
        if token != self._utt or self._closing:
            return
        # Neural voices render the whole utterance before any audio plays, so
        # flag that before composing the status rather than overwriting it -
        # doing the latter wiped the "Playing all" indicator.
        self._synth_pending = bool(speaking and self.tts.word_timing == "estimated")
        self._speech_ui(speaking, row)

    def _on_word(self, token, pos, length):
        """Highlight the word being spoken and advance the scrubber."""
        if token != self._utt or self._closing or not self._notes_text:
            return
        if self._synth_pending:        # first word => audio is actually playing
            self._synth_pending = False
            row = self._speaking_row
            self._speech_ui(True, row if row is not None else self.index)
        start = f"1.0 + {pos} chars"
        end = f"1.0 + {pos + length} chars"
        self.notes.tag_remove("spoken", "1.0", tk.END)
        self.notes.tag_add("spoken", start, end)
        self.notes.tag_add("said", "1.0", start)
        self._keep_visible(start)
        self._scrub_set(pos)

    def _keep_visible(self, index):
        """Turn a page when the given index leaves the view.

        Only acts when the word has actually gone off screen - scrolling on every
        word makes the pane twitch. Rather than Tk's see(), which creeps by the
        minimum amount, this lifts the current line near the top so a full page
        of upcoming text follows it, while leaving NOTES_LOOKBACK lines of
        already-spoken text above so a missed phrase can still be re-read.
        """
        if self.notes.bbox(index) is not None:
            return
        # "display lines", not "lines": with wrap=WORD one logical line spans
        # several display lines, and plain "lines" would jump much too far.
        top = self.notes.index(f"{index} - {NOTES_LOOKBACK} display lines")
        self.notes.yview(top)

    def _on_done(self, token, cancelled, row):
        if token != self._utt or self._closing:
            return
        self._speech_ui(False, row)
        if not self.autoplay or cancelled:
            if not cancelled:
                self._clear_highlight()
            return
        nxt = self._next_with_notes(row)
        if nxt is None:
            self._set_autoplay(False)       # reached the end of the deck
            self.st_file.config(text="  Finished playing all slides")
            return
        self._clear_highlight()
        self._schedule("autoplay", 1000, lambda: self._advance_to(nxt))

    # -- play all ----------------------------------------------------------

    def _next_with_notes(self, after_index):
        for j in range(after_index + 1, len(self.deck)):
            if self.deck.notes(j):
                return j
        return None

    def toggle_autoplay(self):
        if self.autoplay:
            self.stop_speech()
            return
        if not self.deck or not self.tts.available:
            return
        start = self.index if self.deck.notes(self.index) \
            else self._next_with_notes(self.index - 1)
        if start is None:
            return
        self._set_autoplay(True)
        self._advance_to(start)

    def _advance_to(self, i):
        self.goto(i, internal=True)
        self._start_speaking(i)

    def _set_autoplay(self, on):
        self.autoplay = on
        self.autoplay_btn.config(relief=tk.SUNKEN if on else tk.RAISED,
                                 text="■ Stop All" if on else "►► Play All")
        if not on:
            self._cancel_job("autoplay")

    # -- stopping ----------------------------------------------------------

    def stop_speech(self):
        """User-initiated stop: also ends auto-play."""
        self._set_autoplay(False)
        self._halt_speech()

    def _halt_speech(self):
        """Mechanical stop. Leaves auto-play state alone."""
        # Retire the token first. Cancelling isn't instant - the driver keeps
        # delivering word events for ~150ms - and without this the highlight
        # and scrubber keep crawling forward after the user pressed Stop.
        self._utt = 0
        self.tts.stop()
        self._speech_ui(False, self._speaking_row)

    def _clear_highlight(self):
        for tag in ("spoken", "said"):
            self.notes.tag_remove(tag, "1.0", tk.END)
        self._scrub_set(0)

    def _speech_ui(self, speaking, row):
        """Always runs on the Tk thread - callbacks are marshalled via after()."""
        if speaking:
            self._speaking_row = row
            self.stop_btn.config(state=tk.NORMAL)
            if self.autoplay:
                what = f"Playing all - slide {row + 1} of {len(self.deck)}"
            else:
                what = f"Speaking notes for slide {row + 1}"
            tail = " (synthesizing...)" if self._synth_pending else "..."
            self.st_file.config(text=f"  {what}{tail}")
        else:
            self.stop_btn.config(state=tk.DISABLED)
            if self.deck and not self.autoplay:
                self.st_file.config(text=f"  {os.path.basename(self.deck.path)}")
            self._speaking_row = None
        if self.rows and row is not None and 0 <= row < len(self.rows):
            self.rows[row][2].config(relief=tk.SUNKEN if speaking else tk.RAISED)

    # -- seek scrubber -----------------------------------------------------

    def _scrub_set(self, pos):
        """Programmatic move. Ignored while the user has the slider grabbed."""
        if self._scrubbing:
            return
        self.seek.set(pos)
        self._update_seek_label(pos)

    def _update_seek_label(self, pos):
        total = max(1, self._notes_len)
        self.seek_lbl.config(text=f"{int(100 * pos / total)}%" if self._notes_len
                             else "--")

    def _on_scrub_move(self, value):
        """Fires for user drags and programmatic set() alike, so it only ever
        updates the readout - the seek itself happens on button release."""
        if self._scrubbing:
            pos = int(float(value))
            self._update_seek_label(pos)
            if self._notes_text:      # live preview of where you'd land
                start = f"1.0 + {_snap_to_word(self._notes_text, pos)} chars"
                self.notes.tag_remove("spoken", "1.0", tk.END)
                self.notes.tag_add("spoken", start, f"{start} wordend")
                self._keep_visible(start)   # same paging as playback

    def _seek_release(self, _event):
        self._scrubbing = False
        if not self._notes_text:
            return
        pos = _snap_to_word(self._notes_text, int(self.seek.get()))
        self._update_seek_label(pos)
        self._start_speaking(self.index, base=pos)

    def _click_to_seek(self, event):
        """Click a word in the notes to start reading from there."""
        if not self._notes_text:
            return
        idx = self.notes.index(f"@{event.x},{event.y}")
        pos = len(self.notes.get("1.0", idx))
        self._start_speaking(self.index, base=_snap_to_word(self._notes_text, pos))
        return "break"

    # -- recent files ------------------------------------------------------

    def _remember_recent(self, path):
        recent = [p for p in self.cfg.get("recent", []) if p != path]
        recent.insert(0, path)
        self.cfg["recent"] = recent[:8]
        save_config(self.cfg)
        self._refresh_recent()

    def _refresh_recent(self):
        self.recent_menu.delete(0, tk.END)
        recent = [p for p in self.cfg.get("recent", []) if os.path.exists(p)]
        if not recent:
            self.recent_menu.add_command(label="(none)", state=tk.DISABLED)
            return
        for p in recent:
            self.recent_menu.add_command(
                label=os.path.basename(p), command=lambda p=p: self.open_file(p))

    # -- misc --------------------------------------------------------------

    def about(self):
        messagebox.showinfo(
            "About PPViewer",
            "PPViewer 2.0\n\n"
            "Views .pptx files without Microsoft Office - on Windows, Linux\n"
            "and macOS - and reads the speaker notes aloud.\n\n"
            f"Render backend: {self.backend_label}\n"
            f"Speech: {'available' if self.tts.available else 'unavailable'}\n\n"
            "Keys: arrows / PgUp / PgDn / Home / End to navigate,\n"
            "Ctrl +/- to zoom, Ctrl+0 to fit, F5 play all, Esc to stop.\n\n"
            "For exact slide fidelity, install LibreOffice - the built-in\n"
            "renderer is an approximation.")

    def on_close(self):
        # Set this before shutting the engine down: an in-flight after() from
        # the speech thread would otherwise fire against destroyed widgets.
        self._closing = True
        self.autoplay = False
        self._cancel_all_jobs()
        try:
            self.tts.shutdown()
        except Exception:
            pass
        self.root.destroy()


def main():
    root = tk.Tk()
    app = PPViewer(root)
    if len(sys.argv) > 1:
        root.after(100, lambda: app.open_file(sys.argv[1]))
    root.mainloop()


if __name__ == "__main__":
    main()
