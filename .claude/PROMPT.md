# Build prompt: PPViewer

Build a small Python desktop app called **PPViewer** that opens `.pptx` files, shows the
slides, lets me scroll through them, and reads the speaker notes aloud when I click a
speaker button.

Single-purpose utility. It does not need to look modern — I want a plain, old-school
Windows-95-style Tkinter UI. Prioritize "works on my machine, first run" over polish.

## Environment

- Windows 10, Python 3.11+
- Microsoft PowerPoint is probably installed (use it if present, don't require it)
- Ship a `requirements.txt` and a one-line run command in the README

## Core features

1. **File → Open** a `.pptx` (also accept a path as `argv[1]`, and drag-and-drop if it's free).
2. **Slide view** — render the current slide as an image in the center pane.
3. **Navigation** — slide list sidebar, Next/Prev buttons, arrow keys, PgUp/PgDn,
   mouse wheel over the slide, and jump-to-slide by typing a number.
4. **Notes pane** — show that slide's speaker notes as scrollable text below the slide.
5. **Speak the notes** — a 🔊 button per slide in the sidebar list, plus Play/Stop in the
   notes pane. Clicking speaks that slide's notes with offline TTS.
6. **Status bar** — filename, `Slide 4 / 27`, and the current render backend.

## Slide rendering — three tiers, fall back automatically

`python-pptx` cannot render slides, only parse them. Detect what's available at startup and
use the best option, showing which one is active in the status bar:

1. **PowerPoint COM** (`pywin32`) — best fidelity.
   `Presentation.Export(out_dir, "PNG")` writes one PNG per slide. Dispatch PowerPoint with
   its window hidden, and make sure the app is quit in a `finally` so no orphan
   `POWERPNT.EXE` is left running if the export throws.
2. **LibreOffice headless** — `soffice --headless --convert-to pdf --outdir <tmp> <file>`,
   then rasterize the PDF pages with PyMuPDF (`fitz`).
3. **Pure-Python fallback** — no Office, no LibreOffice. Walk the shapes with `python-pptx`
   and draw a rough approximation on a Tk `Canvas`: white slide rect at the right aspect
   ratio, title text large at top, body text/bullets in reading order, gray placeholder
   boxes for pictures/charts/tables. Ugly is fine — it must not crash.

Cache rendered PNGs in a temp dir keyed by file path + mtime so reopening the same deck is
instant. Do the initial render on a worker thread with a "Rendering slides…" progress label
so the window isn't frozen.

## Speaker notes

Read via `python-pptx`:

```python
notes = ""
if slide.has_notes_slide:
    notes = slide.notes_slide.notes_text_frame.text
```

`has_notes_slide` must be checked first — touching `notes_slide` on a slide without one
creates it. Show a grayed-out "(no notes on this slide)" when empty, and disable that
slide's speaker button.

## Text-to-speech

Use `pyttsx3` (SAPI5 on Windows, no network, no API key).

Two things will bite you here, handle them explicitly:

- `engine.runAndWait()` **blocks**. Never call it on the Tk main thread or the UI freezes
  for the whole duration of the notes. Run speech on a dedicated worker thread fed by a
  `queue.Queue`.
- pyttsx3 engine objects are not reliably reusable across threads. Create the engine
  inside the speech thread, and treat a failed `init()` as "TTS unavailable" — disable the
  speaker buttons with a tooltip instead of crashing.

Stop must actually stop: clicking Stop, or navigating to another slide mid-playback,
cancels the current utterance (`engine.stop()` plus a flag the worker checks between
chunks). Split long notes into sentence-sized chunks so cancellation is responsive.

Add a Settings/Voice menu for voice selection and rate (`engine.getProperty('voices')`,
`setProperty('rate', n)`), persisted to a small JSON config next to the script.

## UI style — deliberately dated

Plain Tkinter, no ttk theming, no custom widget library.

- `#c0c0c0` background, `relief=RAISED, bd=2` buttons, `relief=SUNKEN, bd=2` panels
- `("MS Sans Serif", 8)` UI font, `("Courier New", 9)` for the notes text
- Real menu bar: `File (Open, Recent, Exit)`, `View (Zoom In/Out/Fit)`, `Speech (Voice, Rate, Stop)`, `Help (About)`
- Sunken status bar pinned to the bottom
- Layout: sidebar list on the left (~180px), slide image center (scales to fit on resize,
  preserving aspect), notes pane below the slide in a `PanedWindow` so I can drag the split

## Structure & quality

Keep it to a few files, not a framework:

```
ppviewer.py      # entry point + Tk UI
render.py        # backend detection, the three render tiers, PNG cache
speech.py        # TTS worker thread, queue, stop handling
requirements.txt
README.md
```

Requirements: `python-pptx`, `pyttsx3`, `Pillow`, `pywin32` (Windows only), `PyMuPDF`.

Handle these without a traceback dialog — show a plain message box and keep running:
corrupt/not-really-pptx file, `.ppt` (old format) picked, password-protected deck, zero
slides, file locked because it's open in PowerPoint, missing render backends.

Before telling me it's done, actually run it against a real `.pptx` with speaker notes and
confirm: slides render, navigation works, notes appear, audio plays, Stop stops.
