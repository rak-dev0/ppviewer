# PPViewer

**Open a PowerPoint and *listen* to it — no Microsoft Office needed.**

PPViewer is a little desktop app that opens `.pptx` files, shows the slides, and
reads the speaker notes out loud. It runs on Windows, Linux, and macOS. The
interface looks dated on purpose — I cared about the two things it actually does
working reliably, not about making it pretty.

![PPViewer reading a slide's notes aloud](screenshot.png)

## Why I built this

It came out of a few small annoyances:

- I wanted to *hear* a lecture deck instead of reading it. Sometimes you just want
  the notes read to you while you look at the slides.
- I didn't want to install a whole Office suite. On my Windows machine Office is a
  lot of weight and background services for something I open now and then — I'd
  rather not have it slowing the machine down just to look at a `.pptx`.
- If you're on Linux, there's a good chance you don't have Office at all, and
  opening a classmate's slides shouldn't force you to.
- Some lecturers are just hard to follow — a strong accent, a fast mumble, a bad
  mic. Having the notes read back in a plain, even voice genuinely helps.

So this is a PowerPoint viewer built around those cases. No Office, nothing fancy —
open the file and go.

## What it does

- Opens `.pptx` and renders the slides, no Office required.
- Reads the speaker notes aloud, highlighting each word as it's spoken so you can
  follow along or find the line you missed.
- A sidebar of every slide — click to jump, or hit the ► next to a slide to jump
  and start reading it.
- Lays the notes out like a page (proper spacing, a readable font) and turns the
  page on its own as the reading moves past the bottom.
- Drag the position bar, or click any word in the notes, to start reading from
  there.
- "Play All" reads the whole deck straight through and skips slides with no notes.
- A speed slider (0.5×–2.0×) you can nudge while it's talking — slow down a dense
  slide, speed through a familiar one.
- Male and female voices, remembered between runs.

That's about it, on purpose. No presenter mode, no editing, no accounts, no cloud.

## Getting started

```bash
pip install -r requirements.txt
python ppviewer.py            # then File → Open
python ppviewer.py deck.pptx  # or open a file straight away
```

The base install is small (`python-pptx`, `Pillow`, `pyttsx3`) so you can view
slides right away. Two optional add-ons make it nicer:

```bash
pip install PyMuPDF     # exact slides when LibreOffice is installed
pip install piper-tts   # natural-sounding neural voices (Windows, ~200MB)
```

## How it draws the slides

`python-pptx` can read a deck but not draw it, so PPViewer figures out the best way
to render on your machine and just uses it — it tells you which one in the status
bar:

1. **Microsoft PowerPoint** — if you happen to have it (Windows). Exact, obviously.
2. **LibreOffice**, run quietly in the background — this is how you get
   pixel-perfect slides *without* Office, on any OS. Install LibreOffice (it's
   free) and PPViewer picks it up automatically. This is the one I'd recommend.
3. **Built-in renderer** — if you have neither, it draws a rough version itself:
   text, bullets, images, tables, and boxes where charts go. It won't nail
   gradients or animations, but it needs zero setup and works everywhere.

Slides show up as they finish — the first one in about a tenth of a second instead
of waiting for the whole deck — and they're cached, so reopening a file is instant.

## The voices

- On **Windows**, it uses the built-in system voices, and can optionally use neural
  voices (Piper) that sound close to a real person — it offers to download them the
  first time you pick one.
- On **Linux/macOS**, it uses the system speech engine. If there isn't one
  installed, narration just turns itself off and the viewer still works — reading
  aloud is a bonus, not a requirement.

## Shortcuts

| Key | Does |
| --- | --- |
| `←` `→` `↑` `↓` `PgUp` `PgDn` `Space` | Prev / next slide |
| `Home` / `End` | First / last slide |
| Mouse wheel | Scroll a zoomed slide, otherwise change slide |
| `Ctrl`+wheel, `Ctrl` `+` / `-` | Zoom |
| `Ctrl+0` | Fit to window |
| `Ctrl+O` | Open |
| `F5` | Play all |
| `Esc` | Stop reading |

## Things it doesn't do (yet)

- **`.pptx` only.** The old `.ppt` format isn't supported — re-save it as `.pptx`.
  Password-protected files won't open.
- **The built-in renderer is approximate.** For exact slides, install LibreOffice;
  the app nudges you about this when it matters.
- **Neural voices are Windows-only right now.** The synthesis part works
  everywhere — I just haven't wired up audio playback on the other platforms yet,
  so they fall back to the system voice.

## Requirements

Python 3.9+. Core: `python-pptx`, `Pillow`, `pyttsx3` (plus `pywin32` on Windows).
Optional: `PyMuPDF` for the LibreOffice backend, `piper-tts` for neural voices.

## Credits

Made by Layne Fester, with help from Claude (Anthropic's AI assistant).
