# Build prompt: PPViewer v2

PPViewer v1 is a working Python/Tkinter `.pptx` viewer that reads speaker notes
aloud with word-by-word highlighting, a seek scrubber, and a Play All mode. See
`README.md` for how it works and `PROMPT.md` for how v1 was specified.

v2 is a polish release. Three goals, in priority order. **Functionality over
cosmetics** — if the visual work threatens the interaction work, drop the visual
work.

---

## 1. Fix the dragging lag (highest priority)

Two separate problems. Do not conflate them — they have different causes and
different fixes.

### 1a. Window-move lag — the speech engine freezes the UI for 1.6 seconds

Dragging the window around feels laggy and weird. This is **confirmed, measured,
and isolated to the speech layer**.

Method: a 10ms heartbeat scheduled with `root.after`, logging the distribution of
actual gaps once per second, while a real mouse drag moved the window in five
horizontal sweeps and five vertical sweeps across the monitor. Same drag pattern,
same machine, four configurations:

| Configuration | Worst event-loop freeze |
| --- | --- |
| Bare Tk window, no image, no speech | 169 ms |
| Tk + a full-size slide image on a canvas | 68 ms |
| **PPViewer with `speech.SpeechEngine` stubbed out** | **96 ms** |
| **PPViewer as shipped** | **1605 ms** (also 1555, 530, 455, 446, 359) |

Idle baseline for reference is a flat 16.0ms, never exceeding 16.2ms over 48
seconds. During a drag the *median* actually improves to ~10ms — the damage is
entirely in multi-hundred-millisecond to 1.6-second total stalls, which is exactly
what "laggy and weird" feels like.

Read those rows carefully, because they rule things out:

- It is **not** the slide bitmap. Putting a full-size slide image on a canvas made
  dragging *better* than bare Tk (68ms). Do not go hunting for repaint cost.
- It is **not** environmental — not the VM, not software rendering. Bare Tk on this
  same machine drags fine.
- It is **not** the resize/redraw path. `<Configure>` does not fire on the canvas
  during a window move at all (measured: 0 events over 622 moves), so
  `_show_slide` is never called. **Do not "fix" the debounce and call this done.**
- Removing the speech engine and changing nothing else takes the worst freeze from
  1605ms to 96ms — a 17× improvement.

**Where to look.** `_SapiDriver.__init__` calls `pythoncom.CoInitialize()` and
`DispatchWithEvents(...)`, putting a COM **STA apartment on the TTS worker
thread**. That apartment owns a hidden message window. While idle, the worker
blocks in `self._q.get()` and therefore **never pumps its message queue** — it only
calls `PumpWaitingMessages()` inside `_SapiDriver.speak()`. An STA that does not
pump is a classic source of multi-second stalls: anything that needs to marshal
into that apartment blocks until it pumps. A real window drag puts Windows into a
modal move loop inside `DefWindowProc`, which is when this bites; a programmatic
`root.geometry()` move does not reproduce it.

Compounding it: `render.detect_backend()` → `_have_powerpoint()` calls
`win32com.client.Dispatch("PowerPoint.Application")` on the **main** thread during
`PPViewer.__init__`, which CoInitializes the main thread into an STA too. On this
machine PowerPoint isn't even installed, so that probe only ever fails — it buys
nothing and leaves the main thread in an apartment it didn't need.

Directions worth trying, cheapest first. Measure each with the heartbeat harness
rather than assuming:

1. Have the TTS worker **pump its COM message queue while idle** instead of
   blocking indefinitely on `queue.get()` — e.g. a short-timeout `get()` loop that
   calls `PumpWaitingMessages()` between polls. Cheapest and most likely fix.
2. **Don't CoInitialize the main thread.** Make the PowerPoint probe cheap and
   apartment-free (check registry / `shutil.which` style detection, or run the
   probe on a throwaway thread), so `detect_backend()` leaves the main thread alone.
3. **Create the SAPI driver lazily**, on first use rather than at construction, so
   a user who never plays audio never gets the apartment at all.
4. If SAPI tolerates it, consider `CoInitializeEx(COINIT_MULTITHREADED)` for the
   worker. Verify word events still fire — the whole highlighting feature depends
   on them.

**Success criterion:** repeat the drag harness with speech enabled and get the
worst freeze under ~150ms, in the same range as the stubbed build. Report the
before/after table.

### 1b. Resize lag — a separate, already-diagnosed problem

Dragging a window edge or a `PanedWindow` sash feels stale-then-snappy. Different
cause, also measured and certain:

- `_on_canvas_resize()` debounces with `root.after(120, self._show_slide)`,
  cancelling the pending job on every `<Configure>`. During a continuous drag the
  slide **never rescales at all** — it sits at the old size, mispositioned, then
  jumps 120ms after you stop.
- `_show_slide()` costs ~25ms: ~3ms re-opening and decoding the cached PNG **from
  disk on every redraw**, ~15ms in the LANCZOS resize, the rest in `PhotoImage` and
  canvas work. BILINEAR on the same image is ~9ms.
- `_show_slide()` also calls `canvas.delete("all")` and re-creates the image item
  every time. The Tk canvas is not double-buffered, so each redraw erases to the
  background and repaints — a one-frame flash that reads as jank independent of
  frame rate, and it fires on every slide change too.

Fix all four layers:

- **Keep one persistent canvas item.** Create the image item once, then mutate it
  with `itemconfigure(item, image=...)` + `coords(item, x, y)`. Ordering hazard:
  bind the new `PhotoImage` into the item *before* dropping the Python reference to
  the old one — `PhotoImage.__del__` calls into Tk, so releasing the old image
  while it is still assigned blanks the item.
- **Stop re-decoding from disk.** Cache the decoded `PIL.Image` per slide (small
  LRU, ~5 entries; ~2.8MB each at 1280×720 RGB, so do *not* cache a whole deck).
  Decode as `with Image.open(p) as im: im.load(); src = im.convert("RGB")` — the
  current code never closes the handle (a file lock on Windows), Pillow decodes
  lazily so today's cost hides inside the first `resize`, and the PowerPoint and
  PyMuPDF backends can emit RGBA/palette PNGs that `ImageTk.PhotoImage` would
  otherwise re-convert every frame.
- **Draw during the drag, not after it.** Use *two* timers: a **throttle** (~33ms,
  armed only if not already pending, never cancelled) that blits at drag quality,
  and a **debounce** (~100ms, always cancelled and re-armed) that fires one LANCZOS
  pass and ends the drag. Include a synchronous-blit escape hatch when the throttle
  interval has already elapsed — during the Windows modal resize loop Tcl services
  timers from inside `DefWindowProc` and they can be starved by the `WM_SIZE`
  firehose. Never use `after_idle` for frames; idle callbacks are starved outright
  while Configure events keep arriving.
- **Make the quality ladder adaptive.** Time each drag blit and fall back to a
  cheaper filter if frames overrun budget, resetting next drag. `NEAREST` is the
  genuinely cheap tier (4–5× cheaper than LANCZOS); BILINEAR's edge is real but
  smaller than it looks and varies by machine. Navigation and zoom always render at
  full quality immediately.

**Do not reach for `Image.draft()` or `Image.reduce()`.** Both were checked against
this project's actual cache files: `draft()` is a JPEG-only DCT hook and returns
`None` for PNG; `reduce()` takes integer factors only (`reduce(1.5)` raises
`TypeError`), so it never applies to the 0.7–0.95 scales fit-to-window produces.

A **pre-scaled cache** keyed by `(slide, w, h)` is worth adding, but be honest about
where it pays: ~0% hit rate during a drag, since every frame is a different size. It
pays for navigation at a fixed window size and for bouncing between `ZOOM_STEPS`.
Cache full-quality results only. Also consider `photo.paste(img)` to reuse an
existing `PhotoImage` in place when the target size is unchanged.

**Detecting drag start/end.** For window-edge resize, Tk exposes no
`WM_ENTERSIZEMOVE`/`WM_EXITSIZEMOVE` — don't subclass the WndProc. Drag start = the
first `<Configure>` while not already dragging; drag end = the settle timer firing.

For `PanedWindow` sashes: the sash is drawn by the PanedWindow itself rather than
being a child widget, so `<ButtonPress-1>` on it is delivered to the PanedWindow.
Distinguish a sash press with `PanedWindow.identify(x, y)`, which returns a
non-empty tuple only over a sash or handle. Bind with `add="+"` and **never return
`"break"`** — the widget's own class bindings implement the drag, and shadowing them
breaks sash dragging entirely. **Try `tk.PanedWindow(..., opaqueresize=False)`
first**: it draws a rubber-band line and reconfigures children only on release,
removing the sash-drag cost with no event plumbing, and it is *more* period-accurate
for the Win95 look this app is going for.

### 1c. Two existing bugs in this area — both confirmed by reading the code

- **Resizing while zoomed does nothing.** `_on_canvas_resize` early-returns when
  `self.zoom is not None`, so in zoom mode the image is never re-centred and
  `scrollregion` is never updated — and nothing else calls `_show_slide` to repair
  it, so it stays wrong for the session. The refactor fixes this naturally: when
  zoomed, pixel content doesn't change on resize, so run a geometry-only path
  (update `coords` and `scrollregion`, no resample) synchronously.
- **`self._resize_job` is never cancelled on exit.** `on_close` cancels
  `_autoplay_job` only, so a pending `_show_slide` can fire after `root.destroy()`.
  Adding throttle and settle timers makes this worse. Keep timer ids in one dict
  with a `_cancel_all()` helper called from `on_close` and `open_file`, and guard
  every timer callback with the existing `self._closing` flag.

Also latch `event.width`/`event.height` in the `<Configure>` handler rather than
calling `winfo_width()` at blit time — during the modal resize loop `winfo_*` can lag
the event. Keep the existing size clamps; the canvas transiently reports width 1
during a drag and `resize` raises on a zero dimension.

---

## 2. Speaking speed levels

Speed currently lives in the Speech menu as four presets and is undiscoverable.

- Put a **speed slider in the toolbar with a live readout** showing e.g. `1.0x`.
- Range roughly `0.5x`–`2.0x`. `1.0x` is the default and should sit at a detent the
  slider settles onto naturally.
- **Applies immediately, including mid-utterance** where the driver allows it.
- Persist to the existing config file alongside the chosen voice.
- Keep the menu entries in sync so both routes agree.

Implementation notes: `SpeechEngine.set_rate()` takes words-per-minute and posts a
`("config", ...)` message to the speech worker; `_wpm_to_sapi()` maps WPM onto SAPI's
`-10..10` scale. Map the `x` multiplier onto WPM with `1.0x` = the current default
(175–200 WPM) so existing saved configs stay sane. Config messages survive a `stop()`
drain by design — don't regress that.

---

## 3. Friendlier look — a light touch only

Keep the layout, the panes, and the Win95 bones. Do not restyle into a flat modern
theme.

- Lighter background than the current `#c0c0c0` battleship gray; keep raised/sunken
  reliefs so it still reads as the same app.
- More padding and breathing room between toolbar, panes, and status bar.
- A cleaner UI font (Segoe UI) in place of MS Sans Serif; keep the monospace notes
  font.
- Clearer button labels and consistent sizing.
- Keep the current highlight colors — navy/white on the spoken word with dimmed gray
  behind it is legible and works.

---

## Out of scope for v2

Sidebar slide thumbnails were considered and deliberately left out; the user chose to
keep the text-only sidebar. If ever wanted, generate them from the already-rendered
PNGs in the existing cache (never re-render from python-pptx), store them in a
*subdirectory* of the cache dir, and drip them in one `after(0)` at a time behind
placeholders.

Worth knowing but not required: the on-disk render cache under `%TEMP%` is unbounded
and never pruned, so every edit to a deck leaves another directory behind.

---

## Constraints

- Same dependency set. Nothing new downloaded or installed at runtime.
- The word-highlighting offset contract is load-bearing and must not regress: notes
  are spoken with `SVSF_IS_NOT_XML`; `Deck.notes()` normalizes line endings once at
  the source so displayed and spoken strings stay byte-identical; and stale SAPI word
  events are drained before the next utterance installs its callback, because SAPI
  restarts stream numbering after a purge and leftover events cannot be filtered
  after the fact (see `_flush_stale_events`). **Any change to the COM apartment model
  in §1a must be re-verified against this.**
- Utterance tokens gate every speech callback — superseded utterances must keep being
  ignored.
- All Tk and `PhotoImage` work stays on the main thread; `PhotoImage.__del__` calls
  into Tk, so even releasing one on a worker thread is a bug. Any async image work
  hands back PIL Images and carries a generation token checked before touching Tk —
  copy the existing `self._utt` idiom and `if deck is not self.deck: return`.
- Preserve existing behavior: Play All, seek-by-drag and click-to-seek, Stop / `Esc`,
  and the OneCore voice enumeration that turns 2 system voices into 5.

---

## Before saying it is done

Run against a real `.pptx` with speaker notes and confirm:

- **The drag harness passes.** Re-run the 10ms-heartbeat test with a real mouse drag
  (five horizontal sweeps, five vertical) and report the worst freeze before and
  after. Programmatic `root.geometry()` moves do **not** reproduce the bug — it only
  appears under a genuine drag, because that is what enters the Windows modal move
  loop. A fix that only shows improvement under scripted moves has not been tested.
- Resizing the window and dragging the pane divider both track the drag smoothly.
- The speed slider changes the voice immediately, including mid-sentence.
- Word highlighting still lands on the correct words after seeking and across Play
  All slide transitions — this is the feature most at risk from §1a.
