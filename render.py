"""Slide rendering backends for PPViewer.

Three tiers, best-first:
  1. PowerPoint COM (pywin32)  - exact fidelity, needs Office installed
  2. LibreOffice headless      - good fidelity, needs soffice on PATH
  3. Pure-Python (python-pptx + Pillow) - approximate, always works

All three expose the same contract: give me a .pptx path, get back a list of
PNG paths, one per slide.
"""

import glob
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.util import Emu

import paths

EMU_PER_INCH = 914400
EMU_PER_POINT = 12700        # 914400 / 72
RENDER_WIDTH = 1280          # px; slide height follows the deck aspect ratio
CACHE_ROOT = os.path.join(paths.user_cache_dir(), "slides")


# --------------------------------------------------------------------------
# backend detection
# --------------------------------------------------------------------------

def _have_powerpoint():
    """Detect PowerPoint by ProgID, WITHOUT touching COM.

    Windows only: winreg does not exist elsewhere, and an unguarded import here
    used to crash the app on startup on Linux (this runs from PPViewer.__init__).
    Dispatching the COM object instead would CoInitialize the main thread into an
    STA it never needs, which worsened window-drag freezes, so a registry lookup
    answers the same question and leaves the thread alone.
    """
    if sys.platform != "win32":
        return False
    import winreg
    for hive in (winreg.HKEY_CLASSES_ROOT,):
        try:
            with winreg.OpenKey(hive, r"PowerPoint.Application\CurVer"):
                return True
        except OSError:
            continue
    return False


def _find_soffice():
    """Locate LibreOffice's soffice binary across Windows, Linux and macOS.

    LibreOffice is the path to exact-fidelity slides without Office, so it is
    worth finding wherever it hides. PATH first, then the usual install spots.
    """
    for name in ("soffice", "soffice.exe", "libreoffice"):
        exe = shutil.which(name)
        if exe:
            return exe

    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice", "/usr/bin/libreoffice",
        "/usr/local/bin/soffice", "/snap/bin/libreoffice",
        "/opt/libreoffice/program/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    candidates += sorted(glob.glob("/opt/libreoffice*/program/soffice"))
    for cand in candidates:
        if os.path.exists(cand):
            return cand
    return None


def detect_backend():
    """Return (backend_id, human_label). Cheap enough to call once at startup."""
    if _have_powerpoint():
        return "powerpoint", "PowerPoint"
    if _find_soffice():
        return "libreoffice", "LibreOffice"
    return "builtin", "Built-in (approximate)"


# --------------------------------------------------------------------------
# cache
# --------------------------------------------------------------------------

def _cache_dir(path, backend):
    """Cache key is path + mtime + size + backend, so edits invalidate cleanly."""
    st = os.stat(path)
    key = f"{os.path.abspath(path)}|{st.st_mtime_ns}|{st.st_size}|{backend}"
    digest = hashlib.sha1(key.encode("utf-8")).hexdigest()[:16]
    return os.path.join(CACHE_ROOT, digest)


def _cached_pngs(d):
    if not os.path.isdir(d):
        return None
    pngs = sorted(
        (f for f in os.listdir(d) if f.lower().endswith(".png")),
        key=lambda f: int("".join(c for c in f if c.isdigit()) or 0),
    )
    return [os.path.join(d, f) for f in pngs] if pngs else None


# --------------------------------------------------------------------------
# tier 1: PowerPoint COM
# --------------------------------------------------------------------------

def _render_powerpoint(path, out_dir, width, height, progress, on_slide):
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    app = None
    pres = None
    try:
        progress("Starting PowerPoint...")
        app = win32com.client.Dispatch("PowerPoint.Application")
        # PowerPoint refuses to be fully hidden in some builds; ignore if it objects.
        try:
            app.Visible = False
        except Exception:
            pass
        pres = app.Presentations.Open(
            os.path.abspath(path), ReadOnly=True, Untitled=False, WithWindow=False
        )
        progress("Exporting slides...")
        pres.Export(os.path.abspath(out_dir), "PNG", width, height)
    finally:
        # Always tear down, or POWERPNT.EXE is orphaned in the background.
        for closer in (
            lambda: pres.Close() if pres is not None else None,
            lambda: app.Quit() if app is not None else None,
            pythoncom.CoUninitialize,
        ):
            try:
                closer()
            except Exception:
                pass
    # Export writes every PNG at once, so there is nothing to stream; announce
    # them after the fact so the UI can show slide 1 without special-casing.
    imgs = _cached_pngs(out_dir) or []
    for i, dest in enumerate(imgs):
        on_slide(i, dest)
    return imgs


# --------------------------------------------------------------------------
# tier 2: LibreOffice -> PDF -> PNG
# --------------------------------------------------------------------------

def _render_libreoffice(path, out_dir, width, progress, on_slide):
    import fitz  # PyMuPDF

    soffice = _find_soffice()
    progress("Converting via LibreOffice...")
    # A private profile dir is essential: without it, `soffice --headless`
    # silently attaches to an already-running LibreOffice (very common on a
    # class laptop) and the conversion then fails or hangs. A throwaway
    # UserInstallation forces a fresh, isolated instance.
    profile = tempfile.mkdtemp(prefix="ppviewer_lo_")
    profile_url = "file:///" + os.path.abspath(profile).replace(os.sep, "/").lstrip("/")
    try:
        subprocess.run(
            [soffice, "-env:UserInstallation=" + profile_url,
             "--headless", "--norestore", "--convert-to", "pdf",
             "--outdir", out_dir, os.path.abspath(path)],
            check=True, timeout=180,
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    pdfs = [f for f in os.listdir(out_dir) if f.lower().endswith(".pdf")]
    if not pdfs:
        raise RuntimeError("LibreOffice produced no PDF")

    pdf_path = os.path.join(out_dir, pdfs[0])
    doc = fitz.open(pdf_path)
    out = []
    try:
        for i, page in enumerate(doc):
            progress(f"Rendering slide {i + 1} of {len(doc)}...")
            zoom = width / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom))
            dest = os.path.join(out_dir, f"slide{i + 1}.png")
            pix.save(dest)
            out.append(dest)
            on_slide(i, dest)      # let the UI show this page immediately
    finally:
        doc.close()
    os.remove(pdf_path)
    return out


# --------------------------------------------------------------------------
# tier 3: built-in approximate renderer
# --------------------------------------------------------------------------

_FONT_CACHE = {}


def _font(size, bold=False, italic=False):
    size = max(8, int(size))
    key = (size, bold, italic)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    names = {
        (False, False): ["arial.ttf", "segoeui.ttf", "DejaVuSans.ttf"],
        (True, False): ["arialbd.ttf", "segoeuib.ttf", "DejaVuSans-Bold.ttf"],
        (False, True): ["ariali.ttf", "segoeuii.ttf", "DejaVuSans-Oblique.ttf"],
        (True, True): ["arialbi.ttf", "segoeuiz.ttf", "DejaVuSans-BoldOblique.ttf"],
    }[(bold, italic)]
    f = None
    for n in names:
        try:
            f = ImageFont.truetype(n, size)
            break
        except Exception:
            continue
    if f is None:
        f = ImageFont.load_default()
    _FONT_CACHE[key] = f
    return f


def _pt_px(pt, scale):
    """Font points -> pixels. Points must go through EMU first; `scale` is the
    EMU->pixel factor, so applying it to a raw point value gives ~0."""
    return max(6.0, float(pt) * EMU_PER_POINT * scale)


def _text_w(draw, s, font):
    try:
        return draw.textlength(s, font=font)
    except Exception:
        return len(s) * font.size * 0.5


def _wrap(draw, text, font, max_w):
    """Greedy word wrap; falls back to per-character breaking for long tokens."""
    lines = []
    for para in text.split("\n"):
        if not para.strip():
            lines.append("")
            continue
        cur = ""
        for word in para.split():
            trial = f"{cur} {word}".strip()
            if _text_w(draw, trial, font) <= max_w or not cur:
                cur = trial
            else:
                lines.append(cur)
                cur = word
        if cur:
            lines.append(cur)
    return lines


def _rgb(color_obj):
    """Extract an (r,g,b) tuple, or None. Theme colors raise - that's expected."""
    try:
        rgb = color_obj.rgb
        return (rgb[0], rgb[1], rgb[2])
    except Exception:
        return None


def _default_pt(shape):
    """Guess a font size when the XML doesn't state one (inherited from layout)."""
    try:
        ph = shape.placeholder_format.type
        name = str(ph)
        if "TITLE" in name:
            return 40
        if "SUBTITLE" in name:
            return 24
    except Exception:
        pass
    return 18


def _draw_text_frame(draw, shape, box, scale):
    x0, y0, x1, y1 = box
    pad = max(4, int(0.05 * EMU_PER_INCH * scale))
    avail_w = max(10, (x1 - x0) - 2 * pad)
    y = y0 + pad
    default_pt = _default_pt(shape)

    for para in shape.text_frame.paragraphs:
        runs = [r for r in para.runs if r.text]
        text = "".join(r.text for r in runs) or para.text
        if not text.strip():
            y += int(_pt_px(default_pt, scale) * 0.6)
            continue

        first = runs[0] if runs else None
        pt = default_pt
        bold = italic = False
        color = (0, 0, 0)
        if first is not None:
            if first.font.size is not None:
                pt = first.font.size.pt
            bold = bool(first.font.bold)
            italic = bool(first.font.italic)
            color = _rgb(first.font.color) or (0, 0, 0)

        px = _pt_px(pt, scale)
        font = _font(px, bold, italic)
        line_h = int(px * 1.25)

        indent = int(para.level * 0.25 * EMU_PER_INCH * scale)
        bullet = para.level > 0 or (
            len(shape.text_frame.paragraphs) > 1 and default_pt <= 18
        )
        prefix = "•  " if bullet else ""

        lines = _wrap(draw, prefix + text, font, avail_w - indent)
        align = str(para.alignment or "")
        for i, line in enumerate(lines):
            if y + line_h > y1 + pad:      # overflow the shape - stop drawing
                return
            lx = x0 + pad + indent
            if "CENTER" in align:
                lx = x0 + ((x1 - x0) - _text_w(draw, line, font)) / 2
            elif "RIGHT" in align:
                lx = x1 - pad - _text_w(draw, line, font)
            elif i > 0 and prefix:
                lx += _text_w(draw, prefix, font)   # hanging indent under bullet
            draw.text((lx, y), line, font=font, fill=color)
            y += line_h
        y += int(line_h * 0.25)


def _draw_picture(img, shape, box):
    from io import BytesIO
    x0, y0, x1, y1 = box
    w, h = max(1, x1 - x0), max(1, y1 - y0)
    try:
        pic = Image.open(BytesIO(shape.image.blob))
        pic = pic.convert("RGBA")
        pic.thumbnail((w, h), Image.LANCZOS)
        img.paste(pic, (x0 + (w - pic.width) // 2, y0 + (h - pic.height) // 2), pic)
        return True
    except Exception:
        return False   # EMF/WMF and friends - caller draws a placeholder


def _draw_table(draw, shape, box, scale):
    x0, y0, x1, y1 = box
    tbl = shape.table
    rows, cols = len(tbl.rows), len(tbl.columns)
    if not rows or not cols:
        return
    ch, cw = (y1 - y0) / rows, (x1 - x0) / cols
    font = _font(_pt_px(12, scale))
    line_h = font.size * 1.2
    for r in range(rows):
        for c in range(cols):
            cx0, cy0 = x0 + c * cw, y0 + r * ch
            draw.rectangle([cx0, cy0, cx0 + cw, cy0 + ch],
                           outline=(120, 120, 120), fill=(255, 255, 255))
            txt = tbl.cell(r, c).text.strip()
            if txt:
                for i, line in enumerate(_wrap(draw, txt, font, cw - 8)):
                    ly = cy0 + 4 + i * line_h
                    if ly + font.size > cy0 + ch:
                        break
                    draw.text((cx0 + 4, ly), line, font=font, fill=(0, 0, 0))


def _draw_shape(img, draw, shape, scale, sw, sh):
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for sub in shape.shapes:
            _draw_shape(img, draw, sub, scale, sw, sh)
        return

    try:
        x0 = int((shape.left or 0) * scale)
        y0 = int((shape.top or 0) * scale)
        x1 = x0 + int((shape.width or 0) * scale)
        y1 = y0 + int((shape.height or 0) * scale)
    except Exception:
        return
    if x1 <= x0 or y1 <= y0:
        return
    box = (x0, y0, x1, y1)

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        if not _draw_picture(img, shape, box):
            draw.rectangle(box, fill=(225, 225, 225), outline=(150, 150, 150))
            draw.text((x0 + 8, y0 + 8), "[image]", font=_font(_pt_px(14, scale)),
                      fill=(110, 110, 110))
        return

    if shape.has_table:
        _draw_table(draw, shape, box, scale)
        return

    if shape.shape_type in (MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA):
        label = "[chart]" if shape.shape_type == MSO_SHAPE_TYPE.CHART else "[media]"
        draw.rectangle(box, fill=(235, 235, 240), outline=(150, 150, 150))
        draw.text((x0 + 8, y0 + 8), label, font=_font(_pt_px(14, scale)),
                  fill=(110, 110, 110))
        return

    # Solid-filled autoshape: paint it behind any text it carries.
    try:
        if shape.fill.type is not None and int(shape.fill.type) == 1:
            fill = _rgb(shape.fill.fore_color)
            if fill:
                draw.rectangle(box, fill=fill)
    except Exception:
        pass

    if shape.has_text_frame:
        _draw_text_frame(draw, shape, box, scale)


def _render_builtin(path, out_dir, progress, on_slide):
    prs = Presentation(path)
    sw = prs.slide_width or Emu(12192000)
    sh = prs.slide_height or Emu(6858000)
    scale = RENDER_WIDTH / float(sw)
    px_w, px_h = RENDER_WIDTH, max(1, int(sh * scale))

    out = []
    total = len(prs.slides)
    for i, slide in enumerate(prs.slides):
        progress(f"Rendering slide {i + 1} of {total}...")
        img = Image.new("RGB", (px_w, px_h), (255, 255, 255))
        draw = ImageDraw.Draw(img)
        for shape in slide.shapes:
            try:
                _draw_shape(img, draw, shape, scale, sw, sh)
            except Exception:
                continue    # one bad shape must not lose the whole slide
        draw.rectangle([0, 0, px_w - 1, px_h - 1], outline=(160, 160, 160))
        dest = os.path.join(out_dir, f"slide{i + 1}.png")
        img.save(dest)
        out.append(dest)
        on_slide(i, dest)      # slide 1 can display while the rest render
    return out


# --------------------------------------------------------------------------
# public API
# --------------------------------------------------------------------------

class Deck:
    """A loaded presentation: notes, titles, and lazily-rendered slide images."""

    def __init__(self, path):
        self.path = os.path.abspath(path)
        self.prs = Presentation(self.path)
        self.slides = list(self.prs.slides)
        self.images = []
        self.backend_label = ""

    def __len__(self):
        return len(self.slides)

    def notes(self, i):
        """Speaker notes for slide i, or '' if the slide has none."""
        slide = self.slides[i]
        # has_notes_slide must be checked first: touching .notes_slide on a
        # slide without one silently creates it and dirties the file.
        if not slide.has_notes_slide:
            return ""
        tf = slide.notes_slide.notes_text_frame
        if tf is None:
            return ""
        # Normalize line breaks once, here. The word-highlighting maps SAPI
        # character offsets onto Tk Text indices, which only lines up while the
        # displayed string and the spoken string are byte-for-byte identical -
        # so every caller must get the same normalized text. python-pptx emits
        # \v for a soft line break inside a notes paragraph, which Tk would
        # otherwise draw as a control glyph.
        return (tf.text or "").replace("\r\n", "\n").replace("\r", "\n") \
                              .replace("\v", "\n").strip()

    def title(self, i):
        """Best-effort short label for the sidebar."""
        slide = self.slides[i]
        try:
            if slide.shapes.title is not None:
                t = (slide.shapes.title.text or "").strip()
                if t:
                    return " ".join(t.split())[:40]
        except Exception:
            pass
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                return " ".join(shape.text_frame.text.split())[:40]
        return "(untitled)"

    def render(self, backend, progress=lambda m: None, on_slide=None):
        """Render all slides to PNGs, using the cache when it's warm.

        `on_slide(index, path)` fires as each slide becomes available so the UI
        can show slide 1 without waiting for the whole deck. It also populates
        self.images incrementally, so navigation to an already-rendered slide
        works while later ones are still cooking.
        """
        notify = on_slide or (lambda i, p: None)
        out_dir = _cache_dir(self.path, backend)
        cached = _cached_pngs(out_dir)
        if cached and len(cached) == len(self.slides):
            self.images = cached
            for i, p in enumerate(cached):
                notify(i, p)
            return cached

        os.makedirs(out_dir, exist_ok=True)
        sw = self.prs.slide_width or Emu(12192000)
        sh = self.prs.slide_height or Emu(6858000)
        px_h = max(1, int(RENDER_WIDTH * sh / float(sw)))

        order = {"powerpoint": ["powerpoint", "libreoffice", "builtin"],
                 "libreoffice": ["libreoffice", "builtin"],
                 "builtin": ["builtin"]}[backend]

        last_err = None
        for attempt in order:
            # Reset per attempt: a tier that fails partway must not leave its
            # slides in self.images for the next tier to inherit.
            self.images = []

            def emit(i, dest):
                self.images.append(dest)
                notify(i, dest)

            try:
                if attempt == "powerpoint":
                    imgs = _render_powerpoint(self.path, out_dir, RENDER_WIDTH,
                                              px_h, progress, emit)
                elif attempt == "libreoffice":
                    imgs = _render_libreoffice(self.path, out_dir, RENDER_WIDTH,
                                               progress, emit)
                else:
                    imgs = _render_builtin(self.path, out_dir, progress, emit)
                if imgs:
                    self.images = imgs
                    self.backend_label = {"powerpoint": "PowerPoint",
                                          "libreoffice": "LibreOffice",
                                          "builtin": "Built-in (approximate)"}[attempt]
                    return imgs
                last_err = RuntimeError(f"{attempt} rendered nothing")
            except Exception as e:
                last_err = e
                self.images = []
                for f in _cached_pngs(out_dir) or []:
                    try:
                        os.remove(f)
                    except Exception:
                        pass
        self.images = []
        raise RuntimeError(f"All render backends failed: {last_err}")
