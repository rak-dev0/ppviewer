"""Neural voice models for PPViewer.

Wraps Piper's own downloader and tells the app which models are on disk. Models
live outside the repo, under %LOCALAPPDATA%\\ppviewer\\voices, because each one is
~60MB.

Nothing here imports piper at module level: pulling in onnxruntime costs a couple
of seconds, and the app must start without paying that unless a neural voice is
actually used.
"""

import os
import pathlib
import sys

import paths

PREFIX = "piper:"

# (model name, display name, gender). Medium quality: ~60MB each, 22.05kHz, and
# comfortably faster than realtime to synthesize on CPU.
CATALOG = [
    ("en_US-ryan-medium", "Ryan", "male"),
    ("en_US-amy-medium", "Amy", "female"),
]

DOWNLOAD_SOURCE = "huggingface.co/rhasspy/piper-voices"
APPROX_MB = 61


def voices_dir():
    return pathlib.Path(paths.user_data_dir()) / "voices"


def piper_available():
    """True when neural voices can actually be synthesized AND played here.

    Gated on Windows this round: Piper synthesis is cross-platform, but the
    playback path (winsound) is not yet, so offering a download on Linux would
    hand the user a voice they can't hear. Degrade quietly instead.
    """
    if sys.platform != "win32":
        return False
    try:
        import piper  # noqa: F401
        return True
    except Exception:
        return False


def model_path(name):
    return voices_dir() / f"{name}.onnx"


def is_downloaded(name):
    """A model is usable only with its config beside it."""
    p = model_path(name)
    return p.exists() and p.with_suffix(".onnx.json").exists()


def installed():
    return [(n, label, gender) for n, label, gender in CATALOG if is_downloaded(n)]


def missing():
    return [(n, label, gender) for n, label, gender in CATALOG if not is_downloaded(n)]


def voice_id(name):
    return PREFIX + name


def name_from_id(vid):
    return vid[len(PREFIX):] if vid.startswith(PREFIX) else None


def label_for(name):
    for n, label, gender in CATALOG:
        if n == name:
            return label, gender
    return name, ""


def download(name, on_progress=None):
    """Fetch one model. Blocking - call from a worker thread, never from Tk."""
    from piper.download_voices import download_voice
    d = voices_dir()
    d.mkdir(parents=True, exist_ok=True)
    if on_progress:
        on_progress(f"Downloading {label_for(name)[0]} voice (~{APPROX_MB}MB)...")
    download_voice(name, d)
    if not is_downloaded(name):
        raise RuntimeError(f"{name} downloaded but files are missing")
    if on_progress:
        on_progress(f"{label_for(name)[0]} voice ready")
