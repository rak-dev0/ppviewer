"""Per-user config / data / cache directories, one place, all platforms.

Hand-rolled rather than pulling in platformdirs - three modules need the same
handful of paths and the rules are short. Everything lands under a "ppviewer"
subdirectory so the app owns a tidy corner of each location.

Why this exists: config used to be written next to the script, which fails on a
read-only install and ignores platform conventions.
"""

import os
import sys

_APP = "ppviewer"


def _base(win_env, xdg_env, xdg_default, mac_sub):
    if sys.platform == "win32":
        root = os.environ.get(win_env) or os.path.expanduser("~")
    elif sys.platform == "darwin":
        root = os.path.join(os.path.expanduser("~"), "Library", mac_sub)
    else:
        root = os.environ.get(xdg_env) or os.path.join(
            os.path.expanduser("~"), *xdg_default)
    return os.path.join(root, _APP)


def user_config_dir():
    """Small settings: chosen voice, speed, recent files."""
    return _base("APPDATA", "XDG_CONFIG_HOME", (".config",), "Preferences")


def user_data_dir():
    """Larger persistent assets: downloaded neural voice models."""
    return _base("LOCALAPPDATA", "XDG_DATA_HOME", (".local", "share"),
                 "Application Support")


def user_cache_dir():
    """Regenerable: rendered slide PNGs."""
    return _base("LOCALAPPDATA", "XDG_CACHE_HOME", (".cache",), "Caches")


def ensure(path):
    """Create the directory if missing; return it either way."""
    try:
        os.makedirs(path, exist_ok=True)
    except OSError:
        pass
    return path
