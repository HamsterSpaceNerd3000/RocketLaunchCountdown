import ctypes
import hashlib
import json
import os
import re
import sys
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

import requests
import tkinter.font as tkfont

from path_handler import get_config_folder

FONT_DIR = get_config_folder() / 'fonts'
FONT_DIR.mkdir(parents=True, exist_ok=True)

# Keep font buffers registered for the life of the process.
_REGISTERED = set()
FR_PRIVATE = 0x10


def parse_font_url(url):
    """Return a Google Fonts family name from a supported URL."""
    url = url.strip()

    if not url:
        return ""

    parsed = urlparse(url)
    host = (parsed.hostname or "").lower()

    if parsed.scheme != "https":
        raise ValueError("Font URL must use HTTPS.")

    if host == "fonts.google.com":
        match = re.match(r"^/specimen/([^/]+)", parsed.path)
        if not match:
            raise ValueError("Expected a Google Fonts specimen URL.")
        return unquote(match.group(1)).replace("+", " ").strip()

    if host == "fonts.googleapis.com":
        family = parse_qs(parsed.query).get("family", [""])[0]
        family = family.split(":")[0].replace("+", " ").strip()
        if family:
            return family

    raise ValueError("Unsupported Google Fonts URL.")


def _font_slug(family):
    return re.sub(r"[^a-z0-9]", "", family.lower())


def _get_font_metadata(family):
    """Find a font directory in the official Google Fonts repository."""
    slug = _font_slug(family)

    for category in ("ofl", "apache", "ufl"):
        api_url = (
            "https://api.github.com/repos/google/fonts/contents/"
            f"{category}/{slug}"
        )

        response = requests.get(
            api_url,
            headers={"Accept": "application/vnd.github+json"},
            timeout=15
        )

        if response.status_code == 404:
            continue

        response.raise_for_status()
        entries = response.json()

        if isinstance(entries, list):
            return entries

    raise ValueError(
        f"Could not find a TTF download for '{family}' "
        "in the Google Fonts repository."
    )


def _select_font_file(entries):
    files = [
        item for item in entries
        if item.get("type") == "file"
        and item.get("name", "").lower().endswith(".ttf")
    ]

    if not files:
        raise ValueError(
            "This font has no supported TTF file. "
            "Try another Google Fonts family."
        )

    def priority(item):
        name = item["name"].lower()

        return (
            0 if "regular" in name else 1,
            0 if "[" in name else 1,
            0 if "variable" in name else 1,
            name
        )

    return sorted(files, key=priority)[0]


def _download_font(family):
    """Download and cache a TTF file."""
    digest = hashlib.sha256(
        family.lower().encode("utf-8")
    ).hexdigest()[:12]

    destination = FONT_DIR / f"{_font_slug(family)}_{digest}.ttf"

    if destination.exists() and destination.stat().st_size > 0:
        return destination

    entries = _get_font_metadata(family)
    item = _select_font_file(entries)
    download_url = item.get("download_url")

    if not download_url:
        raise ValueError("The font download URL is unavailable.")

    response = requests.get(download_url, timeout=30)
    response.raise_for_status()

    content = response.content

    # TrueType and OpenType font signatures.
    if content[:4] not in (b"\x00\x01\x00\x00", b"OTTO", b"true"):
        raise ValueError("Downloaded file is not a valid font.")

    temporary = destination.with_suffix(".tmp")
    temporary.write_bytes(content)
    os.replace(temporary, destination)

    return destination


def _register_windows_font(path):
    """Register a font privately for this Windows process."""
    path = str(Path(path).resolve())

    if path in _REGISTERED:
        return

    result = ctypes.windll.gdi32.AddFontResourceExW(
        path,
        FR_PRIVATE,
        None
    )

    if result == 0:
        raise RuntimeError("Windows could not register the font.")

    _REGISTERED.add(path)


def load_google_font(url, root):
    """
    Download, register and resolve a font family.

    Returns the Tk-visible font family name.
    An empty URL returns None.
    """
    if not url.strip():
        return None

    if sys.platform != "win32":
        raise RuntimeError(
            "Automatic Google Fonts registration currently "
            "supports Windows only."
        )

    family = parse_font_url(url)
    path = _download_font(family)

    _register_windows_font(path)

    # Ask Tk to refresh its font list after registration.
    root.update_idletasks()

    available = tkfont.families(root)
    lookup = {name.casefold(): name for name in available}

    resolved = lookup.get(family.casefold())

    if resolved:
        return resolved

    # Some fonts have different internal family names.
    normalized = _font_slug(family)
    for name in available:
        if _font_slug(name) == normalized:
            return name

    raise RuntimeError(
        f"'{family}' was downloaded and registered, but Tkinter "
        "cannot see its font family. Try installing the font "
        "in Windows, then restarting the application."
    )