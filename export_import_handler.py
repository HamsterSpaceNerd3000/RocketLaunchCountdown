import json
import math
from copy import deepcopy
from pathlib import Path

import settings as config_store

RLC_FORMAT = "RocketLaunchCountdown"
RLC_VERSION = 1
RLC_EXTENSION = ".rlc"
MAX_FILE_SIZE = 1024 * 1024  # 1 MB


class RLCError(Exception):
    """Raised when an RLC settings file cannot be processed."""
    pass


def validate_value(default, value, path="settings"):
    """
    Validate an imported setting against its default type.

    Unknown settings are ignored by validate_settings().
    """

    if isinstance(default, dict):
        if not isinstance(value, dict):
            raise RLCError(f"Invalid object: {path}")

        result = deepcopy(default)

        for key, default_value in default.items():
            if key in value:
                result[key] = validate_value(
                    default_value,
                    value[key],
                    f"{path}.{key}"
                )

        return result

    if isinstance(default, bool):
        if type(value) is not bool:
            raise RLCError(f"Invalid boolean: {path}")
        return value

    if isinstance(default, int):
        if type(value) is not int:
            raise RLCError(f"Invalid integer: {path}")
        return value

    if isinstance(default, float):
        if type(value) not in (int, float):
            raise RLCError(f"Invalid number: {path}")

        if not math.isfinite(value):
            raise RLCError(f"Invalid number: {path}")

        return float(value)

    if isinstance(default, str):
        if not isinstance(value, str):
            raise RLCError(f"Invalid string: {path}")
        return value

    if isinstance(default, list):
        if not isinstance(value, list):
            raise RLCError(f"Invalid list: {path}")
        return deepcopy(value)

    # For any other default type, require an exact type match.
    if type(value) is not type(default):
        raise RLCError(f"Invalid setting type: {path}")

    return deepcopy(value)


def validate_settings(imported):
    """
    Validate imported settings and merge them with defaults.

    Missing values receive defaults.
    Unknown values are ignored.
    """

    if not isinstance(imported, dict):
        raise RLCError("Settings must be a JSON object.")

    defaults = deepcopy(config_store.DEFAULTS)

    validated = validate_value(
        defaults,
        imported,
        "settings"
    )

    # Validate individual popout font scales.
    scales = validated.get("popout_font_scales", {})

    for kind in ("countdown", "status", "concerns", "timeline"):
        scale = scales.get(kind, 1.0)

        if not isinstance(scale, (int, float)):
            raise RLCError(
                f"Invalid popout scale for {kind}."
            )

        if not 0.25 <= scale <= 1.5:
            raise RLCError(
                f"Popout scale for {kind} must be "
                "between 25% and 150%."
            )

    return validated


def export_rlc(path, settings_data):
    """
    Export a settings dictionary to an .rlc file.

    Returns the saved file path.
    """

    file_path = Path(path)

    if file_path.suffix.lower() != RLC_EXTENSION:
        file_path = file_path.with_suffix(RLC_EXTENSION)

    if not isinstance(settings_data, dict):
        raise RLCError(
            "Cannot export invalid settings data."
        )

    data = {
        "format": RLC_FORMAT,
        "format_version": RLC_VERSION,
        "settings": deepcopy(settings_data)
    }

    try:
        with file_path.open(
            "w",
            encoding="utf-8"
        ) as file:
            json.dump(
                data,
                file,
                indent=4,
                ensure_ascii=False,
                allow_nan=False
            )

    except (OSError, TypeError, ValueError) as exc:
        raise RLCError(
            f"Unable to export settings:\n{exc}"
        ) from exc

    return str(file_path)


def import_rlc(path):
    """
    Import an .rlc file.

    Returns a validated settings dictionary.
    Does not modify the application's active settings.
    """

    file_path = Path(path)

    if file_path.suffix.lower() != RLC_EXTENSION:
        raise RLCError(
            "Please select a valid .rlc file."
        )

    try:
        if file_path.stat().st_size > MAX_FILE_SIZE:
            raise RLCError(
                "The RLC file exceeds the 1 MB size limit."
            )

        with file_path.open(
            "r",
            encoding="utf-8"
        ) as file:
            data = json.load(file)

    except (OSError, UnicodeError, json.JSONDecodeError) as exc:
        raise RLCError(
            f"Unable to read RLC file:\n{exc}"
        ) from exc

    if not isinstance(data, dict):
        raise RLCError(
            "Invalid RLC file structure."
        )

    if data.get("format") != RLC_FORMAT:
        raise RLCError(
            "This file is not a RocketLaunchCountdown "
            "settings file."
        )

    if data.get("format_version") != RLC_VERSION:
        raise RLCError(
            "Unsupported RLC format version."
        )

    if "settings" not in data:
        raise RLCError(
            "The RLC file does not contain settings."
        )

    return validate_settings(data["settings"])
