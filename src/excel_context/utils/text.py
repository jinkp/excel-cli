from __future__ import annotations

import re


_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*]+')
_WHITESPACE = re.compile(r'\s+')


def safe_artifact_name(value: str) -> str:
    sanitized = _INVALID_FILENAME_CHARS.sub("_", value).strip()
    sanitized = _WHITESPACE.sub("-", sanitized)
    return sanitized or "sheet"
