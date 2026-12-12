"""Lightweight .env loader with optional python-dotenv support (Python 3.7+)."""

import os
from pathlib import Path


def _parse_env_value(raw_value):
    """Strip quotes from quoted values or inline comments from unquoted values."""
    value = raw_value.strip()
    if len(value) >= 2 and value[0] == value[-1] and value[0] in ("'", '"'):
        return value[1:-1]

    # Unquoted value: treat ' #' as an inline comment
    comment_idx = value.find(" #")
    if comment_idx != -1:
        value = value[:comment_idx].rstrip()
    return value


def load_env(search_paths):
    """Load the first existing .env file from search_paths into os.environ."""
    env_file = next((Path(p) for p in search_paths if Path(p).is_file()), None)
    if env_file is None:
        return None

    try:
        from dotenv import load_dotenv
        load_dotenv(dotenv_path=str(env_file), override=False)
        return env_file
    except ImportError:
        pass

    with env_file.open("r", encoding="utf-8") as fh:
        for raw_line in fh:
            line = raw_line.strip()
            if not line or line.startswith("#"):
                continue
            if line.startswith("export "):
                line = line[len("export "):].strip()
            if "=" not in line:
                continue
            key, raw_value = line.split("=", 1)
            key = key.strip()
            if key:
                os.environ.setdefault(key, _parse_env_value(raw_value))
    return env_file
