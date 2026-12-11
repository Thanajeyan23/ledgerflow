"""File fingerprinting utilities using SHA-256."""

import hashlib
from pathlib import Path
from typing import Union


def calculate_sha256(file_path: Union[str, Path]) -> str:
    """Compute SHA-256 hex digest of a file in 64KB chunks.
    
    Raises FileNotFoundError or PermissionError if file cannot be accessed.
    """
    path = Path(file_path)
    if not path.is_file():
        raise FileNotFoundError(f"File not found: {file_path}")

    sha256_hash = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            sha256_hash.update(chunk)
    return sha256_hash.hexdigest().lower()
