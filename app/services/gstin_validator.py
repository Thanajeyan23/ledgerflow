"""Indian GSTIN format and Mod-36 checksum validation."""

import re
from typing import Optional, Tuple

GSTIN_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
GSTIN_REGEX = re.compile(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$")


def calculate_gstin_checksum(first_14_chars: str) -> str:
    """Calculate the 15th check digit for a 14-character GSTIN prefix using Mod-36."""
    sum_val = 0
    for i, char in enumerate(first_14_chars.upper()):
        if char not in GSTIN_CHARS:
            raise ValueError(f"Invalid character in GSTIN: {char}")
        val = GSTIN_CHARS.index(char)
        factor = 1 if i % 2 == 0 else 2
        product = val * factor
        sum_val += (product // 36) + (product % 36)

    check_idx = (36 - (sum_val % 36)) % 36
    return GSTIN_CHARS[check_idx]


def validate_gstin_detailed(raw_gstin: Optional[str]) -> Tuple[bool, Optional[str]]:
    """Validate GSTIN format, structure, and checksum.
    
    Returns (True, None) if valid, or (False, error_description) if invalid.
    """
    if not raw_gstin:
        return False, "GSTIN is missing or empty"

    cleaned = raw_gstin.strip().upper()

    if len(cleaned) != 15:
        return False, f"Invalid GSTIN length ({len(cleaned)} chars, expected 15)"

    if not GSTIN_REGEX.match(cleaned):
        return False, f"GSTIN '{cleaned}' does not match standard pattern (2 digits, 5 letters PAN, 4 digits, 1 letter, entity code, 'Z', check digit)"

    # Validate state code (01-38 or 97, 99)
    state_code = int(cleaned[:2])
    if not (1 <= state_code <= 38 or state_code in (97, 99)):
        return False, f"Invalid state code '{cleaned[:2]}' in GSTIN"

    # Validate checksum
    try:
        expected_check = calculate_gstin_checksum(cleaned[:14])
        actual_check = cleaned[14]
        if expected_check != actual_check:
            return False, f"GSTIN checksum mismatch (expected '{expected_check}', got '{actual_check}')"
    except Exception as exc:
        return False, f"Error validating GSTIN checksum: {exc}"

    return True, None


def is_valid_gstin(raw_gstin: Optional[str]) -> bool:
    """Return True if the GSTIN passes format and checksum validation."""
    valid, _ = validate_gstin_detailed(raw_gstin)
    return valid
