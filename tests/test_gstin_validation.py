"""Unit tests for GSTIN validation and Mod-36 checksum calculation."""

import pytest
from app.services.gstin_validator import (
    calculate_gstin_checksum,
    is_valid_gstin,
    validate_gstin_detailed,
)


def test_valid_gstin_sample():
    gstin = "33AAAAK2722N1ZR"
    assert is_valid_gstin(gstin) is True
    valid, err = validate_gstin_detailed(gstin)
    assert valid is True
    assert err is None


def test_valid_gstin_checksum_calculation():
    # 33AAAAK2722N1Z -> R
    calc = calculate_gstin_checksum("33AAAAK2722N1Z")
    assert calc == "R"


@pytest.mark.parametrize(
    "invalid_gstin, expected_snippet",
    [
        ("", "missing or empty"),
        (None, "missing or empty"),
        ("33AAAAK2722N1Z", "Invalid GSTIN length"),
        ("33AAAAK2722N1ZRA", "Invalid GSTIN length"),
        ("999AAAK2722N1ZR", "standard pattern"),
        ("00AAAAK2722N1ZR", "Invalid state code"),
        ("33AAAAK2722N1ZS", "checksum mismatch"),  # Wrong checksum digit
        ("33aaaaK2722N1ZS", "checksum mismatch"),
    ],
)
def test_invalid_gstin_cases(invalid_gstin, expected_snippet):
    valid, err = validate_gstin_detailed(invalid_gstin)
    assert valid is False
    assert expected_snippet.lower() in err.lower()
