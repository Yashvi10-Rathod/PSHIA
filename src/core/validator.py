"""
Validation logic for incoming shift notes.
Ensures notes meet minimum operational requirements before processing.
"""

from typing import Tuple


class ValidationError(Exception):
    """Raised when shift handover notes fail validation."""
    pass


def validate_raw_notes(raw_text: str, min_chars: int = 10) -> Tuple[bool, str]:
    """
    Validates the raw shift handover notes.
    
    Returns:
        (is_valid, error_message): Tuple indicating validation outcome.
    """
    if not raw_text:
        return False, "Error: Handover notes cannot be empty. Please provide notes."
        
    cleaned = raw_text.strip()
    if len(cleaned) == 0:
        return False, "Error: Handover notes contain only whitespace."
        
    if len(cleaned) < min_chars:
        return (
            False,
            f"Error: Handover notes are too brief ({len(cleaned)} chars). "
            f"Please provide at least {min_chars} characters of handover details."
        )
        
    return True, ""


def sanitize_input(text: str) -> str:
    """Removes unwanted non-printable control characters while preserving lines and tabs."""
    if not text:
        return ""
    # Retain standard whitespace (newline, carriage return, tab) and printable chars
    return "".join(ch for ch in text if ch.isprintable() or ch in ("\n", "\r", "\t"))
