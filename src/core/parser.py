"""
Parser module for reading shift handover notes from terminal input or text files.
"""

from pathlib import Path
import re
from typing import Tuple, Optional
from src.core.models import ShiftMetadata
from src.core.validator import sanitize_input, validate_raw_notes, ValidationError


class NoteParser:
    """Ingests and cleans handover notes from file paths or console streams."""

    @staticmethod
    def read_from_file(file_path: Path) -> str:
        """
        Reads shift notes from an authorized local text or Excel (.xlsx) file.
        Automatically strips quotes and extracts readable text.
        """
        clean_path_str = str(file_path).strip().strip('"\'')
        path = Path(clean_path_str)

        if not path.exists():
            raise FileNotFoundError(f"Specified shift note file does not exist: {path.resolve()}")
            
        if not path.is_file():
            raise ValueError(f"Path is not a regular file: {path.resolve()}")

        # If user provides an Excel workbook, extract text from cells
        if path.suffix.lower() in [".xlsx", ".xlsm"]:
            content = NoteParser._read_from_excel(path)
        else:
            try:
                content = path.read_text(encoding="utf-8")
            except UnicodeDecodeError:
                content = path.read_text(encoding="latin-1", errors="replace")

        sanitized = sanitize_input(content)
        is_valid, msg = validate_raw_notes(sanitized)
        if not is_valid:
            raise ValidationError(msg)

        return sanitized

    @staticmethod
    def _read_from_excel(path: Path) -> str:
        """Extracts text lines from an Excel spreadsheet using openpyxl."""
        import openpyxl

        wb = openpyxl.load_workbook(path, data_only=True)
        lines = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for row in ws.iter_rows(values_only=True):
                # Filter out completely empty cells
                row_vals = [str(val).strip() for val in row if val is not None and str(val).strip()]
                if row_vals:
                    lines.append(" - ".join(row_vals))
        return "\n".join(lines)

    @staticmethod
    def read_multiline_console() -> str:
        """
        Reads multi-line text directly from the terminal.
        Terminates when user enters 'DONE' on an empty line or sends EOF (Ctrl+D/Ctrl+Z).
        """
        print("\n--- ENTER / PASTE SHIFT HANDOVER NOTES BELOW ---")
        print("Type 'DONE' on a new line (or press Ctrl+Z / Enter) when finished:\n")
        
        lines = []
        while True:
            try:
                line = input()
                if line.strip().upper() == "DONE":
                    break
                lines.append(line)
            except EOFError:
                break

        full_text = "\n".join(lines)
        sanitized = sanitize_input(full_text)
        is_valid, msg = validate_raw_notes(sanitized)
        if not is_valid:
            raise ValidationError(msg)

        return sanitized

    @staticmethod
    def extract_implicit_metadata(text: str) -> ShiftMetadata:
        """
        Scans header lines (top of notes) for commonly prefixed metadata fields such as:
        Date: YYYY-MM-DD
        Shift: Day / Night / Evening
        Outgoing: Insp. V. K. Jadeja
        Incoming: Insp. R. M. Patel
        Station: Central Precinct
        Defaults all unfound fields to 'Not specified'.
        """
        metadata = ShiftMetadata()
        
        # Only inspect the top 15 header lines for metadata to avoid false positives in task logs
        header_text = "\n".join(text.splitlines()[:15])

        patterns = {
            "date": [
                r"(?i)(?:date|handover\s*date)\s*[:=]\s*([0-9]{4}[-/][0-9]{1,2}[-/][0-9]{1,2}|[0-9]{1,2}[-/][0-9]{1,2}[-/][0-9]{2,4})",
                r"(?:તા\s*[:.-]|તારીખ\s*[:=])\s*([૦-૯0-9\s/.-]+)",
            ],
            "shift": [
                r"(?i)(?:^|[\n\r])\s*(?:shift(?:\s*name)?|watch)\s*[:=]\s*([^\n\r,;]+)",
                r"(જનરલ\s*ડે\s*શિફ્ટ(?:\s*\(General Day Shift\))?|નાઇટ\s*શિફ્ટ|બંદોબસ્ત\s*શિફ્ટ|ડે\s*વોચ|નાઇટ\s*વોચ)",
                r"((?:દૈનિક\s*ડ્યુટી\s*(?:તથા\s*શિફ્ટ)?|ડ્યુટી\s*પત્રક|શિફ્ટ\s*ફાળવણી)[^\n\r]*)",
            ],
            "outgoing": [
                r"(?i)(?:outgoing\s*(?:officer|supervisor|lead|lead\s*officer|inspector|sgt|sergeant)?|handover\s*by|logged\s*by)\s*[:=]\s*([^\n\r,;]+)",
                r"(?:^|[\n\r]|-\s*)(શ્રી\s+[\u0A80-\u0AFF\s]+?(?:સાહેબ|કમાન્ડરશ્રી|કમાન્ડર))(?:\s*-\s*|\s+)(?:[^\n\r]*?કમાન્ડરશ્રી)",
                r"(?:^|[\n\r]|-\s*)(શ્રી\s+[^\n\r\-]+?સાહેબ)[^\n\r]*?કમાન્ડરશ્રી",
                r"(શ્રી\s+આર\s*જે\s*યોગી\s*સાહેબ(?:\s*\(કંપની\s*કમાન્ડરશ્રી\))?)",
                r"(શ્રી\s+[\u0A80-\u0AFF\s]+?(?:કંપની\s*કમાન્ડરશ્રી|કમાન્ડર))",
            ],
            "incoming": [
                r"(?i)(?:incoming\s*(?:officer|supervisor|lead|lead\s*officer|inspector|sgt|sergeant)?|handed\s*to|relieved\s*by)\s*[:=]\s*([^\n\r,;]+)",
            ],
            "station": [
                r"(?i)(?:station\s*(?:/\s*sector)?|precinct|sector|division)\s*[:=]\s*([^\n\r,;]+)",
                r"((?:એફ\s*-\s*[૦-૯0-9]+\s*કંપની[^\n\r]*|પો\.મુ\.મ\.[^\n\r]*|અમદાવાદ\s*શહેર[^\n\r]*))",
            ],
        }

        for field_name, regex_list in patterns.items():
            for regex in regex_list:
                match = re.search(regex, header_text)
                if match:
                    val = match.group(1).strip().strip("-").strip()
                    if val and val.lower() != "not specified":
                        if field_name == "date":
                            metadata.handover_date = val
                        elif field_name == "shift":
                            metadata.shift_name = val
                        elif field_name == "outgoing":
                            metadata.outgoing_officer = val
                        elif field_name == "incoming":
                            metadata.incoming_officer = val
                        elif field_name == "station":
                            metadata.station_precinct = val
                        break

        return metadata
