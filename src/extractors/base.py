"""
Abstract base extractor interface for shift note analysis.
Defines the standard contract for Phase 1 (Rule-Based) and Phase 2 (Gemini AI).
"""

from abc import ABC, abstractmethod
from typing import Optional
from src.core.models import ShiftHandoverReport, ShiftMetadata


class BaseExtractor(ABC):
    """Abstract interface for all handover analysis engines."""

    @abstractmethod
    def analyze(
        self,
        raw_notes: str,
        metadata: Optional[ShiftMetadata] = None,
        language: Optional[str] = None,
    ) -> ShiftHandoverReport:
        """
        Processes raw shift notes and returns a structured ShiftHandoverReport.
        
        Args:
            raw_notes: The raw text supplied by the user or file.
            metadata: Pre-identified or user-specified shift metadata.
            language: Target output language ('en', 'hi', 'gu').
            
        Returns:
            ShiftHandoverReport populated with structured tasks and flags.
        """
        pass
