"""
AI Extractor — handles intelligent data extraction from messy text/tables.
"""

import re
from datetime import datetime

class AIExtractor:
    def __init__(self):
        # Common patterns for Indian/International document metadata
        self.patterns = {
            'gst_number': r'\d{2}[A-Z]{5}\d{4}[A-Z]{1}[A-Z\d]{1}[Z]{1}[A-Z\d]{1}',
            'date': r'\b(\d{1,2}[-/\.](?:\d{1,2}|[A-Za-z]{3,})[-/\.]\d{2,4})\b',
            'email': r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b',
            'phone': r'\b(?:\+?\d{1,3}[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}\b',
            'pincode': r'\b\d{6}\b',
        }

    def extract_metadata(self, text: str) -> dict:
        """
        Extract key-value pairs from raw text (e.g. Vendor details).
        """
        results = {
            "gst_number": self._extract_regex(text, 'gst_number'),
            "date": self._extract_regex(text, 'date'),
            "email": self._extract_regex(text, 'email'),
            "phone": self._extract_regex(text, 'phone'),
            "pincode": self._extract_regex(text, 'pincode'),
            "address": self._extract_address(text),
        }
        return results

    def _extract_regex(self, text, pattern_key):
        match = re.search(self.patterns[pattern_key], text, re.IGNORECASE)
        return match.group(0) if match else None

    def _extract_address(self, text):
        """
        Heuristic for address extraction — looks for text around pincode or common keywords.
        """
        pincode_match = re.search(self.patterns['pincode'], text)
        if pincode_match:
            start = max(0, pincode_match.start() - 100)
            end = pincode_match.end()
            snippet = text[start:end].strip()
            # Clean up snippet
            lines = snippet.split('\n')
            return " ".join(lines[-3:]) # Last 3 lines before/including pincode
        return None
