"""office-kit — produce professional Excel + PowerPoint files programmatically.

Verifiable Office automation: generate styled ``.xlsx`` workbooks and themed
``.pptx`` decks from data, then *read them back* to independently confirm the
content — so a generated file is something a third party can re-check, not trust.
"""
from office_kit import pptx_, xlsx  # noqa: F401

__version__ = "0.1.0"
__all__ = ["xlsx", "pptx_"]
