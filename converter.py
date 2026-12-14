"""Compatibility imports for the quizxl package."""

from docx import Document

from quizxl import (
    ConversionResult,
    DocumentReadError,
    NoQuestionsFoundError,
    UnsupportedLayoutError,
)
from quizxl.formatting import _formatted_text, _paragraph_items
from quizxl.pipeline import convert_documents
from quizxl.readers.paragraph_reader import (
    OPTION_PATTERN,
    QUESTION_PATTERN,
    _is_mostly_devanagari,
)
from quizxl.writer import HEADERS


def _parse_questions(paper_path, warnings):
    document = Document(paper_path)
    reader = __import__("quizxl.readers.paragraph_reader", fromlist=["read"])
    return reader.read(document, warnings)


__all__ = [
    "HEADERS",
    "ConversionResult",
    "DocumentReadError",
    "NoQuestionsFoundError",
    "UnsupportedLayoutError",
    "convert_documents",
    "_formatted_text",
    "_paragraph_items",
    "_is_mostly_devanagari",
    "_parse_questions",
]
