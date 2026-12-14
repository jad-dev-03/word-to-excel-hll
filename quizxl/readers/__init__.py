import re

from ..models import UnsupportedLayoutError
from . import paragraph_reader, table_reader


QUESTION_LABEL_PATTERN = re.compile(r"^\s*Q\s*\d+\s*[.)]")


def detect_reader(document):
    for paragraph in document.paragraphs:
        if QUESTION_LABEL_PATTERN.match(paragraph.text):
            return paragraph_reader
    if table_reader.can_read(document):
        return table_reader
    raise UnsupportedLayoutError(
        "Could not recognise the question paper layout. "
        "Expected labelled paragraphs (Q1. / (A)) or a two-column English | Hindi table."
    )
