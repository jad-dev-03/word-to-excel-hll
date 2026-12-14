from pathlib import Path
from zipfile import BadZipFile

from docx import Document
from docx.opc.exceptions import PackageNotFoundError
from lxml.etree import XMLSyntaxError

from .answer_key import parse_answer_key
from .models import (
    ConversionResult,
    DocumentReadError,
    NoQuestionsFoundError,
)
from .readers import detect_reader
from .settings import Settings
from .validation import validate
from .writer import write_workbook


def _read_document(path):
    try:
        return Document(path)
    except (
        OSError,
        ValueError,
        KeyError,
        BadZipFile,
        PackageNotFoundError,
        XMLSyntaxError,
    ) as exc:
        raise DocumentReadError(f"Could not read Word document: {path}") from exc


def convert_documents(paper, key, output, settings=None):
    warnings = []
    document = _read_document(paper)
    reader = detect_reader(document)
    questions = reader.read(document, warnings)
    if not questions:
        raise NoQuestionsFoundError("No questions found in the question paper.")
    key_document = _read_document(key)
    answers = parse_answer_key(key_document, warnings)
    validate(questions, answers, warnings)
    settings = settings or Settings()
    layout = "paragraph" if reader.__name__.endswith("paragraph_reader") else "table"
    write_workbook(questions, answers, output, settings)
    return ConversionResult(len(questions), warnings, layout)
