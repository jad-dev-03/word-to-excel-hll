"""Convert a bilingual Word question paper and answer key to one Excel workbook."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Literal
from zipfile import BadZipFile

from docx import Document
from docx.enum.text import WD_UNDERLINE
from docx.opc.exceptions import PackageNotFoundError
from docx.text.paragraph import Paragraph
from lxml.etree import XMLSyntaxError
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font


HEADERS = (
    "SN",
    "Level",
    "Question Stem",
    "Question Img",
    "Option A",
    "Options1 Img",
    "Option B",
    "Options2 Img",
    "Option C",
    "Options3 Img",
    "Option D",
    "Options4 Img",
    "Answer Key",
)

QUESTION_PATTERN = re.compile(r"^\s*Q\s*(\d+)\s*[.)]\s*")
OPTION_PATTERN = re.compile(r"^\s*\(([A-D])\)\s*")
FOOTER_PATTERN = re.compile(r"^\s*Page\s+\d+\s+of\s+\d+\s*$", re.IGNORECASE)
VALID_ANSWERS = frozenset("ABCD")
RunFormat = tuple[bool, bool, bool, bool, bool]
FormattedItem = tuple[Literal["text"], RunFormat, str] | tuple[Literal["br"]]


class DocumentReadError(ValueError):
    """Raised when an input file is not a readable Word document."""


class NoQuestionsFoundError(ValueError):
    """Raised when the question paper contains no recognizable questions."""


@dataclass
class Question:
    number: int
    stem_paragraphs: list[list[FormattedItem]]
    options: dict[str, Paragraph]


@dataclass
class ConversionResult:
    question_count: int
    warnings: list[str]


def _read_document(path: str | Path):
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


def _is_underlined(value: object) -> bool:
    return value is not None and value is not False and value != WD_UNDERLINE.NONE


def _run_format(run) -> RunFormat:
    return (
        run.bold is True,
        run.italic is True,
        _is_underlined(run.underline),
        run.font.superscript is True,
        run.font.subscript is True,
    )


def _paragraph_items(paragraph: Paragraph, prefix_length: int = 0) -> list[FormattedItem]:
    """Split paragraph runs into formatted text segments and standalone breaks."""
    items: list[FormattedItem] = []
    remaining = prefix_length
    for run in paragraph.runs:
        text = run.text
        if remaining:
            removed = min(len(text), remaining)
            text = text[removed:]
            remaining -= removed
        if text:
            formatting = _run_format(run)
            segments = text.split("\n")
            for index, segment in enumerate(segments):
                if segment:
                    if (
                        items
                        and items[-1][0] == "text"
                        and items[-1][1] == formatting
                    ):
                        previous = items[-1]
                        items[-1] = ("text", formatting, previous[2] + segment)
                    else:
                        items.append(("text", formatting, segment))
                if index < len(segments) - 1:
                    items.append(("br",))
    return items


def _trim_items(items: list[FormattedItem]) -> list[FormattedItem]:
    items = list(items)
    while items and items[0][0] == "br":
        items.pop(0)
    while items and items[-1][0] == "br":
        items.pop()
    while items and items[0][0] == "text":
        item = items[0]
        trimmed = item[2].lstrip()
        if trimmed:
            items[0] = ("text", item[1], trimmed)
            break
        items.pop(0)
    while items and items[-1][0] == "text":
        item = items[-1]
        trimmed = item[2].rstrip()
        if trimmed:
            items[-1] = ("text", item[1], trimmed)
            break
        items.pop()
    while items and items[0][0] == "br":
        items.pop(0)
    while items and items[-1][0] == "br":
        items.pop()
    return items


def _render_items(items: list[FormattedItem]) -> str:
    items = _trim_items(items)
    output = []
    for item in items:
        if item[0] == "br":
            output.append("<br>")
            continue
        _, (bold, italic, underline, superscript, subscript), text = item
        if text.isspace():
            output.append(text)
            continue
        opening = []
        closing = []
        for enabled, tag in (
            (bold, "b"),
            (italic, "i"),
            (underline, "u"),
            (superscript, "sup"),
            (subscript and not superscript, "sub"),
        ):
            if enabled:
                opening.append(f"<{tag}>")
                closing.insert(0, f"</{tag}>")
        output.extend((*opening, text, *closing))
    return "".join(output)


def _formatted_text(paragraph: Paragraph, prefix_length: int = 0) -> str:
    return _render_items(_paragraph_items(paragraph, prefix_length))


def _is_mostly_devanagari(paragraph_items: list[FormattedItem]) -> bool:
    alphabetic_count = 0
    devanagari_count = 0
    for item in paragraph_items:
        if item[0] != "text":
            continue
        for character in item[2]:
            if character.isalpha():
                alphabetic_count += 1
                if 0x0900 <= ord(character) <= 0x097F:
                    devanagari_count += 1
    return alphabetic_count > 0 and devanagari_count * 2 >= alphabetic_count


def _paragraph_text(paragraph: Paragraph) -> str:
    return paragraph.text.strip()


def _is_ignored(paragraph: Paragraph) -> bool:
    text = _paragraph_text(paragraph)
    return (
        not text
        or text.startswith("SECTION")
        or FOOTER_PATTERN.fullmatch(text) is not None
    )


def _parse_questions(paper_path: str | Path, warnings: list[str]) -> list[Question]:
    document = _read_document(paper_path)
    questions: list[Question] = []
    current: Question | None = None
    seen_numbers: set[int] = set()

    def finish_question() -> None:
        if current is None:
            return
        questions.append(current)

    for paragraph in document.paragraphs:
        text = paragraph.text
        question_match = QUESTION_PATTERN.match(text)
        if question_match:
            finish_question()
            number = int(question_match.group(1))
            if number in seen_numbers:
                warnings.append(
                    f"Duplicate question number {number} in paper; using first occurrence."
                )
                current = None
                continue
            seen_numbers.add(number)
            current = Question(number, [], {})
            remainder = _paragraph_items(paragraph, question_match.end())
            if _render_items(remainder):
                current.stem_paragraphs.append(remainder)
            continue

        if current is None or _is_ignored(paragraph):
            continue

        option_match = OPTION_PATTERN.match(text)
        if option_match:
            label = option_match.group(1)
            if label in current.options:
                warnings.append(
                    f"Question {current.number}: duplicate option {label}; using first occurrence."
                )
            else:
                current.options[label] = paragraph
            continue

        if current.options:
            warnings.append(
                f"Question {current.number}: unexpected paragraph ignored: "
                f"{_paragraph_text(paragraph)[:80]}"
            )
        else:
            items = _paragraph_items(paragraph)
            if _render_items(items):
                current.stem_paragraphs.append(items)

    finish_question()
    if not questions:
        raise NoQuestionsFoundError("No questions found in the question paper.")

    for question in questions:
        if not question.stem_paragraphs:
            warnings.append(f"Question {question.number}: stem is empty.")
    return questions


def _parse_answer_key(key_path: str | Path, warnings: list[str]) -> dict[int, str]:
    document = _read_document(key_path)
    if not document.tables:
        return {}

    answers: dict[int, str] = {}
    seen_numbers: set[int] = set()
    for row in document.tables[0].rows:
        if len(row.cells) < 2:
            continue
        number_text = row.cells[0].text.strip()
        if not re.fullmatch(r"\d+", number_text):
            continue
        number = int(number_text)
        answer = row.cells[1].text.strip().upper()
        if number in seen_numbers:
            warnings.append(
                f"Duplicate question number {number} in answer key; using first occurrence."
            )
            continue
        seen_numbers.add(number)
        answers[number] = answer
    return answers


def _check_number_gaps(numbers: set[int], source: str, warnings: list[str]) -> None:
    if not numbers:
        return
    missing = sorted(set(range(1, max(numbers) + 1)) - numbers)
    if missing:
        warnings.append(f"Skipped numbering in {source}: {', '.join(map(str, missing))}.")


def _text_cell(cell, value: str) -> None:
    cell.value = value
    cell.data_type = "s"


def convert_documents(
    paper_path: str | Path,
    key_path: str | Path,
    output_path: str | Path,
) -> ConversionResult:
    """Convert the given question paper and answer key to a formatted workbook."""
    warnings: list[str] = []
    questions = _parse_questions(paper_path, warnings)
    answers = _parse_answer_key(key_path, warnings)

    if len(questions) != len(answers):
        warnings.append(
            f"Question count mismatch: paper has {len(questions)}, "
            f"answer key has {len(answers)} entries."
        )

    question_numbers = {question.number for question in questions}
    for number in sorted(set(answers) - question_numbers):
        warnings.append(f"Answer key question {number} has no matching question.")
    _check_number_gaps(question_numbers, "paper", warnings)
    _check_number_gaps(set(answers), "answer key", warnings)

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"

    for column, header in enumerate(HEADERS, start=1):
        cell = sheet.cell(row=1, column=column, value=header)
        cell.font = Font(bold=True)

    widths = (9, 13, 70, 12, 24, 12, 24, 12, 24, 12, 24, 12, 15)
    for column, width in enumerate(widths, start=1):
        sheet.column_dimensions[sheet.cell(row=1, column=column).column_letter].width = width

    for row_number, question in enumerate(questions, start=2):
        hindi_start = next(
            (
                index
                for index, paragraph_items in enumerate(question.stem_paragraphs)
                if _is_mostly_devanagari(paragraph_items)
            ),
            None,
        )
        if hindi_start is None or hindi_start == 0:
            stem_blocks = [question.stem_paragraphs]
        else:
            stem_blocks = [
                question.stem_paragraphs[:hindi_start],
                question.stem_paragraphs[hindi_start:],
            ]

        stem_items = []
        for block_index, block in enumerate(stem_blocks):
            if block_index:
                stem_items.extend((("br",), ("br",)))
            for paragraph_index, paragraph_items in enumerate(block):
                if paragraph_index:
                    stem_items.append(("br",))
                stem_items.extend(paragraph_items)
        stem = _render_items(stem_items)
        option_values = {}
        for label, paragraph in question.options.items():
            match = OPTION_PATTERN.match(paragraph.text)
            option_values[label] = _formatted_text(paragraph, match.end())
        row_values = [
            question.number,
            "EASY",
            stem,
            None,
            option_values.get("A", ""),
            None,
            option_values.get("B", ""),
            None,
            option_values.get("C", ""),
            None,
            option_values.get("D", ""),
            None,
            answers.get(question.number, ""),
        ]
        for column, value in enumerate(row_values, start=1):
            cell = sheet.cell(row=row_number, column=column)
            if column == 1:
                cell.value = value
            elif value is not None:
                _text_cell(cell, value)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if column in (5, 7, 9, 11):
                cell.number_format = "@"

        for label in "ABCD":
            if not option_values.get(label):
                warnings.append(f"Question {question.number}: option {label} is missing or empty.")
        answer = answers.get(question.number, "")
        if not answer:
            warnings.append(f"Question {question.number}: answer is missing.")
        elif answer not in VALID_ANSWERS:
            warnings.append(
                f"Question {question.number}: invalid answer {answer!r}; expected A-D."
            )

    for number in sorted(set(answers) - question_numbers):
        answer = answers[number]
        if answer and answer not in VALID_ANSWERS:
            warnings.append(
                f"Answer key question {number}: invalid answer {answer!r}; expected A-D."
            )

    workbook.save(output_path)
    return ConversionResult(len(questions), warnings)
