import re

from ..formatting import _paragraph_items, _render_items
from ..models import Question


QUESTION_PATTERN = re.compile(r"^\s*Q\s*(\d+)\s*[.)]\s*")
OPTION_PATTERN = re.compile(r"^\s*\(([A-D])\)\s*")
FOOTER_PATTERN = re.compile(r"^\s*Page\s+\d+\s+of\s+\d+\s*$", re.IGNORECASE)


def can_read(document) -> bool:
    return any(QUESTION_PATTERN.match(paragraph.text) for paragraph in document.paragraphs)


def _is_mostly_devanagari(paragraph_items) -> bool:
    devanagari = latin = 0
    for item in paragraph_items:
        if item[0] != "text":
            continue
        for ch in item[2]:
            code = ord(ch)
            if 0x0900 <= code <= 0x097F:
                devanagari += 1
            elif "A" <= ch <= "Z" or "a" <= ch <= "z":
                latin += 1
    return devanagari > 0 and devanagari >= 0.3 * (devanagari + latin)


def _is_ignored(paragraph) -> bool:
    text = paragraph.text.strip()
    return not text or text.startswith("SECTION") or FOOTER_PATTERN.fullmatch(text) is not None


def read(document, warnings) -> list[Question]:
    questions = []
    current = None
    seen_numbers = set()

    def finish():
        if current is not None:
            questions.append(current)

    for paragraph in document.paragraphs:
        text = paragraph.text
        question_match = QUESTION_PATTERN.match(text)
        if question_match:
            finish()
            number = int(question_match.group(1))
            if number in seen_numbers:
                warnings.append(
                    f"Duplicate question number {number} in paper; using first occurrence."
                )
                current = None
                continue
            seen_numbers.add(number)
            stem_lines = []
            remainder = _paragraph_items(paragraph, question_match.end())
            if _render_items(remainder):
                stem_lines.append(remainder)
            current = Question(number, [], {})
            current_stem_lines = stem_lines
            current._stem_lines = current_stem_lines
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
                current.options[label] = _paragraph_items(paragraph, option_match.end())
            continue
        if current.options:
            warnings.append(
                f"Question {current.number}: unexpected paragraph ignored: "
                f"{paragraph.text.strip()[:80]}"
            )
        else:
            items = _paragraph_items(paragraph)
            if _render_items(items):
                current._stem_lines.append(items)

    finish()

    for question in questions:
        lines = getattr(question, "_stem_lines", [])
        hindi_start = next(
            (index for index, line in enumerate(lines) if _is_mostly_devanagari(line)),
            None,
        )
        if hindi_start is None or hindi_start == 0:
            question.stem_blocks = [lines] if lines else []
        else:
            question.stem_blocks = [lines[:hindi_start], lines[hindi_start:]]
        if hasattr(question, "_stem_lines"):
            delattr(question, "_stem_lines")
        if not lines:
            warnings.append(f"Question {question.number}: stem is empty.")
    return questions
