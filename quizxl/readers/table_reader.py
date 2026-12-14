import re

from ..formatting import _paragraph_items, _render_items
from ..models import Line, Question


TAB_QUESTION_PATTERN = re.compile(r"^\s*Q?\s*(\d+)\s*[.)]\t")
SPACE_QUESTION_PATTERN = re.compile(r"^\s*Q?\s*(\d+)\s*[.)]\s+")
OPTION_PATTERN = re.compile(r"^\s*\(([A-D])\)\s*")
HEADER_VALUES = {"english", "हिन्दी", "हिंदी", "hindi"}


def can_read(document) -> bool:
    for table in document.tables:
        if len(table.columns) < 2:
            continue
        for row in table.rows:
            left = row.cells[0].text.strip()
            if TAB_QUESTION_PATTERN.match(left) or SPACE_QUESTION_PATTERN.match(left):
                return True
    return False


def _header(row) -> bool:
    if len(row.cells) < 2:
        return False
    left = row.cells[0].text.strip().casefold()
    right = row.cells[1].text.strip().casefold()
    return left in HEADER_VALUES and right in HEADER_VALUES


def _cell_lines(cell):
    lines = []
    for paragraph in cell.paragraphs:
        items = _paragraph_items(paragraph)
        if _render_items(items):
            lines.append(items)
    return lines


def _strip_question_label(items, match):
    return items


def read(document, warnings) -> list[Question]:
    tab_form = any(
        TAB_QUESTION_PATTERN.match(row.cells[0].text.strip())
        for table in document.tables
        for row in table.rows
        if len(row.cells) >= 2
    )
    question_pattern = TAB_QUESTION_PATTERN if tab_form else SPACE_QUESTION_PATTERN
    questions = []
    current = None
    previous_number = None
    seen_numbers = set()
    first_option_seen = False

    def finish():
        if current is not None:
            questions.append(current)

    for table in document.tables:
        if len(table.columns) < 2:
            continue
        for row in table.rows:
            if len(row.cells) < 2 or _header(row):
                continue
            left_cell = row.cells[0]
            right_cell = row.cells[1]
            left_text = left_cell.text.strip()
            right_text = right_cell.text.strip()
            if not left_text and not right_text:
                continue

            merged = left_cell._tc is right_cell._tc
            left_match = question_pattern.match(left_text)
            is_question = bool(left_match)
            if not tab_form and left_match:
                number = int(left_match.group(1))
                is_question = previous_number is None or number == previous_number + 1

            if is_question:
                finish()
                number = int(left_match.group(1))
                if number in seen_numbers:
                    warnings.append(
                        f"Duplicate question number {number} in paper; using first occurrence."
                    )
                    current = None
                    previous_number = number
                    continue
                seen_numbers.add(number)
                previous_number = number
                left_lines = []
                for index, paragraph in enumerate(left_cell.paragraphs):
                    prefix = left_match.end() if index == 0 else 0
                    items = _paragraph_items(paragraph, prefix)
                    if _render_items(items):
                        left_lines.append(items)
                right_lines = []
                right_match = TAB_QUESTION_PATTERN.match(right_text) if tab_form else SPACE_QUESTION_PATTERN.match(right_text)
                if not right_match:
                    right_match = TAB_QUESTION_PATTERN.match(right_text) or SPACE_QUESTION_PATTERN.match(right_text)
                for index, paragraph in enumerate(right_cell.paragraphs):
                    prefix = right_match.end() if right_match and index == 0 else 0
                    items = _paragraph_items(paragraph, prefix)
                    if _render_items(items):
                        right_lines.append(items)
                if merged:
                    left_lines = []
                    for index, paragraph in enumerate(left_cell.paragraphs):
                        prefix = left_match.end() if index == 0 else 0
                        items = _paragraph_items(paragraph, prefix)
                        if _render_items(items):
                            left_lines.append(items)
                    right_lines = list(left_lines)
                current = Question(number, [left_lines, right_lines], {})
                first_option_seen = False
                continue

            if current is None:
                continue

            left_option = OPTION_PATTERN.match(left_text)
            right_option = OPTION_PATTERN.match(right_text)
            if left_option:
                label = left_option.group(1)
                left_items = []
                for index, paragraph in enumerate(left_cell.paragraphs):
                    prefix = left_option.end() if index == 0 else 0
                    items = _paragraph_items(paragraph, prefix)
                    if _render_items(items):
                        left_items.extend(items)
                right_items = []
                if right_option:
                    right_label = right_option.group(1)
                    if right_label != label:
                        warnings.append(
                            f"Question {current.number}: option label mismatch between English and Hindi cells."
                        )
                    for index, paragraph in enumerate(right_cell.paragraphs):
                        prefix = right_option.end() if index == 0 else 0
                        items = _paragraph_items(paragraph, prefix)
                        if _render_items(items):
                            right_items.extend(items)
                else:
                    for paragraph in right_cell.paragraphs:
                        items = _paragraph_items(paragraph)
                        if _render_items(items):
                            right_items.extend(items)

                left_rendered = _render_items(left_items)
                right_rendered = _render_items(right_items)
                if not right_rendered or left_rendered == right_rendered:
                    combined = left_items
                elif not left_rendered:
                    combined = right_items
                else:
                    combined = left_items + [("text", (False, False, False, False, False), " / ")] + right_items
                current.options[label] = combined
                first_option_seen = True
                continue

            if not first_option_seen:
                if merged:
                    lines = _cell_lines(left_cell)
                    current.stem_blocks = [
                        current.stem_blocks[0] + lines,
                        current.stem_blocks[1] + lines,
                    ]
                else:
                    current.stem_blocks[0].extend(_cell_lines(left_cell))
                    current.stem_blocks[1].extend(_cell_lines(right_cell))
            else:
                warnings.append(
                    f"Question {current.number}: unexpected paragraph ignored: "
                    f"{left_text[:80]}"
                )

    finish()
    for question in questions:
        question.stem_blocks = [
            block for block in question.stem_blocks if block
        ]
        if len(question.stem_blocks) == 2:
            left_rendered = "<br>".join(
                _render_items(line) for line in question.stem_blocks[0]
            )
            right_rendered = "<br>".join(
                _render_items(line) for line in question.stem_blocks[1]
            )
            if left_rendered == right_rendered:
                question.stem_blocks = [question.stem_blocks[0]]
        if not question.stem_blocks:
            warnings.append(f"Question {question.number}: stem is empty.")
    return questions
