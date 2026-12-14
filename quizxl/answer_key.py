import re

PAIR_PATTERN = re.compile(
    r"(?<![\dA-Za-z])(\d{1,3})\s*(?:[–—\-:.)=|]|\s)\s*\(?\s*([A-Da-d])\s*\)?(?![A-Za-z0-9])"
)


def _parse_two_column(document, warnings) -> dict[int, str]:
    answers = {}
    seen = set()
    if not document.tables:
        return answers
    for row in document.tables[0].rows:
        if len(row.cells) < 2:
            continue
        number_text = row.cells[0].text.strip()
        if not re.fullmatch(r"\d+", number_text):
            continue
        number = int(number_text)
        raw = row.cells[1].text
        letter, changed, normalised_warning = normalise_answer(raw)
        if number in seen:
            warnings.append(
                f"Duplicate question number {number} in answer key; using first occurrence."
            )
            continue
        seen.add(number)
        answers[number] = letter
        if normalised_warning:
            warnings.append(
                f"Question {number}: answer key entry '{raw.strip()}' normalised to '{letter}'."
            )
    return answers


def _parse_pairs_in_tables(document, warnings) -> dict[int, str]:
    answers = {}
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                _add_pairs(cell.text, answers, warnings)
    return answers


def _parse_pairs_in_paragraphs(document, warnings) -> dict[int, str]:
    answers = {}
    for paragraph in document.paragraphs:
        _add_pairs(paragraph.text, answers, warnings)
    return answers


def _add_pairs(text, answers, warnings):
    for number_text, letter in PAIR_PATTERN.findall(text):
        number = int(number_text)
        if number in answers:
            warnings.append(
                f"Duplicate question number {number} in answer key; using first occurrence."
            )
            continue
        answers[number] = letter.upper()


def parse_answer_key(document, warnings) -> dict[int, str]:
    for strategy in (
        _parse_two_column,
        _parse_pairs_in_tables,
        _parse_pairs_in_paragraphs,
    ):
        answers = strategy(document, warnings)
        if answers:
            return answers
    return {}


def normalise_answer(raw):
    cleaned = raw.strip()
    upper = cleaned.upper()
    plain = re.fullmatch(r"[A-D]", upper) is not None
    matches = re.findall(r"(?<![A-Z])([A-D])(?![A-Z])", upper)
    distinct = set(matches)
    if plain:
        return upper, False, False
    if len(matches) == 1 and len(distinct) == 1:
        return matches[0], True, True
    return cleaned, False, False
