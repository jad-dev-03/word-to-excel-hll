import re


def parse_answer_key(document, warnings) -> dict[int, str]:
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
