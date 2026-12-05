import re
from pathlib import Path

import pytest
from docx import Document
from openpyxl import load_workbook

from converter import (
    HEADERS,
    _is_mostly_devanagari,
    _paragraph_items,
    _parse_questions,
    convert_documents,
)


SAMPLES = Path(__file__).parents[1] / "samples"
PAPER = SAMPLES / "120 Q test data.docx"
KEY = SAMPLES / "120 Q Ans Key Test data.docx"
NIB_SAMPLE_NAMES = (
    "NIB_CBT_Validation_100Q_Question_Paper.docx",
    "NIB_CBT_Validation_100Q_Answer_Key.docx",
)
NIB_SAMPLE_DIR = (
    SAMPLES
    if all((SAMPLES / name).is_file() for name in NIB_SAMPLE_NAMES)
    else Path.home() / "Downloads"
)
NIB_PAPER = NIB_SAMPLE_DIR / NIB_SAMPLE_NAMES[0]
NIB_KEY = NIB_SAMPLE_DIR / NIB_SAMPLE_NAMES[1]


def _convert(tmp_path, paper=PAPER, key=KEY):
    output = tmp_path / "converted.xlsx"
    result = convert_documents(paper, key, output)
    return load_workbook(output, data_only=False), result


def _value(sheet, number: int, column: str):
    return sheet[f"{column}{number + 1}"].value


def _create_documents(tmp_path, stem_counts, answers=None):
    paper = Document()
    key = Document()
    answer_table = key.add_table(rows=1, cols=2)
    answer_table.rows[0].cells[0].text = "Q. No."
    answer_table.rows[0].cells[1].text = "Answer"

    answers = answers or ["A"] * len(stem_counts)
    for number, (paragraph_count, answer) in enumerate(zip(stem_counts, answers), start=1):
        first_stem = f"Q{number}.\tQuestion {number} stem" if paragraph_count else f"Q{number}."
        paper.add_paragraph(first_stem)
        for paragraph_number in range(1, paragraph_count):
            paper.add_paragraph(f"Question {number} stem paragraph {paragraph_number + 1}")
        for option in "ABCD":
            paper.add_paragraph(f"({option})\t{option}")
        row = answer_table.add_row()
        row.cells[0].text = str(number)
        row.cells[1].text = answer

    paper_path = tmp_path / "small-paper.docx"
    key_path = tmp_path / "small-key.docx"
    paper.save(paper_path)
    key.save(key_path)
    return paper_path, key_path


def test_sample_conversion_layout_content_and_formats(tmp_path):
    workbook, result = _convert(tmp_path)
    assert workbook.sheetnames == ["Sheet1"]
    sheet = workbook["Sheet1"]
    assert sheet.max_row == 101
    assert sheet.max_column == 13
    assert [sheet.cell(1, column).value for column in range(1, 14)] == list(HEADERS)
    assert all(sheet.cell(1, column).font.bold for column in range(1, 14))
    assert [sheet.column_dimensions[column].width for column in "ABCDEFGHIJKLM"] == [
        9,
        13,
        70,
        12,
        24,
        12,
        24,
        12,
        24,
        12,
        24,
        12,
        15,
    ]
    assert all(_value(sheet, number, "B") == "EASY" for number in range(1, 101))
    for column in ("D", "F", "H", "J", "L"):
        assert all(_value(sheet, number, column) is None for number in range(1, 101))
    assert not result.warnings

    expected_english = (
        "If the gross bearing capacity of a strip footing 1.5 m wide located at a depth of "
        "1 m in clay is 400 kN/m<sup>2</sup>, its net bearing capacity is (assume unit "
        "weight of foundation soil 20 kN/m<sup>3</sup>)"
    )
    expected_hindi = (
        "क्ले में 1 m की गहराई पर स्थित 1.5 m चौड़ी पट्टी नींव (स्ट्रिप फुटिंग) की सकल "
        "धारण क्षमता 400 kN/m<sup>2</sup> है, तो इसकी शुद्ध धारण क्षमता होगी "
        "(नींव की मृदा का इकाई भार 20 kN/m<sup>3</sup> मानें)"
    )
    assert _value(sheet, 1, "C") == expected_english + "<br><br>" + expected_hindi
    assert "< 2.00 mm" in _value(sheet, 4, "C")
    assert "analysis:<br>< 2.00 mm" in _value(sheet, 4, "C")
    assert _value(sheet, 1, "E") == "360 kN/m<sup>2</sup>"
    assert " / " in _value(sheet, 7, "E")
    assert "<sub>" in _value(sheet, 7, "E")
    assert "<b>" in _value(sheet, 13, "C")
    assert "<b><u>" in _value(sheet, 62, "C")
    assert "<b><i>" in _value(sheet, 76, "C")
    assert "<u>" in _value(sheet, 64, "C")
    assert "B̅" in _value(sheet, 52, "C")
    assert "U/L" in _value(sheet, 100, "E") and " / " in _value(sheet, 100, "E")
    assert "B/L" in _value(sheet, 100, "G") and " / " in _value(sheet, 100, "G")

    assert _value(sheet, 1, "M") == "C"
    assert _value(sheet, 2, "M") == "C"
    assert _value(sheet, 61, "M") == "B"
    assert _value(sheet, 100, "M") == "D"
    for row in range(2, 102):
        for column in ("E", "G", "I", "K"):
            cell = sheet[f"{column}{row}"]
            assert cell.number_format == "@"
    assert all(
        not (isinstance(cell.value, str) and cell.value.startswith("'"))
        for row in sheet.iter_rows()
        for cell in row
    )
    assert all(
        cell.data_type == "s"
        for row in sheet.iter_rows()
        for cell in row
        if isinstance(cell.value, str)
    )
    assert all(
        sheet[f"{column}{row}"].alignment.wrap_text
        and sheet[f"{column}{row}"].alignment.vertical == "top"
        for row in range(2, 102)
        for column in ("A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M")
    )
    assert _value(sheet, 13, "C").startswith("<b>Assertion (A):</b>")
    assert all(
        "<b><br>" not in cell.value
        for row in sheet.iter_rows()
        for cell in row
        if isinstance(cell.value, str)
    )


def test_missing_option_warns_and_still_writes_workbook(tmp_path):
    paper = Document(PAPER)
    option = next(paragraph for paragraph in paper.paragraphs if paragraph.text.startswith("(D)"))
    option._element.getparent().remove(option._element)
    changed_paper = tmp_path / "missing-option.docx"
    paper.save(changed_paper)

    workbook, result = _convert(tmp_path, changed_paper)
    assert workbook["Sheet1"]["K2"].value in (None, "")
    assert any("Question 1: option D is missing or empty" in warning for warning in result.warnings)


def test_duplicate_question_number_warns_and_uses_first_occurrence(tmp_path):
    paper = Document(PAPER)
    question = next(paragraph for paragraph in paper.paragraphs if paragraph.text.startswith("Q2."))
    question.runs[0].text = question.runs[0].text.replace("Q2.", "Q1.", 1)
    changed_paper = tmp_path / "duplicate-question.docx"
    paper.save(changed_paper)

    workbook, result = _convert(tmp_path, changed_paper)
    assert workbook["Sheet1"].max_row == 100
    assert any("Duplicate question number 1 in paper" in warning for warning in result.warnings)


def test_invalid_key_answer_warns_and_is_written_as_text(tmp_path):
    key = Document(KEY)
    key.tables[0].rows[1].cells[1].text = "e"
    changed_key = tmp_path / "invalid-key.docx"
    key.save(changed_key)

    workbook, result = _convert(tmp_path, key=changed_key)
    cell = workbook["Sheet1"]["M2"]
    assert cell.value == "E"
    assert cell.data_type == "s"
    assert any("invalid answer 'E'" in warning for warning in result.warnings)


def test_option_starting_with_equals_remains_a_string(tmp_path):
    paper = Document(PAPER)
    option = next(paragraph for paragraph in paper.paragraphs if paragraph.text.startswith("(A)"))
    option.text = "(A)\t=1"
    changed_paper = tmp_path / "formula-looking-option.docx"
    paper.save(changed_paper)

    workbook, _ = _convert(tmp_path, changed_paper)
    cell = workbook["Sheet1"]["E2"]
    assert cell.value == "=1"
    assert cell.data_type == "s"


def test_soft_breaks_are_outside_formatting_tags_for_all_sample_cells(tmp_path):
    workbook, _ = _convert(tmp_path)
    sheet = workbook["Sheet1"]
    invalid_break = re.compile(r"<(?:b|i|u|sup|sub)><br>|<br></(?:b|i|u|sup|sub)>")
    for row in range(2, 102):
        for column in ("C", "E", "G", "I", "K"):
            assert invalid_break.search(sheet[f"{column}{row}"].value or "") is None


def test_formatted_soft_break_regressions(tmp_path):
    workbook, _ = _convert(tmp_path)
    sheet = workbook["Sheet1"]
    q13_stem = _value(sheet, 13, "C")
    assert q13_stem.startswith(
        "<b>Assertion (A):</b> The fluoride content in drinking water should neither be too "
        "low nor too high.<br><b>Reason (R):</b> Deficiency of fluoride causes mottling of "
        "teeth and its excess causes dental cavities in children.<br><br>"
        "<b>अभिकथन (A):</b> "
    )
    q22_stem = _value(sheet, 22, "C")
    assert "<br><b>Column X</b><br>P. " in q22_stem
    assert "<br><b>स्तंभ Y</b><br>I. " in q22_stem
    assert (
        "</i>:<br><b>Vasthikarma:</b> a. Kala, b. Yoga, c. Karma"
        "<br><b>Number of snehavasthi:</b> 1. 10, 2. 18, 3. 5<br><br>"
    ) in _value(sheet, 73, "C")
    assert _value(sheet, 1, "E") == "360 kN/m<sup>2</sup>"
    assert "C<sub>v</sub>" in _value(sheet, 7, "E")


@pytest.mark.skipif(
    not NIB_PAPER.is_file() or not NIB_KEY.is_file(),
    reason="NIB validation sample DOCX files are unavailable",
)
def test_nib_stems_use_language_blocks_and_keep_numeric_lines_with_hindi(tmp_path):
    workbook, result = _convert(tmp_path, NIB_PAPER, NIB_KEY)
    sheet = workbook["Sheet1"]

    assert workbook["Sheet1"].max_row == 101
    assert not result.warnings
    assert _value(sheet, 4, "C") == (
        "Identify the part of the sentence that contains an error:<br>"
        "<u>Neither of the students</u> / <u>have submitted</u> / "
        "<u>the assignment on time.</u> / <u>No error</u>"
    )
    assert _value(sheet, 10, "C") == (
        "निम्नलिखित वाक्य में रेखांकित शब्द का भेद पहचानिए—<br>"
        "राम<u>तेज़</u>दौड़ता है।"
    )
    assert _value(sheet, 17, "C") == (
        "<b>Assertion (A):</b> Vaccination produces active immunity.<br>"
        "<b>Reason (R):</b> A vaccine stimulates the body to produce its own antibodies.<br>"
        "Choose the correct option.<br><br>"
        "<b>अभिकथन (A):</b>टीकाकरण से सक्रिय प्रतिरक्षा उत्पन्न होती है।<br>"
        "<b>कारण (R):</b>टीका शरीर को स्वयं प्रतिरक्षी (एंटीबॉडी) बनाने के लिए प्रेरित करता है।<br>"
        "सही विकल्प चुनिए।"
    )
    assert _value(sheet, 67, "C") == (
        "Find the next number in the series:<br>2, 6, 12, 20, 30, <b>?</b><br><br>"
        "श्रेणी में अगली संख्या ज्ञात कीजिए:<br>2, 6, 12, 20, 30, <b>?</b>"
    )
    for number in (4, 5, 10, 17, 20, 38, 67, 81, 100):
        expected_separators = 0 if number in (4, 5, 10) else 1
        assert _value(sheet, number, "C").count("<br><br>") == expected_separators
    assert _value(sheet, 14, "C") == (
        "<i>Escherichia coli</i> is a<br><br>"
        "<i>एशेरिकिया कोलाई</i> (<i>Escherichia coli</i>) एक"
    )


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("क्रेसल रेखाएँ (Kraissl's lines) क्या हैं?", True),
        ("यह एक शुद्ध हिन्दी वाक्य है।", True),
        ("दाब P=F/A; धारा I=V/R; शक्ति P=VI; E=mc2; F=ma; V=IR; R=V/I; C=Q/V", True),
        ("This is an English sentence.", False),
        ("What does the word ‘अग्नि’ mean in English?", False),
        ("2, 6, 12, 20, 30, ?", False),
    ],
)
def test_devanagari_detector_character_threshold(text, expected):
    paragraph = Document().add_paragraph(text)
    assert _is_mostly_devanagari(_paragraph_items(paragraph)) is expected


@pytest.mark.skipif(
    not NIB_PAPER.is_file() or not NIB_KEY.is_file(),
    reason="NIB validation sample DOCX files are unavailable",
)
def test_bilingual_source_stems_have_one_block_separator_for_both_papers(tmp_path):
    for paper, key in ((PAPER, KEY), (NIB_PAPER, NIB_KEY)):
        workbook, result = _convert(tmp_path, paper, key)
        assert not result.warnings
        questions = _parse_questions(paper, [])
        sheet = workbook["Sheet1"]
        for question in questions:
            hindi_start = next(
                (
                    index
                    for index, paragraph_items in enumerate(question.stem_paragraphs)
                    if _is_mostly_devanagari(paragraph_items)
                ),
                None,
            )
            if hindi_start is not None and hindi_start > 0:
                assert _value(sheet, question.number, "C").count("<br><br>") == 1
        if paper == NIB_PAPER:
            for number in (4, 5, 10):
                assert "<br><br>" not in _value(sheet, number, "C")


def test_original_sample_q81_stem_has_language_block_separator(tmp_path):
    workbook, result = _convert(tmp_path)
    assert not result.warnings
    assert _value(workbook["Sheet1"], 81, "C") == (
        "Kraissl's lines are<br><br>क्रेसल रेखाएँ (Kraissl's lines) क्या हैं?"
    )


def test_answer_validation_accepts_only_single_answer_letters(tmp_path):
    expected_answers = ["A", "B", "C", "D", "AB", "BC", "ABCD", "E"]
    paper_path, key_path = _create_documents(
        tmp_path, [1] * len(expected_answers), expected_answers
    )

    _, result = _convert(tmp_path, paper_path, key_path)

    invalid_warnings = [warning for warning in result.warnings if "invalid answer" in warning]
    assert invalid_warnings == [
        "Question 5: invalid answer 'AB'; expected A-D.",
        "Question 6: invalid answer 'BC'; expected A-D.",
        "Question 7: invalid answer 'ABCD'; expected A-D.",
        "Question 8: invalid answer 'E'; expected A-D.",
    ]


def test_english_only_stems_do_not_warn_or_add_paragraph_breaks(tmp_path):
    paper_path, key_path = _create_documents(tmp_path, [1, 1, 1])

    workbook, result = _convert(tmp_path, paper_path, key_path)

    assert not [warning for warning in result.warnings if "stem" in warning]
    assert all("<br><br>" not in _value(workbook["Sheet1"], number, "C") for number in range(1, 4))


def test_hindi_only_stems_do_not_warn_or_add_paragraph_breaks(tmp_path):
    paper_path, key_path = _create_documents(tmp_path, [1, 1, 1])
    paper = Document(paper_path)
    for paragraph in paper.paragraphs:
        if paragraph.text.startswith("Q"):
            paragraph.text = paragraph.text.replace("Question", "प्रश्न")
    paper.save(paper_path)

    workbook, result = _convert(tmp_path, paper_path, key_path)

    assert not [warning for warning in result.warnings if "stem" in warning]
    assert all("<br><br>" not in _value(workbook["Sheet1"], number, "C") for number in range(1, 4))


def test_mixed_stem_paragraph_counts_do_not_warn(tmp_path):
    paper_path, key_path = _create_documents(tmp_path, [2, 2, 2, 2, 1])

    _, result = _convert(tmp_path, paper_path, key_path)

    assert not [warning for warning in result.warnings if "stem" in warning]


def test_long_and_empty_stems_warn(tmp_path):
    paper_path, key_path = _create_documents(tmp_path, [3, 0])

    _, result = _convert(tmp_path, paper_path, key_path)

    stem_warnings = [warning for warning in result.warnings if "stem" in warning]
    assert stem_warnings == ["Question 2: stem is empty."]
