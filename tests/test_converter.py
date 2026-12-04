import re
from pathlib import Path

from docx import Document
from openpyxl import load_workbook

from converter import HEADERS, convert_documents


SAMPLES = Path(__file__).parents[1] / "samples"
PAPER = SAMPLES / "120 Q test data.docx"
KEY = SAMPLES / "120 Q Ans Key Test data.docx"


def _convert(tmp_path, paper=PAPER, key=KEY):
    output = tmp_path / "converted.xlsx"
    result = convert_documents(paper, key, output)
    return load_workbook(output, data_only=False), result


def _value(sheet, number: int, column: str):
    return sheet[f"{column}{number + 1}"].value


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
