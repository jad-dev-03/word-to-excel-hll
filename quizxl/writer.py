from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from .formatting import _render_items
from .settings import Settings


HEADERS = (
    "SN", "Level", "Question Stem", "Question Img",
    "Option A", "Options1 Img", "Option B", "Options2 Img",
    "Option C", "Options3 Img", "Option D", "Options4 Img",
    "Answer Key",
)


def _render_stem(stem_blocks):
    blocks = []
    for block in stem_blocks:
        if not block:
            continue
        lines = []
        for index, line in enumerate(block):
            if index:
                lines.append(("br",))
            lines.extend(line)
        rendered = _render_items(lines)
        if rendered:
            blocks.append(rendered)
    return "<br><br>".join(blocks)


def write_workbook(questions, answers, output_path, settings: Settings):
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
        stem = _render_stem(question.stem_blocks)
        row_values = [
            question.number,
            settings.level,
            stem,
            None,
            _render_items(question.options.get("A", [])),
            None,
            _render_items(question.options.get("B", [])),
            None,
            _render_items(question.options.get("C", [])),
            None,
            _render_items(question.options.get("D", [])),
            None,
            answers.get(question.number, ""),
        ]
        for column, value in enumerate(row_values, start=1):
            cell = sheet.cell(row=row_number, column=column)
            if column == 1:
                cell.value = value
            elif value is not None:
                cell.value = value
                cell.data_type = "s"
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if column in (5, 7, 9, 11):
                cell.number_format = "@"
                if settings.lock_option_cells and isinstance(value, str) and value:
                    cell.quotePrefix = True

    workbook.save(output_path)
