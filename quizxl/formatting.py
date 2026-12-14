from typing import Literal

from docx.enum.text import WD_UNDERLINE
from docx.text.paragraph import Paragraph

from .models import FormattedItem, Line, RunFormat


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


def _paragraph_items(paragraph: Paragraph, prefix_length: int = 0) -> Line:
    items: Line = []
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
                    if items and items[-1][0] == "text" and items[-1][1] == formatting:
                        previous = items[-1]
                        items[-1] = ("text", formatting, previous[2] + segment)
                    else:
                        items.append(("text", formatting, segment))
                if index < len(segments) - 1:
                    items.append(("br",))
    return items


def _trim_items(items: Line) -> Line:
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


def _render_items(items: Line) -> str:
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
