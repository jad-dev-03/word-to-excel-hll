from dataclasses import dataclass
from typing import Literal


RunFormat = tuple[bool, bool, bool, bool, bool]
FormattedItem = tuple[Literal["text"], RunFormat, str] | tuple[Literal["br"]]
Line = list[FormattedItem]


@dataclass
class Question:
    number: int
    stem_blocks: list[list[Line]]
    options: dict[str, Line]

    @property
    def stem_paragraphs(self):
        return [line for block in self.stem_blocks for line in block]


@dataclass
class ConversionResult:
    question_count: int
    warnings: list[str]
    layout: str = "paragraph"


class DocumentReadError(ValueError):
    pass


class NoQuestionsFoundError(ValueError):
    pass


class UnsupportedLayoutError(ValueError):
    pass
