from dataclasses import dataclass


LEVEL_CHOICES = ("EASY", "MEDIUM", "HARD")


@dataclass(frozen=True)
class Settings:
    level: str = "EASY"
    lock_option_cells: bool = True
