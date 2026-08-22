from typing import TypedDict


class ManifestRecord(TypedDict):
    record_id: str
    excel_row: int
    image_name: str
    image_id: str
    image_file: str
    initial_score: int | None


class Progress(TypedDict):
    source_workbook: str
    source_sheet: str
    answer_column: str
    random_seed: int
    random_order: list[str]
    current_index: int
    scores: dict[str, int]
    updated_at: str
