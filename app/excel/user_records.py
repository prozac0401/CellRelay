"""Read and validate the complete Add individual user input before any Add."""

from __future__ import annotations

import re
from collections.abc import Callable
from dataclasses import dataclass

from openpyxl.utils import get_column_letter

_BATCH_SIZE = 512
_USER_ID = re.compile(r"[a-zA-Z0-9_+-]+(?:\.[a-zA-Z0-9_+-]+)*")
# Inclusive, 1-based first row, last row, first column, last column.
RangeReader = Callable[[int, int, int, int], tuple[tuple, ...]]


@dataclass(frozen=True, slots=True)
class UserRecord:
    cell: str
    email: str
    name: str
    team: str


def _team_column(
    read: RangeReader, start_row: int, id_column: int, max_column: int
) -> int:
    """Find the Name header above a start or resume cell, then its Team column."""
    name_column = id_column + 1
    if name_column <= max_column:
        for end in range(start_row - 1, 0, -_BATCH_SIZE):
            first = max(1, end - _BATCH_SIZE + 1)
            values = read(first, end, name_column, name_column)
            for row, (value,) in enumerate(reversed(values)):
                if value != "Name":
                    continue
                header_row = end - row
                headers = read(header_row, header_row, 1, max_column)[0]
                if headers.count("Team") != 1 or headers[id_column - 1] == "Team":
                    raise ValueError(
                        f"{header_row}행에 ID와 별도로 Team 열이 정확히 하나 있어야 합니다."
                    )
                return headers.index("Team") + 1
    raise ValueError("ID 열 바로 오른쪽의 시작 행 위에 Name 머리글이 필요합니다.")


def read_user_table(
    read: RangeReader, start_row: int, id_column: int, max_row: int, max_column: int
) -> list[UserRecord]:
    """Use the same field checks and stop condition for COM and OOXML."""
    team_column = _team_column(read, min(start_row, max_row + 1), id_column, max_column)
    id_letter = get_column_letter(id_column)
    name_letter = get_column_letter(id_column + 1)
    team_letter = get_column_letter(team_column)
    records = []
    for first in range(start_row, max_row + 1, _BATCH_SIZE):
        last = min(first + _BATCH_SIZE - 1, max_row)
        users = read(first, last, id_column, id_column + 1)
        teams = read(first, last, team_column, team_column)
        for row, ((user_id, name), (team,)) in enumerate(
            zip(users, teams, strict=True), first
        ):
            if user_id is None or user_id == "":
                return records
            cell = f"{id_letter}{row}"
            if (
                not isinstance(user_id, str)
                or len(user_id) > 64
                or not _USER_ID.fullmatch(user_id)
            ):
                raise ValueError(
                    f"{cell}: 공백과 도메인 없이 사용자 ID만 입력하세요."
                )
            if (
                not isinstance(name, str)
                or not 1 <= len(name) <= 100
                or name != name.strip()
                or not name.replace(" ", "").isalnum()
            ):
                raise ValueError(
                    f"{name_letter}{row}: Name에 문자, 숫자, 단어 사이 공백으로 "
                    "이름을 1~100자 입력하세요."
                )
            if not isinstance(team, str) or not team.strip() or not team.isprintable():
                raise ValueError(f"{team_letter}{row}: Team에 정확한 팀 이름을 입력하세요.")
            if name == "Name" and team == "Team":
                raise ValueError(f"{row}행에 머리글이 반복됩니다. 시작 셀을 확인하세요.")
            records.append(UserRecord(cell, user_id + "@samsung.com", name, team))
    return records
