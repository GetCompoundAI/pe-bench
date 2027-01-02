import functools
import re

_CELL_COORD_REGEX = re.compile(r"^([A-Z]+)([0-9]+)$")


@functools.lru_cache(maxsize=1000)
def column_letter_to_idx(column_letter: str) -> int:
    return (
        sum(
            (ord(char) - ord("A") + 1) * (26**i)
            for i, char in enumerate(reversed(column_letter))
        )
        - 1
    )


@functools.lru_cache(maxsize=1000)
def idx_to_column_letter(idx: int) -> str:
    result = ""
    idx += 1
    while idx > 0:
        idx, remainder = divmod(idx - 1, 26)
        result = chr(ord("A") + remainder) + result
    return result


@functools.lru_cache(maxsize=100000)
def cell_coord_to_indices(cell_coord: str) -> tuple[int, int]:
    match = _CELL_COORD_REGEX.match(cell_coord)
    if not match:
        raise ValueError(f"Invalid cell reference: {cell_coord}")
    col_str, row_str = match.groups()

    col_idx = column_letter_to_idx(col_str)
    row_idx = int(row_str) - 1
    return row_idx, col_idx


@functools.lru_cache(maxsize=100000)
def indices_to_cell_coord(row_idx: int, col_idx: int) -> str:
    col_str = idx_to_column_letter(col_idx)
    row_str = str(row_idx + 1)
    return col_str + row_str
