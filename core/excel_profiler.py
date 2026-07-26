from __future__ import annotations

from typing import IO

import pandas as pd


def read_workbook(file: IO | str) -> dict[str, pd.DataFrame]:
    xls = pd.ExcelFile(file)
    return {sheet: xls.parse(sheet) for sheet in xls.sheet_names}
