"""Excel input adapter."""
from pathlib import Path
import pandas as pd
from .validators import validate_workbook_frame

def read_employees(file_path: Path) -> pd.DataFrame:
    if not file_path.exists():
        raise FileNotFoundError(f"Input workbook not found: {file_path}")
    try:
        frame = pd.read_excel(file_path, engine="openpyxl")
    except Exception as exc:
        raise ValueError(f"Could not read Excel workbook '{file_path}': {exc}") from exc
    return validate_workbook_frame(frame)
