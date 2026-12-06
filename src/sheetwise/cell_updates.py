"""Rules shared by review suggestions and workbook edits."""

from datetime import date
import math
from typing import Any


def is_empty_destination(value: Any, excel_data_type: str) -> bool:
    """An apparently missing value can still occupy a cell."""
    return excel_data_type != "f" and value in (None, "")


def convert_proposed_value(value: Any, field: str, rule: dict[str, Any]) -> date | int | float:
    """Validate and convert a proposed date or amount using the active schema."""
    if field == "date" and rule.get("type") == "date":
        if not isinstance(value, str):
            raise ValueError("Dates must use ISO 8601 strings (YYYY-MM-DD)")
        try:
            result = date.fromisoformat(value)
        except ValueError as exc:
            raise ValueError(f"Invalid ISO date: {value!r}") from exc
        if not 1900 <= result.year <= 9999:
            raise ValueError("Excel date is outside the supported date range")
        return result

    if field == "amount" and rule.get("type") == "number":
        if isinstance(value, bool) or not isinstance(value, (int, float)):
            raise ValueError("Amount must be a JSON number")
        if not math.isfinite(value):
            raise ValueError("Non-finite numeric amount")
        if rule.get("positive") and value <= 0:
            raise ValueError("Amount must be positive according to the schema")
        return value

    raise ValueError(f"Unsupported export field/type: {field}")
