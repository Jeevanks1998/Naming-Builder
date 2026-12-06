"""Checks before saving. Rules are added once the original workbook is inspected."""


def missing_fields(required: list[str], values: dict) -> list[str]:
    return [f for f in required if not str(values.get(f, "") or "").strip()]
