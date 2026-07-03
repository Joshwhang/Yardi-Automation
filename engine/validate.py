from __future__ import annotations

import math


def validate_fee(raw_fee: object) -> tuple[bool, float | None]:
    if raw_fee is None or isinstance(raw_fee, bool):
        return False, None

    if isinstance(raw_fee, (int, float)):
        value = float(raw_fee)
    elif isinstance(raw_fee, str):
        cleaned = raw_fee.strip().replace("$", "").replace(",", "")
        try:
            value = float(cleaned)
        except ValueError:
            return False, None
    else:
        return False, None

    if not math.isfinite(value) or value <= 0:
        return False, None
    return True, value
