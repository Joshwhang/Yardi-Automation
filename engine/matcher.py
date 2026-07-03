from __future__ import annotations

from engine.normalize import normalize_address


def match_building(raw_address: object, master_list: dict[str, str]) -> str | None:
    if not raw_address:
        return None
    return master_list.get(normalize_address(str(raw_address)))
