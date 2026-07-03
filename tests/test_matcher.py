from engine.matcher import match_building

MASTER_LIST = {"123 main st": "JP-001", "456 elm ave": "JP-002"}


def test_matches_despite_formatting_differences():
    assert match_building("123 Main St.", MASTER_LIST) == "JP-001"


def test_returns_none_when_not_in_master_list():
    assert match_building("999 Unknown Ave", MASTER_LIST) is None


def test_returns_none_for_missing_address():
    assert match_building(None, MASTER_LIST) is None
