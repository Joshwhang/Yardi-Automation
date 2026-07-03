from engine.normalize import normalize_address


def test_normalizes_case_and_whitespace():
    assert normalize_address("  123  Main   St  ") == "123 main st"


def test_treats_punctuation_as_insignificant():
    assert normalize_address("123 Main St.") == normalize_address("123 Main St")


def test_handles_none():
    assert normalize_address(None) == ""


def test_handles_empty_string():
    assert normalize_address("") == ""
