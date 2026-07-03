from engine.validate import validate_fee


def test_accepts_positive_number():
    assert validate_fee(2500) == (True, 2500.0)


def test_accepts_formatted_currency_string():
    assert validate_fee("$2,500.00") == (True, 2500.0)


def test_rejects_none():
    assert validate_fee(None) == (False, None)


def test_rejects_zero():
    assert validate_fee(0) == (False, None)


def test_rejects_negative():
    assert validate_fee(-100) == (False, None)


def test_rejects_non_numeric_text():
    assert validate_fee("not a number") == (False, None)


def test_rejects_empty_string():
    assert validate_fee("") == (False, None)


def test_rejects_nan_float():
    assert validate_fee(float("nan")) == (False, None)


def test_rejects_nan_string():
    assert validate_fee("nan") == (False, None)


def test_rejects_inf_float():
    assert validate_fee(float("inf")) == (False, None)


def test_rejects_inf_string():
    assert validate_fee("inf") == (False, None)
