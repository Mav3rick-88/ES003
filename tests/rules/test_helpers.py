import pandas as pd

from es003_iva.rules._helpers import (
    blank_if_zero,
    first_match_lookup,
    normalize_join_key,
    sumif,
    vlookup,
)


def test_blank_if_zero_blanks_numeric_zero_but_keeps_text_zero():
    # En Excel, "0"=0 (texto vs numero) es FALSO: un "0" de texto debe
    # conservarse, solo un cero numerico real se vuelve "".
    serie = pd.Series([0, 0.0, "0", "GT", ""])

    resultado = blank_if_zero(serie)

    assert resultado.tolist() == ["", "", "0", "GT", ""]


def test_normalize_join_key_equates_text_and_numeric_forms_of_the_same_code():
    assert normalize_join_key(2011554) == normalize_join_key("2011554")
    assert normalize_join_key(2011554.0) == "2011554"
    assert normalize_join_key(" 2011554 ") == "2011554"
    assert normalize_join_key(None) is None
    assert normalize_join_key(float("nan")) is None
    assert normalize_join_key("") is None


def test_vlookup_matches_keys_across_text_and_numeric_columns():
    keys = pd.Series(["2011554"])
    table = pd.DataFrame({"B": [2011554], "D": [21410100]})

    assert vlookup(keys, table, "B", "D").tolist() == [21410100]


def test_sumif_matches_keys_across_text_and_numeric_columns():
    df = pd.DataFrame({"B": ["2011554"], "AJ": [1.0]})
    key_value = pd.Series([2011554])

    assert sumif(df, "B", key_value, "AJ").tolist() == [1.0]


def test_first_match_lookup_key_is_normalized_for_get_by_normalized_value():
    df = pd.DataFrame({"B": [2011554], "C": ["S001"]})

    mapping = first_match_lookup(df, "B", "C")

    assert mapping.get(normalize_join_key("2011554")) == "S001"
