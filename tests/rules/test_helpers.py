import pandas as pd

from es003_iva.rules._helpers import blank_if_zero


def test_blank_if_zero_blanks_numeric_zero_but_keeps_text_zero():
    # En Excel, "0"=0 (texto vs numero) es FALSO: un "0" de texto debe
    # conservarse, solo un cero numerico real se vuelve "".
    serie = pd.Series([0, 0.0, "0", "GT", ""])

    resultado = blank_if_zero(serie)

    assert resultado.tolist() == ["", "", "0", "GT", ""]
