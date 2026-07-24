from es003_iva.config import load_settings


def test_load_settings_reads_real_macro_file():
    settings = load_settings()

    assert settings.society == "S003"
    assert settings.country == "El Salvador"
    assert settings.year_yyyy == "2026"
    assert settings.month_mm == "05"
    assert settings.file_template_calculo_iva.lower().endswith(".xlsb")


def test_vencimiento_rolls_over_to_next_month():
    settings = load_settings()

    vencimiento = settings.vencimiento

    assert vencimiento.day == 12
    fecha = settings.full_date.split(".")
    mes_origen = int(fecha[1])
    if mes_origen == 12:
        assert vencimiento.month == 1
    else:
        assert vencimiento.month == mes_origen + 1
