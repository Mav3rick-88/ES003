from es003_iva.config import load_settings
from es003_iva.io_utils import missing_paths, required_paths


def test_required_paths_matches_original_vba_count():
    settings = load_settings()

    paths = required_paths(settings)

    # clsFilesVerify.arrayConstructor declaraba Dim arrayOfPaths(1 To 12)
    assert len(paths) == 12


def test_missing_paths_reports_real_environment_state():
    settings = load_settings()

    missing = missing_paths(settings)

    # Informativo: en este entorno puede haber archivos del mes en curso
    # que aun no existan; solo verificamos que la funcion no falle y que
    # devuelva una lista (vacia o no) de Path.
    assert isinstance(missing, list)
    for path in missing:
        assert not path.is_file()
