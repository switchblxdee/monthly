"""Prepare legacy Excel workbooks for the existing XLSX reader."""
from contextlib import contextmanager
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
from zipfile import is_zipfile


@contextmanager
def readable_workbook(path):
    source = Path(path).resolve()
    if source.suffix.lower() != '.xls' or not source.is_file():
        yield source
        return

    with TemporaryDirectory(prefix='golos-xls-') as name:
        folder = Path(name)
        converted = folder / (source.stem + '.xlsx')
        if is_zipfile(source):
            shutil.copyfile(source, converted)
        else:
            try:
                subprocess.run(
                    ['soffice', '-env:UserInstallation=' + (folder / 'profile').as_uri(),
                     '--headless', '--convert-to', 'xlsx', '--outdir', str(folder), str(source)],
                    check=True, capture_output=True, timeout=120,
                )
            except (OSError, subprocess.SubprocessError) as error:
                raise ValueError('Не удалось прочитать .xls. Установите LibreOffice или сохраните книгу в формате .xlsx') from error
            if not converted.is_file():
                raise ValueError('LibreOffice не смог преобразовать .xls в .xlsx')
        yield converted
