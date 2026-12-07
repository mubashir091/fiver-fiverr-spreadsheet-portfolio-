import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook


def main():
    if len(sys.argv) != 2:
        raise SystemExit('Usage: recalculate_xlsx.py WORKBOOK.xlsx')
    workbook_path = Path(sys.argv[1]).resolve()
    if not workbook_path.is_file():
        raise FileNotFoundError(workbook_path)
    with tempfile.TemporaryDirectory(prefix='xlsx-recalc-') as temp_dir:
        temp_path = Path(temp_dir)
        output_dir = temp_path / 'recalculated'
        output_dir.mkdir()
        profile_dir = temp_path / 'lo-profile'
        command = [
            'libreoffice',
            '--headless',
            '-env:UserInstallation=' + profile_dir.as_uri(),
            '--convert-to', 'xlsx',
            '--outdir', str(output_dir),
            str(workbook_path),
        ]
        result = subprocess.run(command, capture_output=True, text=True, timeout=180)
        converted = output_dir / workbook_path.name
        if result.returncode != 0 or not converted.is_file():
            raise RuntimeError(
                'LibreOffice recalculation failed. '
                + result.stdout + '\n' + result.stderr
            )
        check = load_workbook(converted, data_only=True, read_only=True)
        required = {
            'Dashboard': ['A9', 'C9', 'E9', 'G9', 'A13', 'C13', 'E13'],
            'Monthly Trends': ['B2', 'C2'],
            'Product Analysis': ['B2', 'C2'],
        }
        missing = []
        for sheet_name, cells in required.items():
            for cell_ref in cells:
                if check[sheet_name][cell_ref].value is None:
                    missing.append(sheet_name + '!' + cell_ref)
        check.close()
        if missing:
            raise RuntimeError('Formula results are still blank: ' + ', '.join(missing))
        # Replace only after the converted workbook passes the cache checks.
        workbook_path.write_bytes(converted.read_bytes())
    print('Recalculated workbook and verified cached formula results: ' + str(workbook_path))


if __name__ == '__main__':
    main()