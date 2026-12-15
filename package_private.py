"""Assemble a new test kit. No history, existing backups or unrelated files."""
from pathlib import Path
import shutil
from app import EXCEL_NAMES
from excel_sync import build_catalogue, save_catalogue_atomic

target = Path('dist/LCDCatalogueDesktop')
assert (target/'LCDCatalogueDesktop.exe').is_file()
dest = target/'data/excel'
dest.mkdir(parents=True, exist_ok=False)
source = Path('data/excel')
if source.is_dir():
    files = []
    if (source/'.lcd-pending.json').exists():
        raise RuntimeError('Complete Excel recovery before packaging.')
    for prefix in EXCEL_NAMES:
        candidates = [p for p in source.glob('*.xlsx') if p.name.upper().startswith(prefix)]
        if len(candidates) != 1:
            raise ValueError('Expected one closed .xlsx file starting with ' + prefix)
        files.append(Path(shutil.copyfile(candidates[0], dest/candidates[0].name)))
    save_catalogue_atomic(build_catalogue(*files), dest.parent/'lcd_catalogue.json')
    label = 'PRIVATE-Company-Test'
else:
    shutil.copyfile('examples/demo_catalogue.json', dest.parent/'lcd_catalogue.json')
    label = 'Demo'
shutil.copyfile('User-Guide.pdf', target/'User-Guide.pdf')
print(shutil.make_archive('dist/LCD-'+label, 'zip', 'dist', target.name))
