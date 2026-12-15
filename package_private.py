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
    # Exercise the real Windows Excel bridge only on temporary duplicates.
    from tempfile import TemporaryDirectory
    from excel_write import write, fingerprint
    from stock_ledger import Ledger, totals, sku
    from lookup_engine import lookup
    from uuid import uuid4
    with TemporaryDirectory() as temp:
        work = Path(temp)
        copies = [Path(shutil.copyfile(p, work/p.name)) for p in files]
        code = 'SM-TEST' + uuid4().hex[:10].upper()
        new = dict(name='Example Phone', models='EXAMPLE001', price=20.75,
                   category='SM', compat='三星')
        for action, expected in [('Register', 5), ('Receive', 10), ('Sell', 8), ('Correct stock', 6)]:
            print('Checking Excel on temporary copies:', action)
            ledger = Ledger(work/'test.json', build_catalogue(*copies))
            write(copies, fingerprint(copies), ledger, code, action, expected,
                  new if action == 'Register' else None)
            updated = build_catalogue(*copies)
            assert totals(updated['inventory'])[sku(code)] == expected
            assert any(r['product'] == code for r in lookup(updated, code)['products'])
        assert not (work/'.lcd-pending.json').exists()
    save_catalogue_atomic(build_catalogue(*files), dest.parent/'lcd_catalogue.json')
    label = 'PRIVATE-Company-Test'
else:
    shutil.copyfile('examples/demo_catalogue.json', dest.parent/'lcd_catalogue.json')
    label = 'Demo'
shutil.copyfile('User-Guide.pdf', target/'User-Guide.pdf')
print(shutil.make_archive('dist/LCD-'+label, 'zip', 'dist', target.name))
