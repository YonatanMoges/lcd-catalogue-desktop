"""Transactional Excel edits. Only staged copies are opened by Excel."""
import hashlib
import json
import os
import shutil
import sqlite3
import uuid
from contextlib import closing, contextmanager
from datetime import datetime
from pathlib import Path

from excel_sync import INVENTORY_SHEET, build_catalogue, save_catalogue_atomic
from stock_ledger import sku, norm, totals
from lookup_engine import product_code

MOVES = 'LCD movements'
HEAD = ['Local time', 'Inventory key', 'Operation', 'Before', 'Change', 'After']


def require(ok, reason):
    if not ok:
        raise ValueError(reason)


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def fingerprint(files):
    return [digest(p) for p in files]


@contextmanager
def guard(folder):
    from PySide6.QtCore import QLockFile
    lock = QLockFile(str(folder / '.lcd.lock'))
    lock.setStaleLockTime(0)
    require(lock.tryLock(0), 'Another inventory update is running.')
    try:
        yield
    finally:
        lock.unlock()


def available(path):
    require(not (path.parent / ('~$' + path.name)).exists(), 'Close Excel first.')
    if os.name == 'nt':
        import win32file
        try:
            win32file.CreateFile(str(path), 0xC0000000, 0, None, 3, 0, None).Close()
        except Exception as e:
            raise ValueError(f'Close Excel and check write permissions for {path.name}.') from e


def recover(folder, db):
    marker = folder / '.lcd-pending.json'
    if not marker.exists():
        return
    record = json.loads(marker.read_text(encoding='utf8'))
    tx = uuid.UUID(record['id']).hex
    backup = folder / 'LCD backups' / tx
    require(record['database'] == str(db.resolve()) and db.exists(),
            'Recovery needs the original history database. Keep this folder intact.')
    with closing(sqlite3.connect(db)) as con:
        committed = con.execute('SELECT 1 FROM lcd_commits WHERE tx=?', (tx,)).fetchone()
    if not committed:
        for name, old, new in record['files']:
            require(Path(name).name == name and name.lower().endswith('.xlsx'),
                    'Invalid recovery manifest.')
            path = folder / name
            if digest(path) == old:
                continue
            require(digest(path) == new and digest(backup / name) == old,
                    'Workbook changed during recovery. Review LCD backups before continuing.')
            available(path)
            temp = backup / 'restore.tmp'
            shutil.copyfile(backup / name, temp)
            os.replace(temp, path)
    marker.unlink()


def put(sheet, row, column, value):
    cell = sheet.Cells(row, column)
    if isinstance(value, str):
        cell.NumberFormat = '@'
    cell.Value2 = value


def append_row(sheet, values):
    row = sheet.UsedRange.Row + sheet.UsedRange.Rows.Count
    require(row < 100000, 'Unexpected sheet size.')
    for col, value in values.items():
        put(sheet, row, col, value)


def edit_excel(paths, source, label, action, before, after, new):
    import win32com.client
    excel = win32com.client.DispatchEx('Excel.Application')
    books = []
    try:
        excel.Visible = False
        excel.EnableEvents = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3
        for path in (paths if new else paths[2:]):
            book = excel.Workbooks.Open(str(path.resolve()), UpdateLinks=0, ReadOnly=False,
                                        IgnoreReadOnlyRecommended=True, AddToMru=False)
            books.append(book)
            require(not book.ReadOnly, 'Workbook is read-only.')
        if new:
            append_row(books[0].Worksheets(new['compat']), {
                1: label, 3: new['name'], 4: new['models']})
            append_row(books[1].Worksheets(new['category']), {
                2: label, 3: new['name'] + ' / ' + new['models'] + ' /', 6: new['price']})
        book = books[-1]
        sheet = book.Worksheets(INVENTORY_SHEET)
        require(str(sheet.Cells(2, 19).Value2).strip().lower() == 'total',
                'Inventory column S must contain Total in row 2.')
        rows = [r for r in source['inventory'] if norm(r['col_3']) == sku(label)]
        require(len(rows) <= 1, 'Multiple inventory rows match. Resolve them in Excel.')
        last = max(r['row_number'] for r in source['inventory'])
        footer = last + 1
        require(str(sheet.Cells(footer, 2).Value2).strip().lower() == 'total pcs',
                'Unexpected inventory footer. Update the workbook manually.')
        if rows:
            row = rows[0]['row_number']
        else:
            row = footer
            sheet.Rows(row).Insert(Shift=-4121, CopyOrigin=0)
            footer += 1
            price = next(r for r in source['prices'] if r['Model'] == label) if not new else None
            for col, value in {1: int(sheet.Cells(last, 1).Value2)+1,
                               2: new['category'] if new else price['_source_sheet'],
                               3: product_code(label), 4: new['price'] if new else price['_main_selling_price'],
                               5: 0}.items():
                if value is not None:
                    put(sheet, row, col, value)
            # Reuse the relative stock formula only when it is a formula for a regular row.
            prev = sheet.Cells(last, 19)
            require(prev.HasFormula, 'No inventory formula template. Add the row in Excel.')
            template = prev.FormulaR1C1
            if MOVES.lower() in template.lower():
                require(template.startswith('=(') and ')+SUMIF(' in template.upper(), 'Unknown stock formula.')
                template = '=' + template[2:template.upper().rfind(')+SUMIF(')]
            sheet.Cells(row, 19).FormulaR1C1 = template
            excel.Calculate()
            require(sheet.Cells(row, 19).Value2 == 0, 'New row did not start at zero.')
        if MOVES not in [s.Name for s in book.Worksheets]:
            moves = book.Worksheets.Add(After=book.Worksheets(book.Worksheets.Count))
            moves.Name = MOVES
            for i, title in enumerate(HEAD, 1):
                put(moves, 1, i, title)
            moves.Columns('A:F').ColumnWidth = 21
        moves = book.Worksheets(MOVES)
        require([moves.Cells(1, i).Value2 for i in range(1, 7)] == HEAD,
                'Unexpected movement worksheet format.')
        cell = sheet.Cells(row, 19)
        require(cell.Value2 == before, 'Excel recalculated a different starting count.')
        if MOVES.lower() not in str(cell.Formula).lower():
            original = cell.Formula[1:] if cell.HasFormula else str(before)
            # Escape Excel wildcard characters in the exact inventory key.
            key = sku(label).replace('~', '~~').replace('*', '~*').replace('?', '~?').replace('"','""')
            cell.Formula = f"""=({original})+SUMIF('{MOVES}'!B:B,"={key}",'{MOVES}'!E:E)"""
        append_row(moves, dict(enumerate([datetime.now().isoformat(timespec='seconds'),
                                         sku(label), action, before, after-before, after], 1)))
        excel.Calculate()
        require(cell.Value2 == after, 'Stock validation failed.')
        expected = sum(r['col_19'] for r in source['inventory']) + after - before
        total = sheet.Cells(footer, 19)
        if total.Value2 != expected:
            import re
            formula = str(total.Formula).replace('$', '').upper()
            require(re.fullmatch(r'=SUM\(S[34]:S\d+\)', formula),
                    'Cannot safely extend the inventory total.')
            total.Formula = f'=SUM(S4:S{footer-1})'
            excel.Calculate()
        require(total.Value2 == expected, 'Inventory footer failed validation.')
        for book in books:
            book.Save()
    finally:
        try:
            for book in reversed(books):
                book.Close(False)
        finally:
            excel.Quit()


def write(files, signature, ledger, label, action, after, new=None):
    require(files and all(p.suffix.lower() == '.xlsx' for p in files),
            'Select the three original .xlsx workbooks. Macro-enabled files are read only.')
    folder = files[0].parent
    with guard(folder):
        recover(folder, ledger.path)
        require(signature == fingerprint(files), 'Excel changed. Wait for sync and retry.')
        require(not ledger.current, 'Legacy local changes detected. Reconcile them before editing Excel.')
        source = ledger.source
        key = sku(label)
        prices = [r for r in source['prices'] if sku(r['Model']) == key]
        counts = totals(source['inventory'])
        if new:
            require(key and not prices and key not in counts, 'This product code is already registered.')
        else:
            require(len(prices) == 1, 'Use a unique LCD product code.')
        before = counts.get(key, 0)
        require(0 <= after <= 100000 and after == int(after) and before == int(before),
                'Only whole stock counts between 0 and 100,000 are supported.')
        for p in files:
            available(p)
        tx = uuid.uuid4().hex
        backup = folder / 'LCD backups' / tx
        stage = backup / 'staging'
        stage.mkdir(parents=True)
        paths = [stage / p.name for p in files]
        marker = folder / '.lcd-pending.json'
        try:
            for p, target in zip(files, paths):
                shutil.copy2(p, backup / p.name)
                shutil.copy2(backup / p.name, target)
            require(fingerprint(paths) == signature, 'Concurrent edit detected.')
            edit_excel(paths, source, label, action, before, after, new)
            updated = build_catalogue(*paths)
            counts[key] = after
            require(totals(updated['inventory']) == counts, 'Unexpected inventory change.')
            for table in ('prices', 'compatibility'):
                require(len(updated[table]) == len(source[table]) + int(bool(new)),
                        'Workbook row count changed unexpectedly.')
            if new:
                require(any(r['Model'] == label and r['_main_selling_price'] == new['price']
                            for r in updated['prices']), 'Selling price did not validate.')
            changed = [(p.name, old, digest(q)) for p, q, old in zip(files, paths, signature)
                       if digest(q) != old]
            with closing(sqlite3.connect(ledger.path)) as db:
                db.execute('CREATE TABLE IF NOT EXISTS lcd_commits(tx TEXT PRIMARY KEY)')
                db.execute("""CREATE TABLE IF NOT EXISTS events (
                    id INTEGER PRIMARY KEY, stamp TEXT DEFAULT CURRENT_TIMESTAMP, code TEXT,
                    label TEXT, action TEXT, imported REAL, before_qty REAL, after_qty INTEGER)""")
                db.commit()
                with db:
                    db.execute('BEGIN IMMEDIATE')
                    require(db.execute('SELECT coalesce(max(id),0) FROM events').fetchone()[0]
                            == ledger.version, 'Stock history changed. Refresh first.')
                    save_catalogue_atomic(dict(id=tx, database=str(ledger.path.resolve()), files=changed), marker)
                    require(fingerprint(files) == signature, 'Concurrent edit detected.')
                    for name, old, result in changed:
                        dest = folder / name
                        available(dest)
                        require(digest(dest) == old, 'File changed during save.')
                        os.replace(stage / name, dest)
                        require(digest(dest) == result, 'File verification failed.')
                    db.execute('INSERT INTO lcd_commits VALUES (?)', (tx,))
                    db.execute('INSERT INTO events(code,label,action,imported,before_qty,after_qty) VALUES(?,?,?,?,?,?)',
                               (key, label, 'Excel '+action, before, before, after))
            return updated
        finally:
            recover(folder, ledger.path)
            shutil.rmtree(stage, ignore_errors=True)
