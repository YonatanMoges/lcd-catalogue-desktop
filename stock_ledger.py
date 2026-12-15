"""Local stock overrides. The imported catalogue always remains untouched."""
import sqlite3
from contextlib import closing
from lookup_engine import norm, number, product_code


def sku(name):
    return norm(product_code(name))


def totals(rows):
    result = {}
    for row in rows:
        key = norm(row.get('col_3'))
        if key:
            result[key] = result.get(key, 0) + max(0, number(row.get('col_19')) or 0)
    return result


class Ledger:
    def __init__(self, path, source):
        self.path = path.with_suffix(path.suffix + '.stock.sqlite3')
        self.source = source
        self.base = totals(source['inventory'])
        self.current = {}
        self.version = 0
        if self.path.exists():
            with closing(sqlite3.connect(self.path)) as db:
                for row in db.execute("""
                    SELECT id, code, label, imported, after_qty, action FROM events
                    WHERE id IN (SELECT max(id) FROM events GROUP BY code)
                """):
                    event, key, label, baseline, qty, action = row
                    self.version = max(event, self.version)
                    if action != 'Import' and not action.startswith('Excel '):
                        self.current[key] = (label, baseline, qty)

    def effective(self):
        rows = [r for r in self.source['inventory']
                if norm(r.get('col_3')) not in self.current]
        rows.extend({'col_3': key, 'col_19': qty, '_source_sheet': 'Local'}
                    for key, (_, _, qty) in self.current.items())
        return dict(self.source, inventory=rows)

    def conflicts(self):
        return [(name, qty, self.base.get(key, 0))
                for key, (name, old, qty) in self.current.items()
                if old != self.base.get(key, 0)]

    def save(self, label, action, after):
        key = sku(label)
        imported = self.base.get(key, 0)
        before = self.current[key][2] if key in self.current else imported
        if not key or not 0 <= after <= 100000 or int(after) != after:
            raise ValueError('Stock must be a whole number from 0 to 100,000.')
        with closing(sqlite3.connect(self.path, timeout=2)) as db, db:
            db.execute('BEGIN IMMEDIATE')
            db.execute("""CREATE TABLE IF NOT EXISTS events (
                id INTEGER PRIMARY KEY, stamp TEXT DEFAULT CURRENT_TIMESTAMP,
                code TEXT, label TEXT, action TEXT, imported REAL,
                before_qty REAL, after_qty INTEGER)""")
            if db.execute('SELECT coalesce(max(id),0) FROM events').fetchone()[0] != self.version:
                raise ValueError('Stock changed in another window. Refresh before retrying.')
            event = db.execute("""INSERT INTO events
                (code,label,action,imported,before_qty,after_qty) VALUES (?,?,?,?,?,?)""",
                (key, str(label), action, imported, before, int(after))).lastrowid
        self.version = event
        if action == 'Import':
            self.current.pop(key, None)
        else:
            self.current[key] = (label, imported, int(after))

    def history(self):
        if not self.version:
            return 'No local changes yet.'
        with closing(sqlite3.connect(self.path)) as db:
            return '\n\n'.join(
                f'{stamp}  ·  {action}\n{name}\n{old:g} → {new:g} units'
                for stamp, action, name, old, new in db.execute("""
                    SELECT datetime(stamp,'localtime'), action, label, before_qty, after_qty
                    FROM events ORDER BY id DESC LIMIT 100"""))
