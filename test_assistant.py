"""Offline assistant integration checks using an isolated demo catalogue."""
import os
import shutil
import sqlite3
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
import app
from assistant_offline import interpret


def run():
    qt = app.QApplication.instance() or app.QApplication([])
    buttons = app.QMessageBox.StandardButton
    assert interpret('We received 20 more Samsung A14 screens.') == ('adjust', 'add 20 Samsung A14')
    assert interpret('Show me everything that changed this week') == ('summary', 'week')
    with TemporaryDirectory() as folder, patch.object(app, 'EXCEL_DIR', Path(folder)), \
            patch.object(app.QMessageBox, 'question') as confirm:
        path = Path(folder) / 'demo.json'
        shutil.copy(app.BASE / 'examples/demo_catalogue.json', path)
        with patch.object(app, 'DEFAULT', path):
            w = app.LCDApp()

            def ask(text):
                w.quick_request(text)
                return w.answer.toPlainText()

            assert '12 in store' in ask('Do we have DPA100 screens?')
            confirm.return_value = buttons.No
            assert 'Cancelled' in ask('I sold three of these today.')
            confirm.reset_mock()
            for text in ('Sold 3 of these', 'Sold 3 DPA100 and 2 DPB200',
                         'Sold 3 DPA100?', 'Sold -3 DPA100', 'Sold 2 DemoPhone',
                         'Sold 0 DPA100', 'Sold 13 DPA100', 'We received 2 unknown'):
                ask(text)
            confirm.assert_not_called()
            confirm.return_value = buttons.Yes
            assert '12 in store' in ask('How many DPA100 screens do we have?')
            assert '3 units' in ask('I sold nine of them today')
            assert not w.notice.isHidden()
            assert '3 in store' in ask('How many are left?')
            assert 'DPB200' in ask('What needs restocking?')
            assert w.notice.isHidden()
            assert '8 units' in ask('We received 5 more DPA100 screens today.')
            assert 'Added 5  /  Removed 9' in ask("Show today's transactions")
            assert '2 local events' in ask('What changed this week?')
            assert '8 in store' in ask('Stock DPA100')
            w.reload_catalogue()
            assert 'exact model' in ask('I sold 1 of these')
            with sqlite3.connect(w.ledger.path) as db:
                db.execute("UPDATE events SET stamp=datetime('now','-10 days') WHERE id=1")
            db.close()
            assert 'Added 5  /  Removed 0' in ask('Summary this week')
            w.close()


if __name__ == '__main__':
    run()
    print('Offline assistant workflow passed')
