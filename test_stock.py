"""Run with python test_stock.py from the desktop project."""
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
import app
from stock_ledger import Ledger


def run():
    qt = app.QApplication.instance() or app.QApplication([])
    buttons = app.QMessageBox.StandardButton
    with TemporaryDirectory() as folder, patch.object(app, 'EXCEL_DIR', Path(folder)), \
            patch.object(app.QMessageBox, 'question') as confirm:
        path = Path(folder) / 'test.json'
        source = json.loads((app.BASE / 'examples/demo_catalogue.json').read_text(encoding='utf-8'))
        path.write_text(json.dumps(source), encoding='utf-8')
        with patch.object(app, 'DEFAULT', path):
            w = app.LCDApp()

            def ask(command):
                w.command.setText(command)
                w.ask()
                return w.answer.toPlainText()

            confirm.return_value = buttons.No
            assert 'Cancelled' in ask('Remove 2 DPA100')
            assert '12 in store' in ask('Stock DPA100')
            confirm.return_value = buttons.Yes
            w.search_input.setText('DemoPhone A1')
            w.search()
            w.table.selectRow(0)
            w.add_to_quotation()
            w.search_input.setText("DemoPhone A1")
            stale = Ledger(path, source)
            assert '2 units' in ask('Remove 10 DPA100')
            assert w.quote_items[0]['stock'] == 2
            assert w.table.item(0, 3).text() == '2'
            try:
                stale.save('MS - DEMO-DPA100', 'Add', 13)
            except ValueError:
                pass
            else:
                raise AssertionError('stale update')
            confirm.reset_mock()
            for command in ['Remove 3 DPA100', 'Add 0 DPA100', 'Add 3 unknown', 'Add 2 DemoPhone']:
                ask(command)
            confirm.assert_not_called()
            assert '7 units' in ask('Add 5 DPA100')
            assert '5 units' in ask('Add 5 DPB200')
            assert json.loads(path.read_text(encoding='utf-8')) == source
            w.close()
            w = app.LCDApp()
            assert '7 in store' in ask('Stock DPA100')
            assert '12 → 2' in ask('history')
            source['inventory'][0]['col_19'] = 18
            path.write_text(json.dumps(source), encoding='utf-8')
            w.reload_catalogue()
            assert '7 in store' in ask('Stock DPA100')
            assert len(w.ledger.conflicts()) == 1
            confirm.return_value = buttons.No
            w.reconcile()
            assert not w.ledger.conflicts()
            source['inventory'][0]['col_19'] = 21
            path.write_text(json.dumps(source), encoding='utf-8')
            w.reload_catalogue()
            confirm.return_value = buttons.Yes
            w.reconcile()
            w.reload_catalogue()
            assert '21 in store' in ask('Stock DPA100')
            assert '5 in store' in ask('Stock DPB200')
            # Exercise the real two-poll Excel watcher with synthetic workbooks.
            from openpyxl import Workbook
            from excel_sync import COMPAT_SHEETS, PRICE_SHEETS, INVENTORY_SHEET
            for prefix, sheets in zip(app.EXCEL_NAMES,
                                      (COMPAT_SHEETS, PRICE_SHEETS, (INVENTORY_SHEET,))):
                book = Workbook()
                book.remove(book.active)
                for title in sheets:
                    book.create_sheet(title)
                sheet = book.worksheets[0]
                sheet.append(['header'])
                if sheets == COMPAT_SHEETS:
                    for n in range(100):
                        sheet.append([None, None, f'DemoPhone {n}', f'DPA{100+n}'])
                elif sheets == PRICE_SHEETS:
                    for n in range(20):
                        sheet.append([None, f'MS - DEMO-DPA{100+n}', f'DPA{100+n}', 1, '', 2])
                else:
                    for n in range(5):
                        sheet.cell(n + 4, 1, n + 1)
                        sheet.cell(n + 4, 3, f'DEMO-DPA{100+n}')
                        sheet.cell(n + 4, 19, 31)
                book.save(Path(folder) / (prefix + '.xlsx'))
            assert '20 units' in ask('Remove 1 DPA100')
            w.check_excel_updates()
            w.check_excel_updates()
            assert w.ledger.base['DEMODPA100'] == 31, w.status_label.text()
            assert '20 in store' in ask('Stock DPA100')
            assert w.ledger.conflicts()
            w.close()


if __name__ == '__main__':
    run()
    print('Stock workflow passed')
