"""Exercise desktop views, produce a private-data-free operator guide and check rollback."""
import os
os.environ['QT_QPA_PLATFORM'] = 'offscreen'
from tempfile import TemporaryDirectory
from pathlib import Path
from unittest.mock import patch
import shutil
import sqlite3
import uuid

from PySide6.QtCore import QRect, Qt
from PySide6.QtGui import QPdfWriter, QPainter, QColor, QFont, QPageSize
from PySide6.QtWidgets import QApplication, QMessageBox
import app
import excel_write as x


def restore_test(t):
    old = t / 'test.xlsx'
    old.write_bytes(b'original')
    tx = uuid.uuid4().hex
    folder = t / 'LCD backups' / tx
    folder.mkdir(parents=True)
    backup = folder / old.name
    shutil.copyfile(old, backup)
    old.write_bytes(b'interrupted')
    db = t / 'test.sqlite'
    con = sqlite3.connect(db)
    con.execute('CREATE TABLE lcd_commits(tx TEXT PRIMARY KEY)')
    con.close()
    marker = t / '.lcd-pending.json'
    x.save_catalogue_atomic(dict(id=tx, database=str(db.resolve()),
                            files=[[old.name, x.digest(backup), x.digest(old)]]), marker)
    x.recover(t, db)
    assert old.read_bytes() == b'original' and not marker.exists()


def guide(w):
    writer = QPdfWriter('User-Guide.pdf')
    writer.setTitle('LCD Catalogue | User guide')
    writer.setPageSize(QPageSize(QPageSize.PageSizeId.A4))
    writer.setResolution(144)
    p = QPainter(writer)
    def page(num, title, steps):
        if num > 1:
            writer.newPage()
        QApplication.processEvents()
        width = writer.width() - 100
        def label(y, size, text, color, height):
            p.setPen(QColor(color))
            p.setFont(QFont('Segoe UI', size))
            p.drawText(QRect(50, y, width, height), int(Qt.AlignmentFlag.AlignLeft) |
                       int(Qt.TextFlag.TextWordWrap), text)
        label(30, 11, f'LCD CATALOGUE     /     USER GUIDE                                      {num:02d}    /    05', '#08786c', 55)
        label(90, 24, title, '#10233c', 100)
        shot = w.grab().scaled(width, 680, Qt.AspectRatioMode.KeepAspectRatio,
                               Qt.TransformationMode.SmoothTransformation)
        p.drawPixmap((writer.width()-shot.width())//2, 200, shot)
        for i, text in enumerate(steps):
            label(925 + 131*i, 13, str(i+1) + '.  ' + text, '#162641', 126)
        label(1480, 10, 'Illustrations use sample data. Keep your workbooks and backups private.', '#08786c', 55)
    try:
        page(1, 'Start and find a product', [
            'Extract the entire ZIP into a new writable folder. Keep all files together and open LCDCatalogueDesktop.exe.',
            'Place the three original workbooks in data/excel. Wait for Excel synchronization. A Demo label means you are using sample data.',
            'Enter a phone name or product code, set the quantity and click Search. Check the exact variant before quoting.',
            'Use Menu to hide or show navigation. Assistant opens or closes the panel on the right.'])
        w.table.selectRow(0)
        w.add_to_quotation()
        assert w.quote_items
        page(2, 'Prepare a quotation', [
            'Select a result and choose Add to Quotation. Repeat for other products. Check the selling price and availability.',
            'Edit the quantity in the quotation to recalculate the total. Confirm any shortage or uncertain match with the warehouse.',
            'Use Copy Quotation and paste into your message. Creating a quotation does not deduct stock.',
            'Record the sale once through Inventory or the assistant after the sale is confirmed.'])
        w.pages.setCurrentIndex(1)
        w.items_grid.selectRow(0)
        page(3, 'Receive, sell or correct stock', [
            'Close the Excel workbooks first. Saving to the company workbooks requires Microsoft Excel installed on Windows.',
            'Select Inventory. Search for the product and select its row. Receive adds units and Sell subtracts them.',
            'Correct stock sets the final physical count. Review the new quantity before choosing Save. Cancel leaves the count unchanged.',
            'Use Add product for a new code. Enter phone name, compatible models separated by /, both destination sheets, price and opening stock.'])
        w.quick_request('Stock DPA100')
        page(4, 'Use the offline assistant', [
            'Replace DPA100 with a real code. Try “Stock DPA100” or “How many DPA100 screens do we have?”',
            'Try “Received 5 DPA100” or “Sold 2 DPA100”. Verify the product and new count before confirming.',
            'Low or empty lists local counts of three or fewer. An absent inventory row also appears as zero. Check before reordering.',
            'Use Today or This week for local activity. Different computers keep separate histories.'])
        with patch.object(QMessageBox, 'question', return_value=QMessageBox.StandardButton.Yes):
            w.quick_request('Sold 2 DPA100')
        w.pages.setCurrentIndex(2)
        assert w.events_grid.rowCount() == 1
        page(5, 'Review history and Excel updates', [
            'Use History to filter local changes by product, action or date. Changes made directly in Excel are outside this log.',
            'Keep the original workbook names, tabs and columns. After editing in Excel, save and close the files and wait for synchronization.',
            'The inventory workbook records adjustments on LCD movements. Leave the movement rows and Total formulas intact.',
            'If a save fails, check the displayed count before retrying. Keep the entire folder, including LCD backups, and contact support if it persists.'])
    finally:
        p.end()


if __name__ == '__main__':
    qt = QApplication([])
    with TemporaryDirectory() as tmp:
        t = Path(tmp)
        restore_test(t)
        path = t / 'demo.json'
        shutil.copyfile('examples/demo_catalogue.json', path)
        with patch.object(app, 'DEFAULT', path), patch.object(app, 'EXCEL_DIR', t):
            w = app.LCDApp()
            w.resize(1450, 900)
            w.show()
            w.search_input.setText('DemoPhone A1')
            w.search()
            assert w.items_grid.rowCount() == 3
            guide(w)
            w.close()
