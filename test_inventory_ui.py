"""Exercise desktop views, produce a private-data-free operator guide and check rollback."""
import os
os.environ['QT_QPA_PLATFORM'] = 'windows' if os.name == 'nt' else 'offscreen'
os.environ['QT_SCALE_FACTOR'] = '1'
from tempfile import TemporaryDirectory
from pathlib import Path
from unittest.mock import patch
import shutil
import sqlite3
import uuid

from PySide6.QtGui import QFont, QRawFont
import reportlab
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas
import pypdfium2 as pdfium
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
    fonts = Path(reportlab.__file__).parent / 'fonts'
    for face, filename in [('Guide', 'Vera.ttf'), ('Heading', 'VeraBd.ttf')]:
        pdfmetrics.registerFont(TTFont(face, str(fonts / filename)))
    output = Path('guide-previews')
    output.mkdir(exist_ok=True)
    pdf = Canvas('User-Guide.pdf', pagesize=A4)
    pdf.setTitle('LCD Catalogue | User guide')
    width, height = A4
    expected = []

    def page(num, title, steps):
        QApplication.processEvents()
        raw = QRawFont.fromFont(w.font())
        if not raw.isValid() or not all(raw.glyphIndexesForString('Inventory ABCxyz 123')):
            raise RuntimeError('Missing desktop font glyphs. Cannot capture the guide.')
        shot = w.grab()
        image = output / f'screen-{num}.png'
        if shot.isNull() or not shot.save(str(image)):
            raise RuntimeError('Desktop capture failed')
        pdf.setFillColorRGB(.06, .14, .24)
        pdf.rect(0, height-106, width, 106, fill=1, stroke=0)
        pdf.setFillColorRGB(.56, .92, .84)
        pdf.setFont('Heading', 10)
        pdf.drawString(30, height-36, 'LCD CATALOGUE    /    USER GUIDE')
        pdf.drawRightString(width-30, height-36, f'{num:02d}   /   05')
        pdf.setFillColorRGB(1, 1, 1)
        pdf.setFont('Heading', 22)
        pdf.drawString(30, height-78, title)
        pdf.drawImage(str(image), 24, 377, width-48, 344, preserveAspectRatio=True)
        for i, step in enumerate(steps):
            y = 345 - i*74
            pdf.setFillColorRGB(.03, .43, .4)
            pdf.circle(43, y+3, 12, fill=1, stroke=0)
            pdf.setFillColorRGB(1, 1, 1)
            pdf.setFont('Heading', 11)
            pdf.drawCentredString(43, y-1, str(i+1))
            pdf.setFillColorRGB(.08, .15, .24)
            pdf.setFont('Guide', 12)
            lines = simpleSplit(step, 'Guide', 12, width-100)
            if len(lines) > 4:
                raise ValueError('Instructions overflow on page ' + str(num))
            for line in lines:
                pdf.drawString(68, y, line)
                y -= 16
        pdf.setFont('Guide', 9)
        pdf.drawString(30, 28, 'Screenshots use sample data. Keep company workbooks and backups private.')
        expected.append((title, steps))
        pdf.showPage()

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
        pdf.save()
    document = pdfium.PdfDocument('User-Guide.pdf')
    try:
        assert len(document) == len(expected) == 5
        for i, (title, steps) in enumerate(expected):
            sheet = document[i]
            textpage = sheet.get_textpage()
            text = ' '.join(textpage.get_text_range().split())
            if title not in text or any(step[:18] not in text for step in steps):
                raise RuntimeError(f'Unreadable PDF text on page {i+1}')
            bitmap = sheet.render(scale=2)
            rendered = bitmap.to_pil().convert('RGB')
            rendered.save(output / f'page-{i+1}.png')
            for region in [(60,260,1120,920), (135,960,1120,1490)]:
                gray = rendered.crop(region).convert('L')
                if sum(gray.histogram()[:150]) < 1000:
                    raise RuntimeError(f'Missing screenshot or instructions on page {i+1}')
            bitmap.close()
            textpage.close()
            sheet.close()
    finally:
        document.close()


if __name__ == '__main__':
    qt = QApplication([])
    qt.setFont(QFont('Segoe UI' if os.name == 'nt' else 'DejaVu Sans', 10))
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
