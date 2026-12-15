from contextlib import closing
import sqlite3
import re
from PySide6.QtCore import Qt
from PySide6.QtWidgets import (QWidget, QVBoxLayout, QHBoxLayout, QPushButton,
    QLabel, QLineEdit, QComboBox, QTableWidget, QTableWidgetItem, QHeaderView,
    QStackedWidget, QAbstractItemView, QDialog, QFormLayout, QSpinBox,
    QDoubleSpinBox, QDialogButtonBox, QMessageBox)
from stock_ledger import totals, sku
from excel_sync import COMPAT_SHEETS, PRICE_SHEETS


def button(layout, title, slot):
    b = QPushButton(title)
    b.clicked.connect(slot)
    layout.addWidget(b)
    return b


def grid(layout, headers):
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
    t.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
    t.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
    t.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
    t.verticalHeader().hide()
    t.setAlternatingRowColors(True)
    layout.addWidget(t, 1)
    return t


def fill(t, rows):
    t.setCurrentCell(-1, -1)
    t.setRowCount(len(rows))
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            cell = QTableWidgetItem(str(value))
            cell.setToolTip(str(value))
            t.setItem(i, j, cell)


class InventoryUI:
    def navigation(self, bar, body, main, side):
        self.pages = QStackedWidget()
        self.pages.addWidget(main)
        self.nav = QWidget()
        nav = QVBoxLayout(self.nav)
        nav.setContentsMargins(0, 6, 0, 0)
        body.insertWidget(0, self.nav)
        body.insertWidget(1, self.pages, 1)
        button(bar, 'Menu', lambda: self.nav.setVisible(self.nav.isHidden()))
        button(bar, 'Assistant', lambda: side.setVisible(side.isHidden()))
        for i, text in enumerate(['Catalogue', 'Inventory', 'History']):
            button(nav, text, lambda checked=False, page=i: self.pages.setCurrentIndex(page))
        nav.addStretch()
        self.banner_note = QLabel('')
        nav.addWidget(self.banner_note)
        inv = QWidget()
        self.pages.addWidget(inv)
        lay = QVBoxLayout(inv)
        top = QHBoxLayout()
        lay.addLayout(top)
        top.addWidget(QLabel('<h2>Inventory</h2>'), 1)
        button(top, '+ Add product', self.create_product)
        self.metrics = QLabel('Open a catalogue to begin.')
        lay.addWidget(self.metrics)
        self.find_item = QLineEdit()
        self.find_item.setPlaceholderText('Search LCD code, category or compatible phone')
        lay.addWidget(self.find_item)
        self.items_grid = grid(lay, ['Product', 'Sheet', 'Price', 'Stock', 'Status'])
        actions = QHBoxLayout()
        lay.addLayout(actions)
        for name in ['Receive', 'Sell', 'Correct stock']:
            button(actions, name, lambda checked=False, a=name: self.change_count(a))
        self.find_item.textChanged.connect(self.refresh_items)
        hist = QWidget()
        self.pages.addWidget(hist)
        h = QVBoxLayout(hist)
        h.addWidget(QLabel('<h2>Stock history</h2>'))
        self.history_query = QLineEdit()
        self.history_query.setPlaceholderText('Filter by product, action or date (YYYY-MM-DD)')
        h.addWidget(self.history_query)
        self.events_grid = grid(h, ['Product', 'Local time', 'Action', 'Before', 'After'])
        self.history_query.textChanged.connect(self.refresh_history)
        self.pages.currentChanged.connect(self.refresh_history)

    def refresh_history(self, *_):
        if self.pages.currentIndex() != 2:
            return
        rows = []
        if self.catalogue and self.ledger.version:
            with closing(sqlite3.connect(self.ledger.path)) as db:
                rows = db.execute("""SELECT label, datetime(stamp,'localtime'), action,
                    before_qty, after_qty FROM events ORDER BY id DESC""").fetchall()
        needle = self.history_query.text().casefold()
        fill(self.events_grid, [r for r in rows if needle in ' '.join(map(str,r)).casefold()])

    def refresh_items(self, *_):
        if self.catalogue is None:
            return
        counts = totals(self.catalogue['inventory'])
        query = self.find_item.text().strip().casefold()
        rows = []
        low = empty = 0
        for p in self.catalogue['prices']:
            code = p['Model']
            qty = counts.get(sku(code), 0)
            low += int(0 < qty <= 3)
            empty += int(qty == 0)
            if query not in f"{code} {p['_source_sheet']} {p.get('Compatible models','')}".casefold():
                continue
            price = p.get('_main_selling_price')
            rows.append([code, p['_source_sheet'], f'{price:.2f}' if price else 'Check',
                         f'{qty:g}', 'Empty' if not qty else 'Low' if qty <= 3 else 'Available'])
        mode = 'Demo · local stock only' if self.catalogue.get('demo_data') else 'Excel · close workbooks before saving'
        self.metrics.setText(f"{len(self.catalogue['prices'])} products    •    {low} low    •    {empty} empty    |    {mode}")
        self.banner_note.setText(f'{low+empty} low or empty')
        fill(self.items_grid, rows)
        self.refresh_history()

    def change_count(self, action):
        t = self.items_grid
        if t.currentRow() < 0:
            QMessageBox.information(self, action, 'Select a product first.')
            return
        label = t.item(t.currentRow(), 0).text()
        ledger = self.ledger
        before = totals(self.catalogue['inventory']).get(sku(label), 0)
        dlg = QDialog(self)
        dlg.setWindowTitle(action)
        form = QFormLayout(dlg)
        title = QLabel()
        title.setTextFormat(Qt.TextFormat.PlainText)
        title.setText(label)
        form.addRow(title)
        form.addRow('Current stock', QLabel(f'{before:g}'))
        qty = QSpinBox()
        qty.setRange(0 if action == 'Correct stock' else 1, 100000)
        qty.setValue(int(before) if action == 'Correct stock' else 1)
        form.addRow('Physical count' if action == 'Correct stock' else 'Quantity', qty)
        preview = QLabel()
        form.addRow('New stock', preview)
        def result():
            return qty.value() if action == 'Correct stock' else before + qty.value() * (1 if action == 'Receive' else -1)
        def update():
            preview.setText(f'{result():g}')
            buttons.button(QDialogButtonBox.StandardButton.Save).setEnabled(0 <= result() <= 100000 and result() != before)
        buttons = self.save_buttons(form, dlg)
        qty.valueChanged.connect(update)
        update()
        if dlg.exec():
            self.commit_stock(ledger, label, action, result())

    @staticmethod
    def save_buttons(form, dlg):
        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(dlg.accept)
        buttons.rejected.connect(dlg.reject)
        form.addRow(buttons)
        return buttons

    def create_product(self):
        if not self.catalogue or self.catalogue.get('demo_data'):
            QMessageBox.information(self, 'New product', 'Connect the three Excel workbooks first.')
            return
        ledger = self.ledger
        dlg = QDialog(self)
        dlg.setWindowTitle('Add product to Excel')
        form = QFormLayout(dlg)
        code, name, models = QLineEdit(), QLineEdit(), QLineEdit()
        category, compat = QComboBox(), QComboBox()
        category.addItems([s for s in PRICE_SHEETS if s != 'SM WF'])
        compat.addItems(COMPAT_SHEETS)
        category.setCurrentIndex(-1)
        compat.setCurrentIndex(-1)
        price, opening = QDoubleSpinBox(), QSpinBox()
        price.setRange(0, 9999999)
        opening.setRange(0, 100000)
        models.setPlaceholderText('Separate model codes with /')
        for key, field in [('LCD code', code), ('Phone name', name), ('Compatible models', models),
                           ('Price sheet', category), ('Compatibility sheet', compat),
                           ('Selling price', price), ('Opening stock', opening)]:
            form.addRow(key, field)
        self.save_buttons(form, dlg)
        while dlg.exec():
            label = code.text().strip().upper()
            fields = [name.text().strip(), models.text().strip()]
            if (not re.fullmatch('[A-Z0-9][A-Z0-9 /_.+-]{1,79}', label)
                    or any(not f or f[0] in '=+-@' for f in fields)
                    or not price.value() or not category.currentText() or not compat.currentText()):
                QMessageBox.warning(self, 'Check details', 'Enter a unique LCD code, name, models, both sheets and a positive price.')
                continue
            new = dict(name=fields[0], models=fields[1], category=category.currentText(),
                       compat=compat.currentText(), price=price.value())
            self.commit_stock(ledger, label, 'Register', opening.value(), new)
            return
