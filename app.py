"""LCD Catalogue Desktop — offline Windows/macOS search interface."""
import json
import re
import sqlite3
from assistant_offline import interpret, summary
from stock_ledger import Ledger, sku, totals
import sys
from decimal import Decimal
from pathlib import Path
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QSpinBox, QTableWidget,
    QTableWidgetItem, QFileDialog, QMessageBox, QHeaderView,
    QPlainTextEdit, QSplitter, QScrollArea,
)
from lookup_engine import lookup, norm, number, product_code
from excel_sync import build_catalogue, save_catalogue_atomic

# In a packaged Windows build, the catalogue stays next to the executable,
# rather than being frozen inside the binary. Updates require no rebuild.
BASE = Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False) else Path(__file__).resolve().parent
DEFAULT = BASE / 'data' / 'lcd_catalogue.json'
EXCEL_DIR = BASE / 'data' / 'excel'
EXCEL_NAMES = ('COMPATIBLITY LIST', 'PRICE OF LCDS', 'AVAILABLE MODELS HERE WITH ME')


from inventory_ui import InventoryUI
import excel_write


class LCDApp(InventoryUI, QMainWindow):
    def __init__(self):
        super().__init__()
        self.catalogue = None
        self.context = None
        self.previous_low = None
        self.quote_items = []
        self.catalogue_path = None
        self.excel_dir = EXCEL_DIR
        self.excel_signature = None
        self.pending_signature = None
        self.setWindowTitle('LCD Catalogue Desktop')
        self.resize(1300, 900)
        self.page_scroll = QScrollArea()
        self.page_scroll.setWidgetResizable(True)
        self.page_scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        self.setCentralWidget(self.page_scroll)

        root = QWidget()
        self.page_scroll.setWidget(root)
        shell = QVBoxLayout(root)
        shell.setContentsMargins(0, 0, 0, 0)
        banner = QWidget()
        banner.setObjectName('banner')
        bar = QHBoxLayout(banner)
        bar.setContentsMargins(22, 9, 22, 9)
        heading = QLabel('LCD Catalogue')
        heading.setObjectName('heading')
        bar.addWidget(heading, 1)
        self.mode = QLabel('Offline')
        bar.addWidget(self.mode)
        shell.addWidget(banner)
        body = QHBoxLayout()
        body.setContentsMargins(16, 2, 16, 6)
        body.setSpacing(16)
        shell.addLayout(body, 1)
        main = QWidget()
        main.setObjectName('card')
        layout = QVBoxLayout(main)
        layout.setContentsMargins(16, 14, 16, 14)
        layout.setSpacing(8)

        layout.addWidget(QLabel('<h2>Product search</h2>'))
        side = QWidget()
        side.setObjectName('card')
        side.setFixedWidth(290)
        self.workbook_hashes = None
        self.navigation(bar, body, main, side)
        body.addWidget(side)
        tools = QVBoxLayout(side)
        tools.setContentsMargins(16, 14, 16, 14)
        tools.setSpacing(6)
        tools.addWidget(QLabel('<h2>Inventory assistant</h2>'))
        side.setStyleSheet('QPushButton {padding:6px 8px;}')
        self.low = QPushButton('Low stock')
        self.low.clicked.connect(self.show_low)
        tools.addWidget(self.low)
        self.notice = QLabel()
        self.notice.setWordWrap(True)
        self.notice.setTextFormat(Qt.TextFormat.PlainText)
        self.notice.setStyleSheet('background:#fff1d6;color:#774308;padding:6px;')
        self.notice.hide()
        tools.addWidget(self.notice)
        self.answer = QPlainTextEdit()
        self.answer.setMinimumHeight(105)
        self.answer.setReadOnly(True)
        self.answer.setPlaceholderText('Load a catalogue to check inventory.')
        tools.addWidget(self.answer, 1)
        self.command = QLineEdit()
        self.command.setPlaceholderText('Try “We received 5 DPA100”')
        self.command.returnPressed.connect(self.ask)
        tools.addWidget(self.command)
        send = QPushButton('Send')
        send.clicked.connect(self.ask)
        tools.addWidget(send)
        quick = QHBoxLayout()
        for label, request in [('Today', 'summary'), ('This week', 'summary this week')]:
            button = QPushButton(label)
            button.clicked.connect(lambda checked=False, q=request: self.quick_request(q))
            quick.addWidget(button)
        tools.addLayout(quick)
        history = QPushButton('Stock history · latest 100')
        history.clicked.connect(self.history)
        tools.addWidget(history)
        self.resolve = QPushButton()
        self.resolve.clicked.connect(self.reconcile)
        self.resolve.hide()
        tools.addWidget(self.resolve)
        tools.addSpacing(2)
        tools.addWidget(QLabel('<b>Catalogue</b>'))
        self.catalogue_label = QLabel('No catalogue loaded')
        self.catalogue_label.setWordWrap(True)
        tools.addWidget(self.catalogue_label)
        load = QPushButton('Open JSON catalogue')
        load.clicked.connect(self.choose_catalogue)
        tools.addWidget(load)

        search_bar = QHBoxLayout()
        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText('Phone name or LCD code — e.g. Realme 10 5G')
        self.search_input.returnPressed.connect(self.search)
        search_bar.addWidget(self.search_input, 1)
        search_bar.addWidget(QLabel('Quantity:'))
        self.qty_input = QSpinBox()
        self.qty_input.setRange(1, 100000)
        self.qty_input.setValue(1)
        self.qty_input.setFixedWidth(100)
        search_bar.addWidget(self.qty_input)
        go = QPushButton('Search')
        go.clicked.connect(self.search)
        search_bar.addWidget(go)
        refresh = QPushButton('Refresh Catalogue')
        refresh.clicked.connect(self.refresh_and_reset)
        tools.addWidget(refresh)
        excel_button = QPushButton('Excel Folder')
        excel_button.clicked.connect(self.choose_excel_folder)
        tools.addWidget(excel_button)
        layout.addLayout(search_bar)

        self.status_label = QLabel('Enter a phone name or LCD product code to search.')
        self.status_label.setObjectName('status')
        self.status_label.setWordWrap(True)
        layout.addWidget(self.status_label)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([
            'LCD Product', 'Sheet', 'Selling Price', 'Store Stock',
            'Availability', 'Review / Action', 'Match Reason'
        ])
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(6, QHeaderView.ResizeMode.Stretch)
        for col in (1, 2, 3, 4):
            header.setSectionResizeMode(col, QHeaderView.ResizeMode.ResizeToContents)
        # Search results are placed into a resizable splitter below.

        quote_panel = QWidget()
        quote_layout = QVBoxLayout(quote_panel)
        quote_layout.setContentsMargins(0, 4, 0, 0)
        quote_layout.setSpacing(8)

        add_button = QPushButton('Add to Quotation')
        add_button.clicked.connect(self.add_to_quotation)
        add_button.setMaximumWidth(190)
        self.review = QPlainTextEdit()
        self.review.setReadOnly(True)
        self.review.setFixedHeight(68)
        quote_layout.addWidget(self.review)
        actions = QHBoxLayout()
        actions.addWidget(QLabel('<h2>Quotation</h2>'), 1)
        actions.addWidget(add_button)
        quote_layout.addLayout(actions)

        self.quote_table = QTableWidget(0, 5)
        self.quote_table.setHorizontalHeaderLabels([
            'LCD Product', 'Quantity', 'Unit Price',
            'Subtotal', 'Availability / Note'
        ])
        self.quote_table.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers)
        self.quote_table.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows)
        self.quote_table.setAlternatingRowColors(True)
        self.quote_table.verticalHeader().setVisible(False)
        qh = self.quote_table.horizontalHeader()
        qh.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        qh.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        for c in (1, 2, 3):
            qh.setSectionResizeMode(
                c, QHeaderView.ResizeMode.ResizeToContents)
        quote_layout.addWidget(self.quote_table, 1)

        quote_actions = QHBoxLayout()
        self.total_label = QLabel('Total: 0.00')
        quote_layout.addWidget(self.total_label)
        self.total_label.setAlignment(
            Qt.AlignmentFlag.AlignRight)
        self.total_label.setStyleSheet(
            'font-size: 18px; font-weight: bold; padding: 8px;'
        )


        remove_button = QPushButton('Remove Selected')
        remove_button.clicked.connect(self.remove_quote_item)
        quote_actions.addWidget(remove_button)

        copy_button = QPushButton('Copy Quotation')
        copy_button.clicked.connect(self.copy_quotation)
        quote_actions.addWidget(copy_button)

        clear_button = QPushButton('Clear Quotation')
        clear_button.clicked.connect(self.clear_quotation)
        quote_actions.addWidget(clear_button)

        quote_actions.insertStretch(0)
        quote_layout.addLayout(quote_actions)

        self.results_splitter = QSplitter(Qt.Orientation.Vertical)
        self.results_splitter.addWidget(self.table)
        self.results_splitter.addWidget(quote_panel)
        self.results_splitter.setChildrenCollapsible(False)
        self.table.setMinimumHeight(124)
        self.quote_table.setMinimumHeight(104)
        self.table.horizontalHeader().setMinimumSectionSize(95)
        self.results_splitter.setSizes([215, 355])
        layout.addWidget(self.results_splitter, 1)

        for table in (self.table, self.quote_table):
            table.verticalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
            table.verticalHeader().setMinimumSectionSize(40)
            table.setShowGrid(False)
        for button in (go, copy_button, send, add_button):
            button.setObjectName('primary')
        self.setStyleSheet('''
          QWidget {color:#162641; font-size:13px; background:#f3f6fa;}
          QWidget#card {background:white; border-radius:12px;}
          QLabel, QSplitter, QSplitter > QWidget {background:transparent;}
          QWidget#banner, QWidget#banner QLabel {background:#10233c; color:#91e6d3;}
          QWidget#banner QLabel#heading {font-size:21px; font-weight:bold; color:white;}
          QLabel#status {padding:7px; background:#eaf5f3; border-radius:6px;}
          QLineEdit, QSpinBox, QPlainTextEdit, QTableWidget {
              background:white; padding:6px; border:1px solid #d6e0eb; border-radius:6px;
              selection-background-color:#c4eee6; selection-color:#10233c;}
          QLineEdit:focus, QSpinBox:focus {border-color:#08786c;}
          QPushButton {background:#edf3f8; padding:9px 12px; border-radius:6px; font-weight:bold;}
          QPushButton:hover {background:#d7e6ef;}
          QPushButton#primary {background:#08786c; color:white;}
          QPushButton#primary:hover {background:#075d56;}
          QPushButton:focus {border:1px solid #47bca8;}
          QTableWidget {alternate-background-color:#f7fafc; padding:0;}
          QHeaderView::section {background:#edf3f8; padding:6px; border:none; font-weight:bold;}
        ''')
        if DEFAULT.is_file():
            self.load_catalogue(DEFAULT)
        self.excel_timer = QTimer(self)
        self.excel_timer.setInterval(3000)
        self.excel_timer.timeout.connect(self.check_excel_updates)
        self.excel_timer.start()
        self.check_excel_updates()

    def quick_request(self, request):
        self.command.setText(request)
        self.ask()

    def history(self):
        self.context = None
        if self.catalogue is not None:
            try:
                self.answer.setPlainText(self.ledger.history())
            except sqlite3.Error as exc:
                self.answer.setPlainText(str(exc))

    def reconcile(self):
        ledger = self.ledger
        for name, local, imported in ledger.conflicts():
            choice = QMessageBox.question(
                self, 'Review imported stock',
                f'{name}\nLocal: {local:g}   Imported: {imported:g}\n\n'
                'Yes — use imported count and follow future imports.\n'
                'No — keep local count.\nCancel — review later.',
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No |
                QMessageBox.StandardButton.Cancel, QMessageBox.StandardButton.Cancel)
            if choice == QMessageBox.StandardButton.Cancel:
                return
            use_import = choice == QMessageBox.StandardButton.Yes
            if not self.commit_stock(ledger, name, 'Import' if use_import else 'Keep',
                                     imported if use_import else local):
                return

    def commit_stock(self, ledger, name, action, after, new=None):
        if ledger is not self.ledger or self.signature() != self.loaded_signature:
            QMessageBox.warning(self, 'Refresh required', 'Catalogue changed. Refresh and retry.')
            return False
        if not ledger.source.get('demo_data') and action not in ('Import','Keep'):
            saved = False
            try:
                files = self.excel_files()
                if self.catalogue_path != DEFAULT or not self.workbook_hashes or not self.excel_timer.isActive():
                    raise ValueError('Wait for Excel sync or select Excel Folder first.')
                operation = {'Add':'Receive','Remove':'Sell'}.get(action, action)
                updated = excel_write.write(files, self.workbook_hashes, ledger, name, operation, after, new)
                saved = True
                self.excel_signature = None
                self.workbook_hashes = None
                save_catalogue_atomic(updated, DEFAULT)
                if not self.load_catalogue(DEFAULT):
                    raise ValueError('Reload required.')
                self.context = name
                self.answer.setPlainText(f'{name} · Saved in Excel · {after:g} units')
                self.status_label.setText(f'Saved in Excel · {name} · {after:g} units')
                if self.search_input.text().strip():
                    self.search()
                return True
            except Exception as exc:
                QMessageBox.warning(self, 'Excel update', ('Saved. Refresh before continuing. ' if saved else 'Check stock before retrying. ') + str(exc))
                return False
        try:
            if ledger is not self.ledger or self.signature() != self.loaded_signature:
                raise ValueError('Catalogue changed. Refresh and retry.')
            ledger.save(name, action, after)
        except (ValueError, OSError, sqlite3.Error) as exc:
            self.answer.setPlainText(f'Change not saved. {exc}')
            return False
        self.apply_stock()
        self.context = name
        if self.search_input.text().strip():
            self.search()
        self.command.clear()
        self.answer.setPlainText(f'{name}\nSaved · {after:g} units in store.')
        return True

    def signature(self):
        info = self.catalogue_path.stat()
        return info.st_mtime_ns, info.st_size, info.st_ino

    def apply_stock(self):
        self.catalogue = self.ledger.effective()
        conflicts = self.ledger.conflicts()
        self.resolve.setVisible(bool(conflicts))
        self.resolve.setText(f'Review imported counts ({len(conflicts)})')
        self.table.setRowCount(0)
        self.review.clear()
        counts = totals(self.catalogue['inventory'])
        for i, item in enumerate(self.quote_items):
            item['stock'] = counts.get(sku(item['product']), 0)
            self.update_quote_quantity(i, item['quantity'])
        low = self.show_low()
        if self.previous_low is not None:
            new = [n for n in low if n not in self.previous_low]
            empty = [n for n in low if low[n] == 0 and self.previous_low.get(n, 0) > 0]
            if new or empty:
                names = new + empty
                self.notice.setText(f'{len(names)} newly low or empty · {names[0]} ({low[names[0]]:g})')
                self.notice.show()
        self.previous_low = low
        self.refresh_items()

    def adjust(self, query):
        match = re.fullmatch(r'(add|remove)\s+([0-9]{1,6})\s+(.+)', query, re.I)
        if not match or not int(match[2]):
            self.answer.setPlainText('Use Add or Remove, a positive whole number and a model.')
            return
        action, amount, model = match.groups()
        ledger = self.ledger
        exact = {r['Model'] for r in self.catalogue['prices']
                 if r.get('Model') and sku(r['Model']) == sku(model)}
        if not exact:
            result = lookup(self.catalogue, model, 1)
            if not result.get('partial_search'):
                exact = {p['product'] for p in result['products']}
        if len(exact) != 1:
            self.answer.setPlainText('Enter one exact LCD product code. No change made.')
            return
        name = exact.pop()
        key = sku(name)
        if not key or len({r.get('Model') for r in self.catalogue['prices']
                           if sku(r.get('Model')) == key}) != 1:
            self.answer.setPlainText('Shared inventory code. Verify the source catalogue.')
            return
        if any(sku(label) == key for label, _, _ in ledger.conflicts()):
            self.answer.setPlainText('Review the imported count before adjusting this product.')
            return
        before = totals(self.catalogue['inventory']).get(key, 0)
        after = before + int(amount) * (1 if action.lower() == 'add' else -1)
        if not 0 <= after <= 100000 or int(after) != after:
            self.answer.setPlainText('Stock must stay between 0 and 100,000 whole units.')
            return
        if QMessageBox.question(
                self, 'Confirm stock adjustment',
                f'{name}\n{action.title()} {amount} units\n{before:g} → {after:g} in store\n\n'
                'Confirm stock update?',
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No) == QMessageBox.StandardButton.Yes:
            self.commit_stock(ledger, name, action.title(), after)
        else:
            self.answer.setPlainText('Cancelled. Stock unchanged.')

    def show_low(self):
        self.context = None
        self.notice.hide()
        if self.catalogue is None:
            return
        counts = {}
        for row in self.catalogue['inventory']:
            key = norm(row.get('col_3'))
            if key:
                counts[key] = counts.get(key, 0) + max(0, number(row.get('col_19')) or 0)
        low = {}
        for row in self.catalogue['prices']:
            name = str(row.get('Model') or '').strip()
            key = norm(product_code(name))
            if key and counts.get(key, 0) <= 3:
                low[name] = counts.get(key, 0)
        self.low.setText(f'Low or empty  ·  {len(low)}')
        lines = ['Local stock · 3 units or fewer', 'Missing inventory counts as zero.', '']
        lines.append('Review empty items first. Verify missing counts.')
        lines.extend(f'{name}  ·  {qty:g}' for name, qty in sorted(low.items(), key=lambda pair: pair[1]))
        self.answer.setPlainText(chr(10).join(lines) if low else 'No low-stock products.')
        return low

    def ask(self):
        if self.catalogue is None:
            self.answer.setPlainText('Open a catalogue first.')
            return
        context, self.context = self.context, None
        try:
            intent, query = interpret(self.command.text(), context)
            if intent == 'low':
                self.show_low()
                return
            if intent == 'history':
                self.history()
                return
            if intent == 'summary':
                self.answer.setPlainText(summary(self.ledger, query))
                return
            if intent == 'adjust':
                self.adjust(query)
                return
            result = lookup(self.catalogue, product_code(query) if query == context else query, 1)
        except (ValueError, sqlite3.Error) as exc:
            self.answer.setPlainText(str(exc))
            return
        products = result['products']
        lines = []
        if result.get('partial_search') or len(products) > 1:
            lines.append('Candidate matches. Verify the exact variant.')
        elif len(products) == 1:
            self.context = products[0]['product']
        for item in products:
            lines.append(f"{item['product']}  ·  {item['store_quantity']:g} in store")
        if self.context:
            lines.append("Try “Sold 2 of these” or “Received 5 of these”.")
        self.answer.setPlainText(chr(10).join(lines) if products else 'No matching product.')

    def refresh_and_reset(self):
        if self.excel_timer.isActive():
            self.check_excel_updates()
        self.reload_catalogue()
        self.search_input.clear()
        self.qty_input.setValue(1)
        self.table.setRowCount(0)
        self.review.clear()
        self.search_input.setFocus()

    def load_catalogue(self, path):
        try:
            info = path.stat()
            with path.open(encoding='utf-8') as fh:
                catalogue = json.load(fh)
            for key in ('compatibility', 'prices', 'inventory'):
                if not isinstance(catalogue.get(key), list):
                    raise ValueError(f'Invalid catalogue: missing {key} array')
            ledger = Ledger(path, catalogue)
            if self.catalogue_path != path and self.quote_items:
                if QMessageBox.question(
                        self, 'Switch catalogue', 'Clear the current quotation and switch catalogues?',
                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                        QMessageBox.StandardButton.No) != QMessageBox.StandardButton.Yes:
                    return False
                self.quote_items.clear()
                self.update_quotation()
            if self.catalogue_path != path:
                self.previous_low = None
            self.ledger = ledger
            self.loaded_signature = info.st_mtime_ns, info.st_size, info.st_ino
            self.catalogue_path = path
            self.mode.setText('Offline  /  Demo' if catalogue.get('demo_data') else 'Offline  /  Local catalogue')
            self.command.clear()
            self.apply_stock()
            self.catalogue_label.setText(
                f'Catalogue: {len(catalogue["compatibility"])} compatibility records  |  '
                f'{len(catalogue["prices"])} products  |  '
                f'{len(catalogue["inventory"])} inventory entries  |  '
                f'Updated: {catalogue.get("generated_at", "unknown")}')
            self.table.setRowCount(0)
            self.review.clear()
            self.status_label.setText('Catalogue loaded. Ready to search.')
            return True
        except (OSError, ValueError, sqlite3.Error) as exc:
            QMessageBox.critical(self, 'Catalogue error', str(exc))

    def choose_catalogue(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, 'Select LCD catalogue', str(BASE), 'JSON files (*.json)')
        if filename:
            self.workbook_hashes = None
            self.excel_signature = None
            self.load_catalogue(Path(filename))
            if self.catalogue_path == Path(filename):
                self.excel_timer.stop() if Path(filename) != DEFAULT else self.excel_timer.start()

    def reload_catalogue(self):
        if not self.catalogue_path:
            QMessageBox.information(self, 'No catalogue', 'Load a JSON catalogue first.')
            return
        self.load_catalogue(self.catalogue_path)

    def choose_excel_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self, 'Choose folder containing the three LCD Excel files', str(self.excel_dir.parent))
        if folder:
            self.excel_timer.start()
            self.workbook_hashes = None
            self.excel_dir = Path(folder)
            self.excel_signature = None
            self.pending_signature = None
            self.status_label.setText(f'Watching Excel folder: {self.excel_dir}')
            self.check_excel_updates()

    def excel_files(self):
        if not self.excel_dir.is_dir():
            return None
        files = []
        for prefix in EXCEL_NAMES:
            matches = [p for p in self.excel_dir.iterdir()
                       if p.is_file() and p.suffix.lower() in ('.xlsx', '.xlsm')
                       and p.name.upper().startswith(prefix)
                       and not p.name.startswith('~$')]
            if len(matches) != 1:
                if len(matches) > 1:
                    raise ValueError(f'Multiple Excel files for {prefix}; keep only one per type')
                return None
            files.append(matches[0])
        return files

    def check_excel_updates(self):
        try:
            if (self.excel_dir / '.lcd-pending.json').exists():
                with excel_write.guard(self.excel_dir):
                    excel_write.recover(self.excel_dir, DEFAULT.with_suffix('.json.stock.sqlite3'))
                self.excel_signature = None
            files = self.excel_files()
            if not files:
                self.workbook_hashes = None
                self.excel_signature = None
                return
            signature = tuple((str(p), p.stat().st_size, p.stat().st_mtime_ns)
                              for p in files)
            if signature == self.excel_signature:
                return
            if signature != self.pending_signature:
                self.pending_signature = signature
                return  # Wait for another poll, avoiding partially written files.
            hashes = excel_write.fingerprint(files)
            catalogue = build_catalogue(*files)
            if hashes != excel_write.fingerprint(files):
                raise ValueError('Excel changed during import. Retrying.')
            # Leave previous JSON and in-memory catalogue intact if conversion fails.
            save_catalogue_atomic(catalogue, DEFAULT)
            if not self.load_catalogue(DEFAULT):
                self.excel_timer.stop()
                self.status_label.setText("Excel sync paused. Select Excel Folder to resume.")
                return
            self.workbook_hashes = hashes
            self.excel_signature = signature
            self.pending_signature = None
            self.status_label.setText('Excel changes synchronized. Search uses updated data.')
        except (OSError, ValueError, PermissionError) as exc:
            self.pending_signature = None
            self.status_label.setText(f'Excel refresh failed; previous catalogue retained: {exc}')
        except Exception as exc:
            self.pending_signature = None
            self.status_label.setText(f'Excel refresh failed; previous catalogue retained: {exc}')

    def search(self):
        if self.catalogue is None:
            QMessageBox.warning(self, 'Missing catalogue', 'Load a catalogue first.')
            return
        try:
            result = lookup(self.catalogue, self.search_input.text(), self.qty_input.value())
        except ValueError as exc:
            self.status_label.setText(str(exc))
            return
        products = result['products']
        self.table.setRowCount(len(products))
        for r, item in enumerate(products):
            price = item['main_selling_price']
            qty = item['store_quantity']
            reasons = item['review_reasons']
            price_text = 'Confirm price' if price is None else f'{price:.2f}'
            stock_text = str(int(qty)) if float(qty).is_integer() else str(qty)
            availability = 'In store' if qty > 0 else 'Big warehouse - available to order'
            if len(products) > 1:
                review = 'Confirm correct LCD variant'
            elif reasons:
                review = ', '.join(s.replace('_', ' ').capitalize() for s in reasons)
            else:
                review = 'No review required'
            values = [item['product'], item['source_sheet'], price_text,
                      stock_text, availability, review,
                      item.get('match_reason', 'Not specified')]
            for c, value in enumerate(values):
                cell = QTableWidgetItem(str(value))
                cell.setTextAlignment(Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft)
                self.table.setItem(r, c, cell)

            self.table.item(r, 0).setData(
                Qt.ItemDataRole.UserRole,
                {
                    'product': item,
                    'requested_model': result['requested_model'],
                    'quantity': self.qty_input.value(),
                    'ambiguous': len(products) > 1,
                    'partial': result.get('partial_search', False),
                }
            )

        label = result['status'].replace('_', ' ')
        self.status_label.setText(
            f'{label}  |  {len(products)} product(s)  |  '
            f'Automatic handling: {"YES" if result["automatic_quote_allowed"] else "NO"}')
        notes = [f'{result["requested_model"]} — {self.qty_input.value()} pcs']
        if result.get('partial_search'):
            notes.append('Partial search: these are candidate LCDs, not confirmed compatible products. Verify the exact phone model.')
        if not products:
            notes.append('No matching LCD in the loaded price catalogue. Manual verification required.')
        if len(products) > 1:
            notes.append('Multiple LCD alternatives: confirm the exact phone/display variant before ordering.')
        if any(not p['price_confirmed'] for p in products):
            notes.append('One or more products have no confirmed selling price. Do not use purchase price.')
        if any(p['warehouse_confirmation_required'] for p in products):
            notes.append('Big warehouse order or local stock shortage requires action.')
        if result['automatic_quote_allowed']:
            notes.append('One matched product; catalogue price and local quantity are sufficient.')
        if products and not result['automatic_quote_allowed']:
            notes.append('Manual review required before confirming the order.')
        self.review.setPlainText('\n'.join(notes))


    def add_to_quotation(self):
        row = self.table.currentRow()
        if row < 0:
            QMessageBox.information(
                self, 'Select a product',
                'Click the correct LCD in the search results first.')
            return

        cell = self.table.item(row, 0)
        data = cell.data(Qt.ItemDataRole.UserRole) if cell else None

        if not data:
            QMessageBox.information(
                self, 'Select a product',
                'Please select a valid LCD product row.')
            return

        item = data['product']
        price = item.get('main_selling_price')

        if price is None or float(price) <= 0:
            QMessageBox.warning(
                self, 'Missing selling price',
                'This LCD has no confirmed selling price. '
                'It cannot be added to the quotation.')
            return

        if data['ambiguous'] or data['partial']:
            answer = QMessageBox.question(
                self, 'Verify LCD variant',
                'This search has multiple or partial matches.\n\n'
                f'Selected LCD: {item["product"]}\n\n'
                'Have you verified that this is the correct '
                'LCD for the customer?',
                QMessageBox.StandardButton.Yes |
                QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return

        quantity = data['quantity']
        stock = item['store_quantity']

        if stock <= 0:
            note = 'Big warehouse - order required'
        elif stock < quantity:
            note = 'Local stock insufficient - review'
        else:
            note = 'In store'

        if data['partial']:
            note += '; partial search - verify model'

        self.quote_items.append({
            'product': item['product'],
            'requested': data['requested_model'],
            'quantity': quantity,
            'price': Decimal(str(price)),
            'stock': stock,
            'partial': data['partial'],
            'note': note,
        })

        self.update_quotation()
        self.search_input.clear()
        self.search_input.setFocus()

    def update_quote_quantity(self, row, quantity):
        if not (0 <= row < len(self.quote_items)):
            return

        item = self.quote_items[row]
        item['quantity'] = quantity
        stock = item.get('stock', 0)

        if stock <= 0:
            note = 'Big warehouse - order required'
        elif stock < quantity:
            note = 'Local stock insufficient - review'
        else:
            note = 'In store'

        if item.get('partial'):
            note += '; partial search - verify model'

        item['note'] = note
        self.update_quotation(refresh_rows=False)

    def update_quotation(self, refresh_rows=True):
        self.quote_table.setRowCount(len(self.quote_items))
        total = Decimal('0')

        for r, item in enumerate(self.quote_items):
            subtotal = item['price'] * item['quantity']
            total += subtotal

            self.quote_table.setItem(
                r, 0, QTableWidgetItem(item['product']))

            if refresh_rows:
                qty_box = QSpinBox()
                qty_box.setRange(1, 100000)
                qty_box.setValue(item['quantity'])
                qty_box.valueChanged.connect(
                    lambda value, row=r:
                        self.update_quote_quantity(row, value))
                self.quote_table.setCellWidget(r, 1, qty_box)

            values = [
                f"{item['price']:.2f}",
                f"{subtotal:.2f}",
                item['note']
            ]
            for c, value in enumerate(values, start=2):
                self.quote_table.setItem(
                    r, c, QTableWidgetItem(value))

        self.total_label.setText(
            f'Total: {total:.2f}  |  '
            f'{len(self.quote_items)} line item(s)')

    def remove_quote_item(self):
        row = self.quote_table.currentRow()
        if 0 <= row < len(self.quote_items):
            self.quote_items.pop(row)
            self.update_quotation()

    def clear_quotation(self):
        if self.quote_items:
            answer = QMessageBox.question(
                self, 'Clear quotation',
                'Remove all items from this quotation?',
                QMessageBox.StandardButton.Yes |
                QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return

        self.quote_items.clear()
        self.update_quotation()
        self.search_input.setFocus()

    def copy_quotation(self):
        if not self.quote_items:
            QMessageBox.information(
                self, 'Empty quotation',
                'Add at least one LCD first.')
            return

        lines = ['LCD QUOTATION', '']
        total = Decimal('0')

        for n, item in enumerate(self.quote_items, 1):
            subtotal = item['price'] * item['quantity']
            total += subtotal

            lines.append(f"{n}. {item['product']}")
            lines.append(
                f"   {item['quantity']} units x "
                f"{item['price']:.2f} = {subtotal:.2f}"
            )

        lines.append(f"TOTAL: {total:.2f}")

        QApplication.clipboard().setText(chr(10).join(lines))

        QMessageBox.information(
            self, 'Quotation copied',
            'Quotation copied to clipboard.')


if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = LCDApp()
    window.show()
    sys.exit(app.exec())
