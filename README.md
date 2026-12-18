# LCD Catalogue Desktop

**Windows desktop software for mobile display compatibility, quotations and inventory management**

Designed, built and delivered for a UAE mobile trading business. LCD Catalogue Desktop brings product matching, pricing and stock control into one offline workspace. Staff can trace a match back to its source, prepare a multi-item quotation and record the quantities a customer actually buys.

[Inventory edition source](https://github.com/YonatanMoges/lcd-catalogue-desktop/tree/v4/excel-inventory) · [Run the demo](#run-the-demo) · [Windows builds](https://github.com/YonatanMoges/lcd-catalogue-desktop/actions/workflows/windows-build.yml)

![Desktop search showing two display variants, a three-line quotation and an assistant response](https://raw.githubusercontent.com/YonatanMoges/lcd-catalogue-desktop/main/docs/images/catalogue-desktop.svg)

*Screenshots use fictional catalogue records, prices and quantities.*

## Product walkthrough

The screenshot shows why a model name alone can be misleading. A search for **Galaxy A14** returns two candidates. The application presents each product code, selling price, available quantity and match reason together so the salesperson can verify the variant before quoting.

| Feature | What it does |
| --- | --- |
| Compatibility search | Matches phone names and model codes, explains results and flags partial matches for review. |
| Pricing controls | Blocks a quotation line when the selling price is missing. |
| Quotation builder | Calculates line subtotals and the full order total as quantities change. Copies an itemized quote for the customer. |
| Stock control | Keeps quotations separate from sales so staff can record partial purchases accurately. |

## Inventory and offline assistant

![Inventory workspace with sample products, availability, quantity controls and low-stock alerts](https://raw.githubusercontent.com/YonatanMoges/lcd-catalogue-desktop/main/docs/images/inventory-desktop.svg)

The **Inventory** workspace supports receiving stock, recording sales, correcting physical counts and registering products. A collapsible assistant offers the same quantity controls through plain English commands. Both interfaces validate adjustments before saving them.

The **History** view shows the product, timestamp, action and balance before and after each recorded change. Search by product, action or date to investigate a discrepancy.

## Engineering decisions

- **Traceable search** uses deterministic matching rules so staff can inspect the reason behind each result.
- **Offline operation** keeps catalogue queries, quotation calculations and language processing on the computer. The assistant runs without API keys.
- **Workbook protection** combines file checks, backups, staged edits, recalculation and recovery from interrupted saves.
- **Local persistence** separates the searchable catalogue snapshot from transaction history. Each installation maintains its own history.

## Technology

| Component | Implementation |
| --- | --- |
| Windows desktop | Python and PySide6 with collapsible navigation and assistant panels |
| Catalogue engine | Deterministic model matching, stock checks and decimal quotation arithmetic |
| Workbook integration | openpyxl for ingestion and Windows Excel automation through pywin32 for writes |
| Local storage | JSON catalogue snapshot and SQLite transaction history |
| Delivery | PyInstaller, GitHub Actions and a screenshot-based PDF staff guide |

## Run the demo

The inventory edition is on [`v4/excel-inventory`](https://github.com/YonatanMoges/lcd-catalogue-desktop/tree/v4/excel-inventory). The `main` branch retains the earlier catalogue and quotation application.

Use Python 3.12 in a fresh checkout. These commands use the fictional catalogue bundled with the repository.

```bash
git clone --branch v4/excel-inventory https://github.com/YonatanMoges/lcd-catalogue-desktop.git
cd lcd-catalogue-desktop
python -m venv .venv
```

Activate the environment with `.venv\Scripts\activate.bat` in Windows Command Prompt or `source .venv/bin/activate` on macOS and Linux.

```bash
python -m pip install -r requirements.txt
python -c "from pathlib import Path; import shutil; Path('data').mkdir(exist_ok=True); shutil.copyfile('examples/demo_catalogue.json', 'data/lcd_catalogue.json')"
python app.py
```

| Try this | Expected result |
| --- | --- |
| Search `DemoPhone A1` | 12 units available at 24.50 each |
| Quote three units | The line subtotal becomes 73.50. Stock stays at 12. |
| Ask the assistant `Sold 2 DPA100` and confirm | Demo stock falls to 10 and History records the change. |
| Search `DemoPhone C3` | The missing selling price triggers a review. |


The demo runs offline after installation. Excel write-back requires Windows, desktop Microsoft Excel, `pywin32` and compatible workbooks.

## Verification and packaging

Run the checks from the inventory branch with the virtual environment active.

```bash
python test_stock.py
python test_assistant.py
python test_inventory_ui.py
```

The checks cover stock adjustments, persistence, synchronization conflicts, assistant commands, recovery and desktop views. The interface check generates `User-Guide.pdf` and rendered previews using fictional records.

On Windows, run `build_windows.bat` from a clean checkout to build the demo ZIP. Keep private workbooks, local databases and business packages out of public releases.

---

**Designed and developed by [Yonatan Moges](https://github.com/YonatanMoges)**
