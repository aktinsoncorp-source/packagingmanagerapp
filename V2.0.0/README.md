# Packing List Manager 2.0.9

This V2 release includes editable Python source. Run **Packing List Manager Setup 2.0.9.exe** for Windows shortcuts and an uninstaller. For portable use, keep all files from the release application folder together and open **Packing List Manager.exe** there.

For the source preview, double-click **Start Packing List Manager.cmd**. Its existing settings can point to `Test Data`, with dated copies of the reference PDFs. Packaged copies start without a preset source folder: choose your usual packing folder and date. The GitHub installer starts with empty catalogs on a fresh installation. Local staff packages include the approved product definitions and SKU catalog.

The main screen provides the date and folder, PDF selections, courier choices and **Generate packing lists**. **Products** opens the SKU catalog. Unlock it to edit **Product Name** and **Size**. **Ecommerce details** shows the marketplace names, variations and seller SKUs behind each definition.

**Pre-print review** matches waybills to packing lists in the selected folder and shows issues next to the source PDF page. **Dispatch closeout** tracks packed parcels, courier handoff, set-aside orders and manually recorded evidence status. **Review changed file** compares order details side by side. Use **File details** to reprint selected orders from an existing source. **Completed documents** shows which earlier checklists were replaced in full or in part.

Open **Reports** for the selected date. **Detailed Report (Excel)** creates the Item Sales workbook with quantities, order details and available source prices. **Inventory Summary** creates the **INVENTORY LIST: ONLINE** grid in Excel or A4 PDF. Yellow headers show each category and its sizes. Products appear when they have quantities for the selected date. The last row counts all pieces for the day. Reports open from the date's `000 Output` folder.

In **Define Names**, unlock editing and the product row, then choose a **Category** in **Edit product**. **Automatic** suggests a category from the product name or places the product under **Uncategorized**. Save names to keep your selection for future summaries.

The approved Station Board design uses graphite gray and off-white, strong dividers, a prominent packing date, and document actions on the right. A full-width animated loading bar appears while work is running. Products uses the matching theme. An asterisk and yellow highlight identify unsaved rows. The interface is checked at 125% scaling in an 1100×688 window. Version **2.0.1** added TikTok tracking numbers to packing headers. Version **2.0.2** fixes verified Lazada continuation pages and restores focus to open dialogs when returning to the app. Source remains in the existing `V2.0.0` folder.

Click the **Use** heading to select all eligible PDFs, including **Process again** rows; click again to clear them. Completed Define Names rows open locked; products needing review open unlocked. You can still view Ecommerce Details and copy with **Ctrl+C**, or right-click a row to copy its SKU, Product Name or Size. Editing completed rows requires explicit unlocking.

Shopee is the master SKU source. Approved earlier Lazada SKUs remain linked so older packing lists still work. A changed listing title with the same SKU keeps the same inventory Product Name and Size. Older PDFs without a usable SKU can still use their existing name/variation definitions; the app does not invent a SKU or combine generic size-only codes across products.

Flash packing headers and picking-summary headers use pastel yellow. SPX remains orange; Lazada and TikTok share blue outputs. All outputs retain A4 paper, whole-order tables, handwritten staff fields and quantity picking summaries.

Lazada shipments use **Order Number + Tracking Number**. One order with different tracking numbers prints as separate shipment tables, each showing its tracking number. Counts distinguish orders from shipments, and sales exports include every shipment's quantities once. Earlier outputs remain covered when unchanged source evidence proves their tracking number; uncertain earlier records require review.

## Folders

- `PackingListApp/src`: Python application and engine source.
- `PackingListApp/src/assets`: document templates and Windows Office helpers.
- `Packing List Manager`: this V2 copy of private settings, product definitions and SKU catalog. Keep it with the source folder and back it up separately from Git.
- `Reference`: your supplied test PDFs, preserved as provided.
- `Test Data/20261010`: ready-to-use copies for trying the V2 app.
- `PackingListApp/qa`: automated checks and local test results. Generated test documents remain inside this folder, separate from the reference PDFs and production dates.
- `Release`: packaged application, installer, portable ZIP and file hashes. Local staff packages contain private catalog copies. The entire folder is excluded from Git.

The launcher uses this computer's available Python runtime, or a `.venv` here, then falls back to the Python 3.12 launcher. On another Windows computer, install Python 3.12 (including Tkinter) and run `py -3.12 -m pip install -r PackingListApp/requirements.txt`. Microsoft Word desktop is required for verified PDF export. Microsoft Excel desktop is required only for the live product-editing workbook.

For development, run `python PackingListApp/src/app.py`. Optional `--data-dir` and `--folder` arguments support isolated testing. The packaged application needs no separately installed Python; Microsoft Word desktop is still required for verified PDF export.

The installer defaults to `C:\Program Files\Packing List Manager`. Saved data lives in `%LOCALAPPDATA%\Packing List Manager`. It creates **Packing List Manager V2** shortcuts, keeping earlier V1 shortcuts separate. Reinstall keeps existing product definitions, SKU catalogs and settings. Uninstall removes only known program files and retains your saved data and dated outputs.
