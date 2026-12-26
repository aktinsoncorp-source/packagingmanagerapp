"""Daily quantity exports from source PDFs, independent of packing/reprints."""
from collections import defaultdict
from contextlib import contextmanager
from datetime import datetime
from decimal import Decimal
from pathlib import Path
import os
import re
import textwrap
import uuid

from extractors import PackingError, file_hash
from categories import suggest_category
from names import apply_definition, load_catalog, encounter, name_resolver

SUMMARY_HEADERS = ['date', 'product_name', 'variation', 'quantity', 'order_count',
                   'shopee_quantity', 'lazada_quantity', 'tiktok_quantity', 'unit_price', 'price_status']
DETAIL_HEADERS = ['date', 'platform', 'order_id', 'line_number', 'original_product_name',
                  'original_variation', 'product_name', 'variation', 'quantity',
                  'source_pdf', 'source_sha256', 'order_fingerprint', 'unit_price', 'tracking_id']


def export_sales(folder, catalog_path, *, inventory=False, output_format='xlsx'):
    from engine import folder_lock, recover, scan_internal, preferred_order_sources
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    if inventory and output_format not in ('xlsx', 'pdf'):
        raise PackingError('Choose Excel or PDF for the Inventory Summary.')
    report_name = 'the inventory summary' if inventory else 'item sales'
    if not folder.is_dir():
        raise PackingError(f'Choose an existing dated folder before exporting {report_name}.')
    from sku_registry import load_registry
    registry = load_registry(catalog_path)
    with folder_lock(folder) as out:
        recover(out)
        entries, batches, _ = scan_internal(folder, registry)
        problems = [e for e in entries if e['status'] in ('ERROR', 'REVIEW') or e.get('requires_revision')]
        if problems:
            raise PackingError(f'Resolve these source PDFs before exporting {report_name}: ' +
                               '; '.join(e['path'] + ': ' + e['message'] for e in problems))
        if not batches:
            raise PackingError('No readable packing orders to export for this date.')
        catalog = encounter(catalog_path, batches.values(), registry=registry) if registry is not None else load_catalog(catalog_path)
        keys = sorted(batches)
        preferred = preferred_order_sources({key: batches[key] for key in keys}, registry)
        seen, distinct_orders, details, totals = {}, set(), [], {}
        inventory_totals = defaultdict(int) if inventory else None
        day = datetime.strptime(folder.name, '%Y%m%d').strftime('%Y-%m-%d')
        for key in keys:
            batch = batches[key]
            resolve = name_resolver(catalog, batch.platform, registry, inventory=inventory)
            for original in batch.orders:
                fingerprint = original.fingerprint()
                priced_fingerprint = (fingerprint, sorted((i.product, i.variation, i.pieces, i.unit_price or '') for i in original.items))
                if original.key in seen:
                    if seen[original.key] != priced_fingerprint:
                        raise PackingError(f'Conflicting versions of order {original.order_id}; resolve its source PDFs first.')
                seen[original.key] = priced_fingerprint
                if preferred[original.key] != key:
                    continue
                platform = 'SHOPEE' if original.platform in ('SPX', 'FLASH', 'SHOPEE') else original.platform
                order_key = (platform, original.order_id)
                distinct_orders.add(order_key)
                for line, raw in enumerate(original.items, 1):
                    definition = resolve(raw)
                    item = apply_definition(raw, definition, batch.platform)
                    if inventory:
                        if item.pieces > 0:
                            category = definition.get('category') or suggest_category(item.product)
                            inventory_totals[category, item.product, item.variation] += item.pieces
                        continue
                    pair = (item.product, item.variation)
                    total = totals.setdefault(pair, {'quantity': 0, 'orders': set(), 'platforms': defaultdict(int), 'prices': set(), 'priced_quantity': 0})
                    total['quantity'] += item.pieces
                    total['orders'].add(order_key)
                    total['platforms'][platform] += item.pieces
                    if raw.unit_price is not None:
                        total['prices'].add(Decimal(raw.unit_price))
                        total['priced_quantity'] += item.pieces
                    details.append([day, platform, str(original.order_id), line, raw.product, raw.variation,
                                    item.product, item.variation, item.pieces, key, batch.sha256, fingerprint,
                                    float(raw.unit_price) if raw.unit_price is not None else None, original.tracking_id])
        if inventory:
            from inventory import inventory_sections, write_inventory_sheet, write_inventory_pdf
            quantity = sum(inventory_totals.values())
            source_quantity = sum(order.pieces for key, batch in batches.items() for order in batch.orders
                                  if preferred[order.key] == key)
            if not quantity:
                raise PackingError('No items with quantities to export for this date.')
            sections = inventory_sections(inventory_totals, source_quantity)
            prefix = f'{day}_Inventory_List_Online_'
            if output_format == 'pdf':
                with _publish_report(out, prefix, 'pdf', batches) as (temp, target):
                    write_inventory_pdf(temp, day, sections)
            else:
                wb = Workbook()
                ws = wb.active
                rows = write_inventory_sheet(ws, day, sections)
                target = _publish_workbook(wb, out, prefix, {ws.title: rows}, batches)
            product_count = len({product for _, product, _ in inventory_totals})
            return {'ok': True, 'path': str(target), 'filename': target.name,
                    'quantity': quantity, 'products': product_count,
                    'message': f'Inventory Summary saved. {quantity:,} pieces across {product_count:,} products.'}
        if not details:
            raise PackingError('No readable packing orders to export for this date.')
        def price_status(total):
            if not total['prices']: return 'Not provided in source'
            if len(total['prices']) > 1: return 'Multiple source prices; see Order Items'
            if total['priced_quantity'] != total['quantity']: return 'Partial source price; see Order Items'
            return 'Source unit price'
        summary = [[day, product, variation, total['quantity'], len(total['orders']),
                    total['platforms']['SHOPEE'], total['platforms']['LAZADA'], total['platforms']['TIKTOK'],
                    float(next(iter(total['prices']))) if len(total['prices']) == 1 and total['priced_quantity'] == total['quantity'] else None, price_status(total)]
                   for (product, variation), total in sorted(totals.items())]
        quantity = sum(row[3] for row in summary)
        if quantity != sum(row[8] for row in details):
            raise PackingError('Item sales quantities do not reconcile with order details.')
        info = [
            ['date', day], ['total_orders', len(distinct_orders)], ['total_shipments', len(seen)], ['total_quantity', quantity],
            ['item_variation_pairs', len(summary)], ['source_pdf_count', len(batches)],
            ['name_catalog_revision', catalog['revision']],
            ['exported_at', datetime.now().astimezone().isoformat(timespec='seconds')],
            ['scope', 'All readable packing PDFs in the selected dated folder, regardless of Use checkboxes or packing output status.'],
            ['quantity_basis', 'Ordered units from packing PDFs; revenue, returns and cancellations are not inferred.'],
            ['price_basis', 'Unit prices are copied from source PDFs, not inferred. Blank means unavailable, mixed or partial; see Order Items for exact row prices. Currency is not assumed when absent from the source.'],
            ['date_basis', 'Selected source-folder date; not an inferred order/payment date.'],
            ['names', 'Current Define Name alternatives; blank fields retain original names. Original fields remain in Order Items.'],
            ['duplicates', 'Lazada quantities include each distinct Order Number + Tracking Number shipment once. Other platforms use order ID; SHOPEE combines SPX and FLASH. Matching source copies and reprints do not add sales.'],
            ['erp_import', 'This is a full-date snapshot. Replace the prior snapshot for that date; do not append repeated exports.'],
            ['order_counts', 'Item order_count is distinct per item; do not add these counts for the daily total.'],
        ]
        wb = Workbook()
        wb.remove(wb.active)
        def sheet(title, headers, rows, widths, table_name):
            ws = wb.create_sheet(title)
            for row in [headers] + rows:
                ws.append(row)
                for cell in ws[ws.max_row]:
                    if isinstance(cell.value, str):
                        if len(cell.value) > 32767:
                            raise PackingError('A source field exceeds the Excel cell limit.')
                        cell.data_type = 's'  # Preserve IDs/leading zeros and literal formula-like names.
                    if headers[cell.column-1] == 'unit_price': cell.number_format = '#,##0.00'
                    cell.alignment = Alignment(vertical='top', wrap_text=True)
                lines = max(len(textwrap.wrap(str(v), max(8, int(width * .85)))) or 1 for v, width in zip(row, widths))
                ws.row_dimensions[ws.max_row].height = max(26, 15 * lines + 8)
            ws.freeze_panes = 'A2'
            ws.sheet_view.showGridLines = False
            ws.row_dimensions[1].height = 30
            for cell in ws[1]:
                cell.fill = PatternFill('solid', fgColor='234E70')
                cell.font = Font(color='FFFFFF', bold=True)
            for index, width in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(index)].width = width
            table = Table(displayName=table_name, ref=f'A1:{get_column_letter(len(headers))}{len(rows)+1}')
            table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
            ws.add_table(table)
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.page_setup.orientation = 'landscape'
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.print_title_rows = '1:1'
            return ws
        sheet('Item Sales', SUMMARY_HEADERS, summary, [14, 52, 34, 14, 14, 20, 20, 20, 14, 36], 'ItemSales')
        sheet('Order Items', DETAIL_HEADERS, details, [14, 14, 24, 14, 52, 34, 52, 34, 14, 52, 68, 68, 14, 26], 'OrderItems')
        sheet('Export Info', ['field', 'value'], info, [28, 110], 'ExportInfo')
        target = _publish_workbook(wb, out, f'{day}_Item_Sales_', {
            'Item Sales': [SUMMARY_HEADERS] + summary, 'Order Items': [DETAIL_HEADERS] + details,
        }, batches)
        return {'ok': True, 'path': str(target), 'filename': target.name,
                'orders': len(distinct_orders), 'shipments': len(seen), 'quantity': quantity, 'items': len(summary),
                'message': f'Exported {len(summary)} items / variations, {quantity} units from {len(distinct_orders)} orders' +
                           (f' / {len(seen)} shipments.' if len(seen) != len(distinct_orders) else '.')}


def _publish_workbook(wb, out, prefix, sheets, batches):
    from openpyxl import load_workbook

    try:
        with _publish_report(out, prefix, 'xlsx', batches) as (temp, target):
            wb.save(temp)
            check = load_workbook(temp, read_only=True, data_only=False)
            try:
                for title, rows in sheets.items():
                    actual = list(check[title].values)
                    expected = [tuple(None if v == '' else v for v in row) for row in rows]
                    if actual != expected:
                        raise PackingError('Excel verification failed: exported data differs from source totals.')
            finally:
                check.close()
    finally:
        wb.close()
    return target


@contextmanager
def _publish_report(out, prefix, extension, batches):
    from engine import INTERNAL

    pattern = re.compile(re.escape(prefix) + rf'(\d+)\.{extension}', re.I)
    numbers = [int(m[1]) for p in out.iterdir() if (m := pattern.fullmatch(p.name))]
    target = out / f'{prefix}{max(numbers, default=0)+1}.{extension}'
    temp = out / INTERNAL / f'.sales-{uuid.uuid4().hex}.{extension}'
    try:
        yield temp, target
        for batch in batches.values():
            if file_hash(batch.path) != batch.sha256:
                raise PackingError('A source PDF changed during export. Scan again and retry.')
        # Atomic no-overwrite publication on the supported Windows/NTFS workstation.
        os.link(temp, target)
    finally:
        temp.unlink(missing_ok=True)
