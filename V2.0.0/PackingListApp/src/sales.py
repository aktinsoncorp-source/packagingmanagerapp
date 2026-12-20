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
from names import apply_names, load_catalog, encounter

SUMMARY_HEADERS = ['date', 'product_name', 'variation', 'quantity', 'order_count',
                   'shopee_quantity', 'lazada_quantity', 'tiktok_quantity', 'unit_price', 'price_status']
DETAIL_HEADERS = ['date', 'platform', 'order_id', 'line_number', 'original_product_name',
                  'original_variation', 'product_name', 'variation', 'quantity',
                  'source_pdf', 'source_sha256', 'order_fingerprint', 'unit_price', 'tracking_id']


DAILY_WIDTHS = (48, 44, 16)
DAILY_BORDER = '2B2B2B'


def export_sales(folder, catalog_path, *, daily_summary=False, inventory=False, output_format='xlsx'):
    from engine import folder_lock, recover, scan_internal, preferred_order_sources
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.utils import get_column_letter

    if (daily_summary or inventory) and output_format not in ('xlsx', 'pdf'):
        raise PackingError('Choose Excel or PDF for Daily Items Out.')
    report_name = 'the daily summary' if daily_summary or inventory else 'item sales'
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
        named = dict(zip(keys, apply_names([batches[k] for k in keys], catalog, registry=registry)))
        preferred = preferred_order_sources({key: batches[key] for key in keys}, registry)
        seen, distinct_orders, details, totals = {}, set(), [], {}
        day = datetime.strptime(folder.name, '%Y%m%d').strftime('%Y-%m-%d')
        for key in keys:
            batch = batches[key]
            for original, order in zip(batch.orders, named[key].orders):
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
                for line, (raw, item) in enumerate(zip(original.items, order.items), 1):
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
        if daily_summary or inventory:
            if inventory:
                from inventory import inventory_sections, write_inventory_sheet, write_inventory_pdf
                sections = inventory_sections(totals, quantity)
                prefix = f'{day}_Inventory_List_Online_'
                label = 'Inventory by category'
            else:
                rows = _daily_summary_rows(day, totals, quantity)
                prefix = f'{day}_Daily_Items_Out_'
                label = 'Daily summary'
            if output_format == 'pdf':
                with _publish_report(out, prefix, 'pdf', batches) as (temp, target):
                    if inventory:
                        write_inventory_pdf(temp, day, sections)
                    else:
                        _write_daily_pdf(temp, rows)
            else:
                wb = Workbook()
                ws = wb.active
                if inventory:
                    rows = write_inventory_sheet(ws, day, sections)
                else:
                    _write_daily_sheet(ws, rows)
                target = _publish_workbook(wb, out, prefix, {ws.title: rows}, batches)
            product_count = len({product for product, _ in totals})
            return {'ok': True, 'path': str(target), 'filename': target.name,
                    'quantity': quantity, 'products': product_count,
                    'message': f'{label} saved. {quantity:,} pieces across {product_count:,} products.'}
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


def _daily_summary_rows(day, totals, quantity):
    sizes_by_product = defaultdict(list)
    for (product, variation), total in sorted(totals.items()):
        size = variation if variation and variation != '—' else 'No size'
        sizes_by_product[product].append((size, total['quantity']))
    rows = [
        ['DAILY ITEMS OUT', None, day],
        ['From all packing PDFs for the selected date', None, None],
        ['Product name', 'Size and quantity', 'Total pieces'],
    ]
    for product, sizes in sizes_by_product.items():
        size_text = ', '.join(f'{size} × {pieces:,}' for size, pieces in sizes)
        rows.append([product, size_text, sum(pieces for _, pieces in sizes)])
    rows.append(['TOTAL ITEMS OUT', None, quantity])
    return rows


def _daily_shade(index, count):
    if index in (2, count - 1):
        return 'FFF200'
    return 'F5F5F5' if index % 2 == 0 else 'FFFFFF'


def _write_daily_sheet(ws, rows):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ws.title = 'Daily Items Out'
    rule = Side(style='thin', color=DAILY_BORDER)
    border = Border(left=rule, right=rule, top=rule, bottom=rule)
    for number, row in enumerate(rows, 1):
        ws.append(row)
        emphasis = number in (3, len(rows))
        shade = _daily_shade(number - 1, len(rows))
        lines = max(len(textwrap.wrap(str(value), int(width * .85))) for value, width in zip(row, DAILY_WIDTHS))
        ws.row_dimensions[number].height = max(19, min(409, lines * 15 + 5))
        for cell in ws[number]:
            if isinstance(cell.value, str):
                if len(cell.value) > 32767:
                    raise PackingError('A daily summary field exceeds the Excel cell limit.')
                cell.data_type = 's'
            cell.font = Font(name='Calibri', size=14 if number == 1 else 11, bold=number == 1 or emphasis)
            cell.alignment = Alignment(vertical='center', horizontal='right' if cell.column == 3 else 'left',
                                       wrap_text=True)
            if number >= 3:
                cell.border = border
                cell.fill = PatternFill('solid', fgColor=shade)
            if isinstance(cell.value, int):
                cell.number_format = '#,##0'
    ws.merge_cells('A1:B1')
    ws.merge_cells('A2:C2')
    for column, width in zip('ABC', DAILY_WIDTHS):
        ws.column_dimensions[column].width = width
    ws.freeze_panes = 'A4'
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = '1:3'


def _pdf_text(value):
    if isinstance(value, int):
        return f'{value:,}'
    return value or ''


def daily_fonts():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    fonts = Path(os.environ.get('WINDIR', 'C:/Windows')) / 'Fonts'
    regular, bold = 'Helvetica', 'Helvetica-Bold'
    if (fonts / 'calibri.ttf').is_file() and (fonts / 'calibrib.ttf').is_file():
        regular, bold = 'DailyCalibri', 'DailyCalibriBold'
        for name, file in ((regular, 'calibri.ttf'), (bold, 'calibrib.ttf')):
            if name not in pdfmetrics.getRegisteredFontNames():
                pdfmetrics.registerFont(TTFont(name, str(fonts / file)))
    return regular, bold


def _write_daily_pdf(path, rows):
    from xml.sax.saxutils import escape

    import pdfplumber
    from reportlab.lib.colors import HexColor
    from reportlab.lib.enums import TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import LongTable, Paragraph, SimpleDocTemplate, TableStyle

    regular, bold = daily_fonts()

    document = SimpleDocTemplate(str(path), pagesize=A4, title='Daily Items Out',
                                 leftMargin=42, rightMargin=42, topMargin=42, bottomMargin=42)
    body = ParagraphStyle('Daily body', fontName=regular, fontSize=10, leading=12)
    heading = ParagraphStyle('Daily heading', parent=body, fontName=bold)
    title = ParagraphStyle('Daily title', parent=heading, fontSize=14, leading=20)
    styles = (body, heading, title)
    right = {style.name: ParagraphStyle(style.name + ' right', parent=style, alignment=TA_RIGHT)
             for style in styles}

    cells = []
    for index, row in enumerate(rows):
        style = title if index == 0 else heading if index in (2, len(rows) - 1) else body
        cells.append([Paragraph(escape(_pdf_text(value)), right[style.name] if column == 2 else style)
                      for column, value in enumerate(row)])
    widths = [(document.width - 12) * width / sum(DAILY_WIDTHS) for width in DAILY_WIDTHS]
    table = LongTable(cells, colWidths=widths, repeatRows=3, splitInRow=1)
    table.setStyle(TableStyle([
        ('SPAN', (0, 0), (1, 0)),
        ('SPAN', (0, 1), (2, 1)),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('LEFTPADDING', (0, 0), (-1, -1), 4),
        ('RIGHTPADDING', (0, 0), (-1, -1), 4),
        ('GRID', (0, 2), (-1, -1), .5, HexColor('#' + DAILY_BORDER)),
        *[('BACKGROUND', (0, index), (-1, index), HexColor('#' + _daily_shade(index, len(rows))))
          for index in range(2, len(rows))],
    ]))
    document.build([table])

    def column_text(table_rows):
        # A very tall product row can continue on the next page.
        return [''.join(''.join(_pdf_text(value).split()) for value in column) for column in zip(*table_rows)]

    actual = []
    with pdfplumber.open(path) as report:
        for page in report.pages:
            if (abs(page.width - A4[0]) > .1 or abs(page.height - A4[1]) > .1
                    or not (printed := page.extract_table()) or printed[0] != rows[2]):
                raise PackingError('Daily PDF verification failed to find the A4 report headers.')
            actual.extend(printed[1:])
    if column_text(actual) != column_text(rows[3:]):
        raise PackingError('Daily PDF verification failed: printed data differs from the report totals.')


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
