"""Full-date Inventory List: Online. Only presentation groups change here."""
from collections import Counter, defaultdict
from datetime import date
import re

from extractors import PackingError


# Combined headings count packages. They do not convert weight to volume.
CHEMICALS = 'CHEMICALS'
SCENT = 'HOUSEHOLD SCENT'
LIQUID = 'LIQUID COLORANT'
KITS = 'DIY KITS'
ESSENTIAL = 'ESSENTIAL OIL'
MALE = 'FRAGRANCE OIL MALE'
FEMALE = 'FRAGRANCE OIL FEMALE'
UNISEX = 'FRAGRANCE OIL UNISEX'
OTHER = 'OTHER ITEMS'
FRAGRANCE_SIZES = ('30 ML', '60 ML', '100 ML', '250 ML', '1 LITER')
COLUMNS = {
    CHEMICALS: ('100 ML / G', '250 ML / G', '1 KG / L', '2 KG', 'SACK (25KG)'),
    SCENT: ('100 ML', '250 ML', '500 ML', '1 LITER'),
    LIQUID: ('100 ML', '250 ML', '500 ML', '1 L'),
    'POWDER COLORANT': (),
    KITS: ('10 LIT / KG YIELD', '20 LIT YIELD', '25 LIT YIELD', '2040 ML YIELD'),
    ESSENTIAL: ('30 ML', '100 ML', '250 ML', '500 ML', '1 LITER'),
    MALE: FRAGRANCE_SIZES,
    FEMALE: FRAGRANCE_SIZES,
    UNISEX: FRAGRANCE_SIZES,
    'FRAGRANCE OIL': FRAGRANCE_SIZES,
    OTHER: (),
}
GROUPS = {
    '100 ML / G': ('100 ML', '100 G'), '250 ML / G': ('250 ML', '250 G'),
    '1 KG / L': ('1 KG', '1 L'), 'SACK (25KG)': ('25 KG',),
    '1 LITER': ('1 L',), '10 LIT / KG YIELD': ('10 LIT YIELD', '10 KG YIELD'),
}
TITLE = 'INVENTORY LIST: ONLINE'
YELLOW = 'FFFF00'


def _category(name, size):
    if 'DIY KIT' in name:
        return KITS
    if 'LIQUID COLORANT' in name or 'COLORANT LIQUID' in name:
        return LIQUID
    if 'POWDER COLORANT' in name or 'COLORANT POWDER' in name:
        return 'POWDER COLORANT'
    if 'E.O.' in name or 'ESSENTIAL OIL' in name:
        return ESSENTIAL
    if 'P.O.' in name or 'PERFUME OIL' in name or 'FRAGRANCE OIL' in name:
        for marker, category in [('(M)', MALE), ('(W)', FEMALE), ('(U)', UNISEX)]:
            if marker in name:
                return category
        return 'FRAGRANCE OIL'
    if name.endswith(' SCENT') or name.startswith(('ENCAP ', 'FLOWER GARDEN SCENT ')) or name == 'ENCAP':
        return SCENT
    if re.fullmatch(r'\d+(?:\.\d+)? (?:ML|L|G|KG|GAL)', size):
        return CHEMICALS
    return OTHER


def _size(value):
    """Recognize complete sizes only. Keep multipacks and unfamiliar labels intact."""
    if not value or value == '—':
        return 'NO SIZE'
    kit = re.fullmatch(r'1 KIT \((.+ YIELD)\)', value, re.I)
    match = re.fullmatch(r'(\d+(?:\.\d+)?)\s*(ML|L(?:IT(?:ER|RE)?S?)?|KG|G(?:RAMS?)?|GAL(?:LONS?)?)( YIELD)?',
                         kit[1] if kit else value, re.I)
    if not match:
        return value
    amount, unit, yield_suffix = match.groups()
    unit = unit.upper()
    if unit.startswith('L'):
        unit = 'LIT' if yield_suffix else 'L'
    elif unit.startswith('GAL'):
        unit = 'GAL'
    elif unit.startswith('G'):
        unit = 'G'
    return f'{amount} {unit}{yield_suffix or ""}'


def _columns(category, products):
    available = {size for sizes in products.values() for size in sizes}
    columns = []
    for label in COLUMNS[category]:
        sizes = GROUPS.get(label, (label,))
        if category == SCENT:
            grams = label.replace(' ML', ' G') if label.endswith(' ML') else '1 KG'
            if grams in available:
                sizes = (*sizes, grams)
                label = label + ' / G' if label.endswith(' ML') else '1 KG / L'
        # Avoid hiding two distinct sizes of the same product in a shared cell.
        if any(len(set(sizes).intersection(counts)) > 1 for counts in products.values()):
            columns.extend((size, (size,)) for size in sizes)
        else:
            columns.append((label, sizes))
        available.difference_update(sizes)
    columns.extend((size, (size,)) for size in sorted(available))
    return columns


def inventory_sections(totals, quantity):
    """Produce the same six-cell rows for the workbook and PDF."""
    groups = defaultdict(lambda: defaultdict(Counter))
    for (product, variation), total in sorted(totals.items()):
        size = _size(variation)
        groups[_category(product, size)][product][size] += total['quantity']

    sections = []
    for category in COLUMNS:
        if category not in groups:
            continue
        products = groups[category]
        columns = _columns(category, products)
        # Further sizes use another block, keeping every column legible on A4.
        for start in range(0, len(columns), 5):
            block = columns[start:start + 5]
            padding = [None] * (5 - len(block))
            header = [category, *[label for label, _ in block], *padding]
            rows = []
            for product, counts in products.items():
                cells = [sum(counts[size] for size in sizes) or None for _, sizes in block]
                if any(cells):
                    rows.append([product, *cells, *padding])
            if rows:
                sections.append([header, *rows])

    if not sections or sum(v or 0 for section in sections for row in section[1:] for v in row[1:]) != quantity:
        raise PackingError('Inventory quantities do not reconcile with order details.')
    sections[-1].append(['TOTAL', quantity, None, None, None, None])
    return sections


def _date(day):
    return date.fromisoformat(day).strftime('%m%d%Y')


def write_inventory_sheet(ws, day, sections):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    import textwrap

    ws.title = 'Inventory List'
    rows = [[TITLE, None, None, None, 'DATE:', _date(day)]]
    headers = set()
    for section in sections:
        headers.add(len(rows) + 1)
        rows.extend(section)
    rule = Side(style='thin', color='202020')
    widths = (44, 14, 14, 14, 14, 14)
    for column, width in zip('ABCDEF', widths):
        ws.column_dimensions[column].width = width
    for index, row in enumerate(rows, 1):
        ws.append(row)
        header = index in headers
        lines = max(len(textwrap.wrap(str(v), int(w * .85))) for v, w in zip(row, widths))
        ws.row_dimensions[index].height = max(22 if index == 1 else 17, min(409, 14 * lines + 3))
        for cell in ws[index]:
            if isinstance(cell.value, str):
                if len(cell.value) > 32767:
                    raise PackingError('An inventory field exceeds the Excel cell limit.')
                cell.data_type = 's'
            if isinstance(cell.value, int):
                cell.number_format = '#,##0'
            cell.font = Font(name='Calibri', size=14 if index == 1 else 11, bold=True)
            cell.alignment = Alignment(horizontal='center' if header or cell.column > 1 else 'left',
                                       vertical='center', wrap_text=True)
            if index > 1:
                cell.border = Border(left=rule, right=rule, top=rule, bottom=rule)
            if header or index == len(rows):
                cell.fill = PatternFill('solid', fgColor=YELLOW)
    ws.merge_cells('A1:D1')
    ws.freeze_panes = 'B2'
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = '1:1'
    return rows


def write_inventory_pdf(path, day, sections):
    from xml.sax.saxutils import escape
    from reportlab.lib.colors import HexColor, black
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import KeepTogether, LongTable, Paragraph, SimpleDocTemplate, TableStyle
    from sales import daily_fonts, _pdf_text

    _, bold = daily_fonts()
    document = SimpleDocTemplate(str(path), pagesize=A4, title=TITLE, leftMargin=36,
                                 rightMargin=36, topMargin=52, bottomMargin=36)
    width = document.width - 12
    widths = [width * .39] + [width * .122] * 5
    body = ParagraphStyle('Product', fontName=bold, fontSize=10, leading=11.5)
    center = ParagraphStyle('Pieces', parent=body, alignment=TA_CENTER)
    heading = ParagraphStyle('Sizes', parent=center, fontSize=9.2, leading=10.5)

    def page_title(canvas, doc):
        canvas.setFont(bold, 12)
        canvas.drawString(44, A4[1] - 53, TITLE)
        canvas.drawString(44 + sum(widths[:4]), A4[1] - 53, 'DATE:')
        canvas.setFont(bold, 11)
        canvas.drawRightString(A4[0] - 46, A4[1] - 53, _date(day))
        canvas.setFont(bold, 9)
        canvas.drawRightString(A4[0] - 42, 27, f'Page {doc.page}')

    tables = []
    yellow = HexColor('#' + YELLOW)
    for section in sections:
        cells = [[Paragraph(escape(_pdf_text(value)), heading if i == 0 else center if j else body)
                  for j, value in enumerate(row)] for i, row in enumerate(section)]
        style = TableStyle([
            ('GRID', (0, 0), (-1, -1), .55, black),
            ('BACKGROUND', (0, 0), (-1, 0), yellow),
            ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ('LEFTPADDING', (0, 0), (-1, -1), 2),
            ('RIGHTPADDING', (0, 0), (-1, -1), 2),
            ('TOPPADDING', (0, 0), (-1, -1), 1.3),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 1.3),
        ])
        if section is sections[-1]:
            style.add('BACKGROUND', (0, -1), (-1, -1), yellow)
            style.add('NOSPLIT', (0, -2), (-1, -1))
        table = LongTable(cells, colWidths=widths, repeatRows=1, style=style)
        tables.append(KeepTogether([table]) if len(section) <= 16 else table)
    document.build(tables, onFirstPage=page_title, onLaterPages=page_title)
    _verify_inventory_pdf(path, day, sections)


def _verify_inventory_pdf(path, day, sections):
    """Compare cell by cell, allowing wraps and repeated headers at page breaks."""
    import pdfplumber
    from reportlab.lib.pagesizes import A4
    from sales import _pdf_text

    def normalized(row):
        return [''.join(_pdf_text(value).split()) for value in row]

    expected = [normalized(row) for section in sections for row in section]
    headers = [normalized(section[0]) for section in sections]
    current = None
    index = 0
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            rows = page.extract_table()
            if (abs(page.width - A4[0]) > .1 or abs(page.height - A4[1]) > .1
                    or _date(day) not in page.extract_text() or not rows or len(rows) < 2
                    or normalized(rows[0]) not in headers or normalized(rows[-1]) in headers):
                raise PackingError('Inventory verification failed. Check the A4 page and category headings.')
            for number, row in enumerate(rows):
                printed = normalized(row)
                if number == 0 and printed == current:
                    continue
                if index >= len(expected) or printed != expected[index]:
                    raise PackingError(f'Inventory verification failed. Check the quantities on page {page.page_number}.')
                if printed in headers:
                    current = printed
                index += 1
    if index != len(expected):
        raise PackingError('Inventory verification failed. Some rows are missing.')
