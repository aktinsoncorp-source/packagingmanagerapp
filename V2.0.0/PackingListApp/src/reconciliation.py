"""Compare the dated packing lists with the independently supplied waybills."""
from collections import defaultdict
from contextlib import closing
from dataclasses import dataclass, replace
from itertools import groupby
from pathlib import Path
import re

from extractors import Order, clean
from lazada_history import output_key
from names import _identity, sku_platform


WAYBILL_NAME = re.compile(r'(?<![A-Z0-9])(?:AWB|WB|WAY\s*BILLS?)(?![A-Z])', re.I)
PLATFORMS = ('SPX', 'FLASH', 'LAZADA', 'TIKTOK')
SHOPEE_ID = re.compile(r'(?<![A-Z0-9])\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])[A-Z0-9]{8}(?![A-Z0-9])')
TIKTOK_ID = re.compile(r'(?<![A-Z0-9])\d{16,19}(?![A-Z0-9])')
ORDER_LABEL = re.compile(r'\bOrder\s+(?:ID|Number|No\.?)[ \t]*[:：]?[ \t]*([A-Z0-9]+)?', re.I)
TRACKING_LABEL = re.compile(r'\bTracking\s+(?:ID|Number|No\.?)\s*[:：]\s*([A-Z0-9-]+)', re.I)
TRACKING_TOKEN = re.compile(r'(?<![A-Z0-9-])[A-Z0-9][A-Z0-9-]{7,31}(?![A-Z0-9-])')
PAGE_NUMBER = re.compile(r'\bPage (\d+)\b', re.I)
ERROR_ORDER = re.compile(r'\bOrder\s+([A-Z0-9]{10,})\b')

# Code 128 symbol widths, with alternating black and white modules.
CODE128 = {pattern: value for value, pattern in enumerate('''
212222 222122 222221 121223 121322 131222 122213 122312 132212 221213 221312 231212
112232 122132 122231 113222 123122 123221 223211 221132 221231 213212 223112 312131
311222 321122 321221 312212 322112 322211 212123 212321 232121 111323 131123 131321
112313 132113 132311 211313 231113 231311 112133 112331 132131 113123 113321 133121
313121 211331 231131 213113 213311 213131 311123 311321 331121 312113 312311 332111
314111 221411 431111 111224 111422 121124 121421 141122 141221 112214 112412 122114
122411 142112 142211 241211 221114 413111 241112 134111 111242 121142 121241 114212
124112 124211 411212 421112 421211 212141 214121 412121 111143 111341 131141 114113
114311 411113 411311 113141 114131 311141 411131 211412 211214 211232 2331112
'''.split())}


@dataclass(frozen=True)
class Waybill:
    path: str
    page: int
    platform: str
    order_id: str = ''
    tracking_id: str = ''
    pieces: int | None = None


def _code128_symbol(widths, modules, expected_width=None):
    width = sum(widths) / modules
    if width < 1.35 or expected_width and abs(width - expected_width) > expected_width * .18:
        return None, width
    pattern = ''.join(str(round(run / width)) for run in widths)
    return CODE128.get(pattern), width


def _code128_text(start, symbols):
    """Decode the data only after validating framing and the checksum."""
    if len(symbols) < 2 or symbols[-1] != (start + sum((i + 1) * v for i, v in enumerate(symbols[:-1]))) % 103:
        return ''
    mode, chars = start - 103, []
    for value in symbols[:-1]:
        if mode == 2 and value < 100:
            chars.append(f'{value:02d}')
        elif value < 96 and mode in (0, 1):
            chars.append(chr(value + 32))
        elif value in (99, 100, 101) and mode != {99: 2, 100: 1, 101: 0}[value]:
            mode = {99: 2, 100: 1, 101: 0}[value]
        else:
            return ''
    value = ''.join(chars)
    return value if TRACKING_TOKEN.fullmatch(value) else ''


def _code128_row(pixels):
    runs = [(black, sum(1 for _ in part)) for black, part in groupby(pixels, key=lambda v: v < 128)]
    widths = [width for _, width in runs]
    codes = set()
    for index in range(1, len(runs) - 18):
        if not runs[index][0]:
            continue
        start, width = _code128_symbol(widths[index:index + 6], 11)
        if start not in (103, 104, 105) or widths[index - 1] < 4 * width:
            continue
        symbols = []
        for position in range(index + 6, len(runs) - 7, 6):
            stop, _ = _code128_symbol(widths[position:position + 7], 13, width)
            if stop == 106 and widths[position + 7] >= 4 * width:
                value = _code128_text(start, symbols)
                if value:
                    codes.add(value)
                break
            symbol, _ = _code128_symbol(widths[position:position + 6], 11, width)
            if symbol is None or symbol > 102:
                break
            symbols.append(symbol)
    return codes


def _barcode_tracks(page):
    """Read Code 128 from raster labels using the already bundled PDF renderer."""
    from PIL import Image

    scale = min(3, 2400 / max(page.get_size()))
    with closing(page.render(scale=scale, grayscale=True)) as bitmap:
        image = bitmap.to_pil().convert('L')

    def read(plane):
        readings = defaultdict(int)
        for y in range(4, plane.height - 4, 8):
            with plane.crop((0, y, plane.width, y + 1)) as row:
                for value in _code128_row(row.tobytes()):
                    readings[value] += 1
        return {value for value, count in readings.items() if count >= 2}

    try:
        # Require repeated reads across independent raster rows. QR patterns,
        # page borders and ordinary text then cannot pass as the barcode.
        codes = read(image)
        if codes:
            return codes
        with image.transpose(Image.Transpose.ROTATE_90) as rotated:
            return read(rotated)
    finally:
        image.close()


def _file_platform(path):
    pattern = r'(?<![A-Z0-9])(' + '|'.join(PLATFORMS) + r')(?![A-Z0-9])'
    for part in (*reversed(path.parts[:-1]), path.stem):
        hits = set(re.findall(pattern, part.upper()))
        if len(hits) == 1:
            return hits.pop()
    return ''


def _text_platform(text):
    if re.search(r'\bTT\s+Order\s+ID\b', text, re.I):
        return 'TIKTOK'
    if re.search(r'\bFlash\s+Express\b', text, re.I) and ORDER_LABEL.search(text):
        return 'FLASH'
    if re.search(r'\b(?:SPX\s+Express|Shopee\s+Xpress)\b', text, re.I) and ORDER_LABEL.search(text):
        return 'SPX'
    return ''


def _quantity(textpage):
    with closing(textpage.search('Product Quantity', match_case=False)) as search:
        hit = search.get_next()
        if hit is None or search.get_next() is not None:
            return None
    start, length = hit
    x0, y0, _, y1 = textpage.get_charbox(start)
    x1 = textpage.get_charbox(start + length - 1)[2]
    field = clean(textpage.get_text_bounded(x0 - 1, y1 + 2, x1 + 48, y0 - 2))
    found = re.fullmatch(r'Product\s+Quantity\s*[:：]?\s*(\d+)', field, re.I)
    return int(found[1]) if found and int(found[1]) > 0 else None


def _waybill_page(page, textpage, text, path, number, platform, known_tracks):
    text = text.upper()
    labeled_ids = {hit for hit in ORDER_LABEL.findall(text) if hit}
    tokens = set(TRACKING_TOKEN.findall(text))
    tracking = set(TRACKING_LABEL.findall(text)) or tokens & known_tracks
    if platform == 'LAZADA':
        if not tracking:
            barcodes = _barcode_tracks(page)
            tracking = barcodes & known_tracks or barcodes
        order_ids = {v for v in labeled_ids if re.fullmatch(r'\d{12,19}', v)}
    elif platform == 'TIKTOK':
        order_ids = set(TIKTOK_ID.findall(text)) if ORDER_LABEL.search(text) else set()
    else:
        order_ids = set(SHOPEE_ID.findall(text)) if ORDER_LABEL.search(text) else set()
        # Some courier layouts sequester the tracking code in a barcode caption.
        pattern = r'PH\d{12}[A-Z0-9]' if platform == 'SPX' else r'P\d{4}[A-Z0-9]{8,10}'
        tracking = tracking or {token for token in tokens if re.fullmatch(pattern, token)}
    if len(order_ids) > 1 or len(tracking) > 1 or not (order_ids or tracking):
        return None
    return Waybill(path, number, platform, next(iter(order_ids), ''), next(iter(tracking), ''),
                   _quantity(textpage) if platform in ('SPX', 'FLASH') else None)


def _collect_waybills(folder, packing_paths, tracking_by_family, add):
    import pypdfium2 as pdfium

    files, platforms, labels = 0, set(), []
    for filename in sorted(folder.rglob('*')):
        relative = filename.relative_to(folder)
        path = relative.as_posix()
        if ('000 Output' in relative.parts or filename.suffix.lower() != '.pdf' or
                not filename.is_file() or path in packing_paths or
                not filename.resolve().is_relative_to(folder)):
            continue
        explicit = bool(WAYBILL_NAME.search(relative.stem))
        counted = False
        try:
            with pdfium.PdfDocument(filename) as document:
                if not len(document):
                    if explicit:
                        raise ValueError('The PDF has no pages.')
                    continue
                for page_number, page in enumerate(document, 1):
                    with closing(page), closing(page.get_textpage()) as textpage:
                        text = textpage.get_text_range() or ''
                        detected = _text_platform(text)
                        # Untagged PDFs stay out of the queue unless they have
                        # convincing marketplace-waybill fields.
                        if not explicit and not detected and not (
                                ORDER_LABEL.search(text) and re.search(r'\bProduct Quantity\b', text, re.I)):
                            break
                        platform = detected or _file_platform(relative)
                        if not counted:
                            files += 1
                            counted = True
                        if platform:
                            platforms.add(platform)
                            waybill = _waybill_page(page, textpage, text, path, page_number,
                                                   platform, tracking_by_family.get(sku_platform(platform), set()))
                            if waybill is not None:
                                labels.append(waybill)
                                continue
                        add('unreadable_waybill', 'review', 'Waybill needs review',
                            'This waybill page has no single verifiable order or tracking number.',
                            path=path, page=page_number, platform=platform)
        except (OSError, ValueError, pdfium.PdfiumError) as exc:
            if explicit or counted:
                if not counted:
                    files += 1
                add('unreadable_waybill', 'review', 'Waybill PDF could not be read',
                    str(exc), path=path, platform=_file_platform(relative))
    return files, platforms, labels


def _page_lookup(folder):
    """Load packing-list page text only when an issue needs a source location."""
    import pypdfium2 as pdfium

    indexes = {}

    def page_number(path, order):
        if path not in indexes:
            locations = defaultdict(list)
            filename = folder / path
            try:
                if filename.resolve().is_relative_to(folder):
                    with pdfium.PdfDocument(filename) as document:
                        for number, page in enumerate(document, 1):
                            with closing(page), closing(page.get_textpage()) as textpage:
                                text = textpage.get_text_range() or ''
                            for order_id in set(ORDER_LABEL.findall(text)) - {''}:
                                locations[order_id.upper()].append((number, set(TRACKING_LABEL.findall(text))))
            except (OSError, ValueError, pdfium.PdfiumError):
                pass
            indexes[path] = locations
        found = indexes[path].get(order.order_id.upper(), [])
        if order.tracking_id:
            exact = next((number for number, values in found if order.tracking_id in values), None)
            if exact or order.platform == 'LAZADA':
                return exact
        return found[0][0] if found else None

    return page_number


def _match_waybill(label, by_id, by_tracking, packing_orders):
    family = sku_platform(label.platform)
    ids = by_id.get((family, label.order_id), set()) if label.order_id else set()
    tracks = by_tracking.get((family, label.tracking_id), set()) if label.tracking_id else set()
    if ids and tracks:
        overlap = ids & tracks
        if len(overlap) == 1:
            return overlap.pop(), ''
        return None, 'The printed order and tracking numbers refer to different or ambiguous shipments.'
    if tracks:
        if label.order_id:
            return None, 'The tracking number matches a packing list with a different order number.'
        if len(tracks) == 1:
            return next(iter(tracks)), ''
        return None, 'More than one packing-list shipment has this tracking number.'
    if ids:
        if len(ids) > 1:
            return None, 'This order has several packing-list shipments. The matching tracking number is required.'
        key = next(iter(ids))
        source_tracks = {order.tracking_id.upper() for _, order in packing_orders[key] if order.tracking_id}
        if label.tracking_id and source_tracks:
            return key, f'Waybill tracking {label.tracking_id} differs from packing-list tracking {", ".join(sorted(source_tracks))}.'
        return key, ''
    return None, ''


def reconcile(folder, entries, batches, history, registry=None):
    """Return review evidence and individually verified links for one dated folder."""
    folder = Path(folder).resolve()
    issues = []

    def add(kind, severity, title, detail, *, path='', page=None, related_path='', related_page=None,
            order_key='', order_id='', platform='', product='', variation=''):
        issues.append(dict(kind=kind, severity=severity, title=title, detail=detail, path=path, page=page,
                           related_path=related_path, related_page=related_page, order_key=order_key,
                           order_id=order_id, platform=platform, product=product, variation=variation))

    packing_orders, by_id, by_tracking, tracks_by_family = (defaultdict(list), defaultdict(set),
                                                          defaultdict(set), defaultdict(set))
    source_page = _page_lookup(folder)
    for path, batch in batches.items():
        for order in batch.orders:
            family = sku_platform(order.platform)
            packing_orders[order.key].append((path, order))
            by_id[family, order.order_id.upper()].add(order.key)
            if order.tracking_id:
                tracking = order.tracking_id.upper()
                by_tracking[family, tracking].add(order.key)
                tracks_by_family[family].add(tracking)

    for entry in entries:
        status = entry.get('status')
        if status not in ('ERROR', 'REVIEW', 'COURIER'):
            continue
        message = entry.get('message', '')
        exact_page = PAGE_NUMBER.search(message)
        platform = entry.get('platform', '')
        order_id = ERROR_ORDER.search(message)
        hint = Order(platform, order_id[1]) if order_id else None
        page = int(exact_page[1]) if exact_page else source_page(entry['path'], hint) if hint else None
        add('packing_list_review', 'error' if status == 'ERROR' else 'review',
            {'ERROR': 'Packing list needs review', 'REVIEW': 'Changed packing list',
             'COURIER': 'Choose a courier'}[status], message, path=entry['path'],
            page=page, platform=platform, order_id=hint.order_id if hint else '')

    conflicting_sources, reported_sku = set(), set()
    for key, copies in packing_orders.items():
        path, order = copies[0]
        alternate = next(((other_path, other) for other_path, other in copies[1:]
                          if other.fingerprint() != order.fingerprint() or other.platform != order.platform
                          or (other.tracking_id and order.tracking_id and other.tracking_id != order.tracking_id)), None)
        if alternate:
            other_path, other = alternate
            conflicting_sources.add(key)
            add('conflicting_packing_lists', 'error', 'Conflicting packing-list copies',
                f'Packing lists for {order.order_id} disagree on products, quantity, courier, or tracking number.',
                path=path, page=source_page(path, order), related_path=other_path,
                related_page=source_page(other_path, other), order_key=key, order_id=order.order_id,
                platform=order.platform)
        for path, order in copies:
            for item in order.items:
                identity, _ = _identity(order.platform, replace(item, product='', variation=''), registry)
                signature = (key, item.product, item.variation)
                if identity or signature in reported_sku:
                    continue
                reported_sku.add(signature)
                add('missing_sku', 'review', 'Product has no usable source SKU',
                    f'{item.product} | {item.variation} | {item.pieces} pieces', path=path,
                    page=source_page(path, order), order_key=key, order_id=order.order_id, platform=order.platform,
                    product=item.product, variation=item.variation)

    file_count, label_platforms, labels = _collect_waybills(folder, set(batches), tracks_by_family, add)
    matched_candidates, seen_labels = defaultdict(list), set()
    for label in labels:
        signature = (label.platform, label.order_id, label.tracking_id, label.pieces)
        if signature in seen_labels:
            continue  # An identical backup or reprint of a label is the same shipment.
        seen_labels.add(signature)
        key, conflict = _match_waybill(label, by_id, by_tracking, packing_orders)
        if key:
            matched_candidates[key].append((label, conflict))
            continue
        identity = label.order_id or label.tracking_id
        if conflict:
            add('waybill_identity_conflict', 'error', 'Waybill identifiers conflict', conflict,
                path=label.path, page=label.page, order_id=label.order_id, platform=label.platform)
        elif label.platform == 'LAZADA' and not label.order_id and not tracks_by_family['LAZADA']:
            add('unverified_waybill', 'review', 'Waybill cannot be linked by tracking',
                f'Tracking {identity} needs a packing list with a matching tracking number.',
                path=label.path, page=label.page, platform=label.platform)
        else:
            add('missing_packing_list', 'error', 'Waybill has no matching packing list',
                f'{label.platform} waybill {identity} has no matching readable packing list in this date.',
                path=label.path, page=label.page, order_id=label.order_id, platform=label.platform)

    verified, suspect_keys = {}, set()
    for key, copies in matched_candidates.items():
        labels_by_identity = {(label.platform, label.tracking_id) for label, _ in copies if label.tracking_id}
        label_piece_counts = {label.pieces for label, _ in copies if label.pieces is not None}
        label, conflict = max(copies, key=lambda pair: (pair[0].pieces is not None, bool(pair[0].tracking_id)))
        source_path, order = next(((p, o) for p, o in packing_orders[key] if o.platform == label.platform),
                                  packing_orders[key][0])

        def discrepancy(kind, title, detail):
            suspect_keys.add(key)
            add(kind, 'error', title, detail, path=label.path, page=label.page, related_path=source_path,
                related_page=source_page(source_path, order), order_key=key, order_id=order.order_id,
                platform=label.platform)

        if len(labels_by_identity) > 1 or len(label_piece_counts) > 1 or len({b.platform for b, _ in copies}) > 1:
            discrepancy('conflicting_waybills', 'Conflicting waybill copies',
                        f'Waybills for {order.order_id} disagree on courier, tracking number, or quantity.')
            continue
        conflict = conflict or next((reason for _, reason in copies if reason), '')
        if conflict:
            discrepancy('waybill_tracking_mismatch', 'Waybill tracking does not match', conflict)
        if order.platform != label.platform and order.platform in ('SPX', 'FLASH'):
            discrepancy('wrong_courier', 'Waybill and packing-list couriers differ',
                        f'Order {order.order_id} is assigned to {order.platform}, but its waybill is {label.platform}.')
        if label.pieces is not None and label.pieces != order.pieces:
            discrepancy('piece_count_mismatch', 'Waybill piece count differs',
                        f'Order {order.order_id}: waybill {label.pieces} pieces, packing list {order.pieces}.')
        if key not in suspect_keys and key not in conflicting_sources:
            tracking = label.tracking_id or next((copy.tracking_id for copy, _ in copies if copy.tracking_id), '')
            verified[key] = {'path': label.path, 'page': label.page, 'tracking_id': tracking,
                             'platform': label.platform, 'pieces': label.pieces}

    for key, copies in packing_orders.items():
        if key in matched_candidates:
            continue
        for path, order in copies:
            family_visible = any(sku_platform(platform) == sku_platform(order.platform) for platform in label_platforms)
            if family_visible:
                ship = f'{order.order_id} / {order.tracking_id}' if order.tracking_id else order.order_id
                add('missing_waybill', 'review', 'Packing-list shipment has no verified waybill',
                    f'No waybill in this date verified {ship}.', path=path, page=source_page(path, order),
                    order_key=key, order_id=order.order_id, platform=order.platform)
                break

    printed = defaultdict(list)
    for name, output in history.get('outputs', {}).items():
        if output.get('status') == 'superseded':
            continue
        relative = Path('000 Output') / name
        saved = folder / relative
        if not saved.resolve().is_relative_to(folder / '000 Output') or not saved.is_file():
            continue
        for original, fingerprint in output.get('order_fingerprints', {}).items():
            if original not in output.get('superseded_orders', []):
                printed[output_key(output, original)].append((relative.as_posix(), fingerprint, output.get('group')))

    covered_shipments = 0
    for key, copies in packing_orders.items():
        path, order = copies[0]
        valid = [file for file, fingerprint, group in printed[key]
                 if any(fingerprint == current.fingerprint() and group in _output_groups(current) for _, current in copies)]
        covered_shipments += bool(valid)
        wrong = next(((file, group) for file, _, group in printed[key]
                      if group in ('SPX', 'FLASH') and order.platform in ('SPX', 'FLASH') and group != order.platform), None)
        if wrong:
            file, group = wrong
            add('wrong_output_courier', 'review', 'Earlier checklist uses a different courier',
                f'Order {order.order_id} is assigned to {order.platform}; the earlier checklist is {group}.',
                path=path, page=source_page(path, order), related_path=file, order_key=key,
                order_id=order.order_id, platform=order.platform)
        elif printed[key] and not valid:
            add('changed_output_coverage', 'review', 'Earlier checklist differs from the current packing list',
                f'Order {order.order_id} has an earlier checklist with different source details.', path=path,
                page=source_page(path, order), related_path=printed[key][0][0], order_key=key,
                order_id=order.order_id, platform=order.platform)

    return {'issues': issues, 'waybills': verified,
            'counts': {'packing_shipments': len(packing_orders), 'waybill_shipments': len({s[:3] for s in seen_labels}),
                       'matched_shipments': len(verified), 'waybill_files': file_count,
                       'covered_shipments': covered_shipments,
                       'errors': sum(row['severity'] == 'error' for row in issues),
                       'reviews': sum(row['severity'] == 'review' for row in issues)}}


def _output_groups(order):
    if order.platform in ('LAZADA', 'TIKTOK'):
        return (order.platform, 'LAZADA_TIKTOK')  # Older releases could export each separately.
    return (order.platform,)
