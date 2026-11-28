"""Dated packing and handoff records for the desktop closeout screen."""

from collections import Counter
from contextlib import nullcontext
from dataclasses import asdict
from datetime import datetime
from functools import lru_cache
import hashlib
from pathlib import Path
import json

import engine
from extractors import PackingError, clean, file_hash, normalize_sku
from lazada_history import is_legacy, legacy_key, prior_orders
from sku_registry import load_registry


DISPATCH = engine.INTERNAL + '/Dispatch_Closeout.json'
PACKING_STATES = ('to_pack', 'packed', 'set_aside', 'handed_off')
EVIDENCE_STATES = ('not_tracked', 'pending', 'saved')
PACKING_ACTIONS = ('pack', 'set_aside', 'return_to_queue', 'hand_off')
DEFAULT = {'status': 'to_pack', 'evidence': 'not_tracked', 'revision': 0, 'updated_at': ''}


def _load(path):
    if not path.exists():
        return {'schema': 1, 'parcels': {}}
    try:
        result = json.loads(path.read_text(encoding='utf-8'))
        if result['schema'] != 1 or not isinstance(result['parcels'], dict):
            raise ValueError('invalid format')
        for key, item in result['parcels'].items():
            if (item['status'] not in PACKING_STATES or item['evidence'] not in EVIDENCE_STATES
                    or type(item['revision']) is not int or item['revision'] < 1
                    or not isinstance(item['updated_at'], str) or not isinstance(item['order'], dict)
                    or item['order']['key'] != key):
                raise ValueError('invalid parcel record')
        return result
    except (OSError, ValueError, TypeError, KeyError) as exc:
        raise PackingError('Cannot read Dispatch_Closeout.json. Review the saved file before changing dispatch status.') from exc


def _scan_inputs(folder, catalog_path):
    out = folder / '000 Output'
    sources = (p for p in folder.rglob('*') if p.is_file() and p.suffix.lower() == '.pdf'
               and '000 Output' not in p.relative_to(folder).parts)
    outputs = (p for p in out.iterdir() if p.is_file() and p.suffix.lower() in ('.pdf', '.docx')) if out.exists() else ()
    records = (out / engine.HISTORY, out / engine.LOG, out / engine.COURIERS)
    catalog_files = (catalog_path.with_name('SkuCatalog.json'),) if catalog_path is not None else ()
    paths = [*sources, *outputs, *records, *catalog_files]
    stamps = []
    for path in sorted(paths):
        try:
            stat = path.stat()
        except FileNotFoundError:
            continue
        stamps.append((path, stat.st_size, stat.st_mtime_ns))
    return tuple(stamps)


@lru_cache(maxsize=2)
def _scan(folder, catalog_path, input_stamps):
    """Reuse one open day's scan for status clicks until a source or history changes."""
    registry = load_registry(catalog_path) if catalog_path is not None else None
    return (*engine.scan_internal(folder, registry), registry)


def _packing_signature(fingerprint, platform, tracking_id, items):
    # History fingerprints identify product text and quantities. Dispatch also
    # depends on the physical SKU and label when a checklist is revised.
    sku_lines = sorted((clean(item['product']), clean(item['variation']), item['pieces'],
                        normalize_sku(item.get('seller_sku')), normalize_sku(item.get('platform_sku')))
                       for item in items)
    data = json.dumps([fingerprint, platform, tracking_id, sku_lines], ensure_ascii=False)
    return hashlib.sha256(data.encode('utf-8')).hexdigest()


def _queue(folder, entries, batches, history, registry, parcels):
    rows = {}
    coverage = engine.available_order_outputs(folder, history)
    previous_orders = prior_orders(history)
    status_by_path = {entry['path']: entry['status'] for entry in entries}
    preferred = {'DONE': 0, 'READY': 1, 'DUPLICATE': 2, 'MISSING': 3}
    sources = sorted(batches, key=lambda path: preferred.get(status_by_path[path], 4))
    for path in sources:
        batch = batches[path]
        for order in batch.orders:
            if order.key in rows:
                continue
            fingerprint = order.fingerprint()
            prior = previous_orders.get(order.key)
            changed = prior and engine.revised_order_fields(prior, order, registry)
            covered = bool(prior and prior.get('output') in coverage.get((order.key, fingerprint), ()))
            status = status_by_path[path]
            # A source can still show REVIEW after only some orders were
            # revised. Check the active checklist and differences for this parcel.
            if status in ('ERROR', 'COURIER') or changed or (status == 'REVIEW' and not covered):
                checklist = 'review'
            else:
                checklist = 'ready' if covered else 'missing'
            rows[order.key] = {'key': order.key, 'order_id': order.order_id, 'tracking_id': order.tracking_id,
                               'platform': order.platform, 'pieces': order.pieces, 'source': path,
                               'sha256': batch.sha256, 'packing_signature': _packing_signature(
                                   fingerprint, order.platform, order.tracking_id, [asdict(item) for item in order.items]),
                               'checklist': checklist}

    # A still-available checklist also belongs in closeout after its source was archived.
    existing_lazada = {legacy_key(key) for key in rows if key.startswith('LAZADA:') and not is_legacy(key)}
    for key, record in previous_orders.items():
        if key in rows or is_legacy(key) and key in existing_lazada:
            continue
        fingerprint = record['fingerprint']
        if not coverage.get((key, fingerprint)):
            continue
        order = record['order']
        tracking = key.split(':TRACKING:', 1)[1] if ':TRACKING:' in key else order.get('tracking_id', '')
        rows[key] = {'key': key, 'order_id': order['order_id'], 'tracking_id': tracking,
                     'platform': order['platform'], 'pieces': sum(item['pieces'] for item in order['items']),
                     'source': '', 'sha256': '', 'packing_signature': _packing_signature(
                         fingerprint, order['platform'], tracking, order['items']), 'checklist': 'ready'}

    # Manual packing and handoff records remain visible after a source/output disappears.
    for key, entry in parcels.items():
        if key not in rows:
            rows[key] = {**entry['order'], 'source': '', 'sha256': '', 'packing_signature': '',
                         'checklist': 'unavailable'}

    for key, row in rows.items():
        state = parcels.get(key, DEFAULT)
        row.update((field, state[field]) for field in DEFAULT)
        row['recheck'] = row['status'] == 'packed' and (
            row['checklist'] != 'ready' or state.get('packed_for') != row['packing_signature'])
    return rows


def _view(folder, rows):
    count = Counter(row['status'] for row in rows.values())
    counts = {status: count[status] for status in PACKING_STATES}
    counts['evidence_pending'] = sum(row['evidence'] == 'pending' for row in rows.values())
    counts['recheck'] = sum(row['recheck'] for row in rows.values())
    return {'ok': True, 'date': folder.name, 'rows': list(rows.values()), 'counts': counts}


def _apply(current, row, action):
    state = dict(current)
    if action in EVIDENCE_STATES:
        state['evidence'] = action
    elif action == 'pack':
        if row['checklist'] != 'ready' or current['status'] not in ('to_pack', 'packed'):
            raise PackingError('Mark packed requires a current checklist and a parcel in the packing queue.')
        state['status'] = 'packed'
        state['packed_for'] = row['packing_signature']
    elif action == 'hand_off':
        if current['status'] != 'packed' or row['recheck']:
            raise PackingError('Handoff requires a packed parcel checked against its current checklist.')
        state['status'] = 'handed_off'
    elif action == 'set_aside':
        if current['status'] == 'handed_off':
            raise PackingError('This parcel is recorded as handed off. Review its status before setting it aside.')
        state['status'] = 'set_aside'
    elif action == 'return_to_queue':
        state['status'] = 'to_pack'
        state.pop('packed_for', None)
    return state


def _update(folder, path, data, rows, request):
    selected = request.get('parcels')
    command = request.get('command')
    if command not in (*PACKING_ACTIONS, *EVIDENCE_STATES) or not isinstance(selected, list) or not selected:
        raise PackingError('Choose parcels and a dispatch action.')
    validated_sources = {}
    seen = set()
    changed = False
    for saved in selected:
        key = saved.get('key') if isinstance(saved, dict) else None
        if not isinstance(key, str) or key in seen:
            raise PackingError('Choose each dispatch parcel once.')
        seen.add(key)
        row = rows.get(key)
        if row is None or any(saved.get(field) != row[field] for field in ('revision', 'sha256', 'packing_signature')):
            raise PackingError('Parcel details or status changed. Refresh dispatch closeout before trying again.')
        if command in ('pack', 'hand_off') and row['source']:
            source = engine.safe_child(folder, row['source'])
            if source not in validated_sources:
                validated_sources[source] = file_hash(source) if source.is_file() else None
            if validated_sources[source] != row['sha256']:
                raise PackingError('A source PDF changed. Refresh dispatch closeout before trying again.')
        current = data['parcels'].get(key, DEFAULT)
        state = _apply(current, row, command)
        if state == current:
            continue
        state['order'] = {field: row[field] for field in ('key', 'order_id', 'platform', 'tracking_id', 'pieces')}
        state['revision'] += 1
        state['updated_at'] = datetime.now().astimezone().isoformat(timespec='seconds')
        data['parcels'][key] = state
        changed = True
    if changed:
        engine.atomic_json(path, data)


def handle(folder, request, catalog_path=None):
    updating = request['action'] == 'dispatch_update'
    out = folder / '000 Output'
    if updating and not folder.is_dir():
        raise PackingError('The selected date folder is unavailable.')
    with (engine.folder_lock(folder) if updating or out.exists() else nullcontext(out)):
        engine.recover(out)
        path = engine.safe_child(out, DISPATCH)
        data = _load(path)
        entries, batches, history, registry = _scan(folder, catalog_path, _scan_inputs(folder, catalog_path))
        rows = _queue(folder, entries, batches, history, registry, data['parcels'])
        if updating:
            _update(folder, path, data, rows, request)
            rows = _queue(folder, entries, batches, history, registry, data['parcels'])
        return _view(folder, rows)
