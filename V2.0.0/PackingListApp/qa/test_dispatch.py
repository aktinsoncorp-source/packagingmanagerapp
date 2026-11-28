import json
from dataclasses import asdict
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))

import dispatch
import engine
from extractors import Batch, Item, Order, PackingError, file_hash


class DispatchCloseoutTests(TestCase):
    def setUp(self):
        self.scratch = TemporaryDirectory()
        self.addCleanup(self.scratch.cleanup)
        self.folder = Path(self.scratch.name) / '20261128'
        self.source = self.folder / 'SPX-PL.pdf'
        self.output = self.folder / '000 Output' / 'SPX_Packing_Checklist_2026-11-28_1.pdf'
        self.output.parent.mkdir(parents=True)
        self.source.write_bytes(b'packing list')
        self.output.write_bytes(b'checklist')
        self.orders = [Order('SPX', 'PACKED1', [Item('First product', 'Size A', 3)]),
                       Order('SPX', 'NEW0001', [Item('Second product', 'Size B', 1)])]
        self.covered = self.orders[0].fingerprint()
        self.record = self.output.parent / dispatch.DISPATCH
        mock = patch.object(engine, 'scan_internal', side_effect=self.day_scan)
        self.scan = mock.start()
        self.addCleanup(mock.stop)
        self.addCleanup(dispatch._scan.cache_clear)

    def day_scan(self, folder, registry):
        path = self.source.name
        order = self.orders[0]
        history = {'orders': {order.key: {'fingerprint': self.covered, 'order': asdict(order),
                    'output': self.output.name}}, 'outputs': {self.output.name: {'status': 'active',
                    'order_fingerprints': {order.key: self.covered}}}}
        batch = Batch(str(self.source), 'SPX', file_hash(self.source), self.orders)
        return [{'path': path, 'status': 'READY'}], {path: batch}, history

    def queue(self):
        return dispatch.handle(self.folder, {'action': 'dispatch_read'})

    def apply(self, command, keys, before=None):
        before = before or self.queue()
        fields = ('key', 'revision', 'sha256', 'packing_signature')
        selected = [{field: row[field] for field in fields} for row in before['rows'] if row['order_id'] in keys]
        return dispatch.handle(self.folder, {'action': 'dispatch_update', 'command': command, 'parcels': selected})

    def test_printed_parcel_is_to_pack_until_packing_is_recorded(self):
        view = self.queue()
        self.assertEqual(view['counts']['to_pack'], 2)
        self.assertEqual(view['rows'][0]['checklist'], 'ready')
        self.assertEqual(view['rows'][1]['checklist'], 'missing')
        self.assertFalse(self.record.exists())
        with self.assertRaisesRegex(PackingError, 'current checklist'):
            self.apply('pack', ['PACKED1', 'NEW0001'], view)
        self.assertFalse(self.record.exists())

    def test_manual_handoff_set_aside_and_evidence_cross_reload(self):
        self.apply('pack', ['PACKED1'])
        self.apply('pending', ['PACKED1'])
        self.apply('set_aside', ['PACKED1'])
        view = self.queue()
        self.assertEqual(view['counts']['set_aside'], 1)
        self.assertEqual(view['counts']['evidence_pending'], 1)
        with self.assertRaisesRegex(PackingError, 'Handoff requires'):
            self.apply('hand_off', ['PACKED1'], view)
        self.apply('return_to_queue', ['PACKED1'])
        self.apply('pack', ['PACKED1'])
        self.apply('hand_off', ['PACKED1'])
        self.apply('saved', ['PACKED1'])
        record = json.loads(self.record.read_text(encoding='utf-8'))['parcels']['SHOPEE:PACKED1']
        self.assertEqual((record['status'], record['evidence']), ('handed_off', 'saved'))
        self.assertEqual(self.scan.call_count, 1)
        self.assertFalse((self.output.parent / engine.HISTORY).exists())

    def test_changed_packing_content_must_be_rechecked_before_handoff(self):
        stale = self.apply('pack', ['PACKED1'])
        self.orders[0].items[0].pieces = 5
        self.source.write_bytes(b'updated packing list')
        self.covered = self.orders[0].fingerprint()
        with self.assertRaisesRegex(PackingError, 'changed'):
            self.apply('hand_off', ['PACKED1'], stale)
        self.assertEqual(self.queue()['counts']['recheck'], 1)
        with self.assertRaisesRegex(PackingError, 'current checklist'):
            self.apply('hand_off', ['PACKED1'])
        self.apply('pack', ['PACKED1'])
        self.assertEqual(self.apply('hand_off', ['PACKED1'])['counts']['handed_off'], 1)

    def test_a_stale_window_cannot_overwrite_a_newer_status(self):
        stale = self.queue()
        self.apply('set_aside', ['PACKED1'])
        with self.assertRaisesRegex(PackingError, 'changed'):
            self.apply('pack', ['PACKED1'], stale)
        self.assertEqual(self.queue()['counts']['set_aside'], 1)

    def test_changed_sku_requires_recheck_even_with_the_same_printed_description(self):
        self.apply('pack', ['PACKED1'])
        self.orders[0].items[0].seller_sku = 'UPDATED-SKU'
        self.source.write_bytes(b'packing list with corrected SKU')
        self.assertEqual(self.orders[0].fingerprint(), self.covered)
        self.assertEqual(self.queue()['counts']['recheck'], 1)

    def test_partial_revision_makes_only_the_matching_checklist_available(self):
        entries, batches, history = self.day_scan(self.folder, None)
        entries[0]['status'] = 'REVIEW'
        remaining = self.orders[1]
        earlier = 'FLASH_Packing_Checklist_2026-11-28_1.pdf'
        (self.output.parent / earlier).write_bytes(b'earlier checklist')
        fingerprint = remaining.fingerprint()
        history['orders'][remaining.key] = {'fingerprint': fingerprint, 'output': earlier,
                                            'order': {**asdict(remaining), 'platform': 'FLASH'}}
        history['outputs'][earlier] = {'status': 'active', 'order_fingerprints': {remaining.key: fingerprint}}
        self.scan.side_effect = None
        self.scan.return_value = entries, batches, history
        view = self.queue()
        self.assertEqual([row['checklist'] for row in view['rows']], ['ready', 'review'])
        with self.assertRaisesRegex(PackingError, 'current checklist'):
            self.apply('pack', ['NEW0001'], view)
        self.assertEqual(self.apply('pack', ['PACKED1'], view)['counts']['packed'], 1)

    def test_missing_sources_do_not_erase_recorded_packing_status(self):
        self.apply('pack', ['PACKED1'])
        self.source.unlink()
        self.output.unlink()
        self.scan.side_effect = None
        self.scan.return_value = ([], {}, {'orders': {}, 'outputs': {}})
        view = self.queue()
        self.assertEqual(len(view['rows']), 1)
        self.assertEqual(view['rows'][0]['checklist'], 'unavailable')
        self.assertEqual(view['counts']['recheck'], 1)
