"""TikTok source tracking survives extraction, naming, packing and audit history."""
from dataclasses import replace
from pathlib import Path
import json
import sys
import tempfile
import unittest

from docx import Document
from reportlab.pdfgen import canvas

APP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP / 'src'))
import engine
import names
from documents import build_document
from extractors import Batch, Item, Order, PackingError, parse_pdf, tiktok_tracking


class TikTokTrackingTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=APP / 'qa')
        self.root = Path(self.temp.name)
        self.folder = self.root / '20261114'
        self.folder.mkdir()
        self.catalog = self.root / 'ProductNames.json'

    def tearDown(self):
        self.temp.cleanup()

    def source(self, tracking='JT0027423862222'):
        path = self.folder / 'tiktok.pdf'
        c = canvas.Canvas(str(path))
        for y, text in [(800, 'Packing List'), (780, 'Order ID: 587176922757825966'),
                        (630, 'Qty Total: 2'), (610, 'Order ID: 587176922757825966')]:
            c.drawString(30, y, text)
        if tracking is not None:
            c.drawString(30, 750, 'Tracking number:' + tracking)
        for x, text in [(30, 'Product Name'), (300, 'SKU'), (380, 'Seller SKU'), (520, 'Qty')]:
            c.drawString(x, 710, text)
        for x, text in [(30, 'Source product'), (300, '1L'), (380, 'SOAP-1L'), (520, '2')]:
            c.drawString(x, 680, text)
        c.save()
        return path

    def test_label_spellings_and_whitespace(self):
        for label in ('Tracking number', 'TRACKING NUMBER', 'Tracking ID', 'Tracking No.', 'Tracking No'):
            for colon in (':', '\uff1a'):
                with self.subTest(label=label, colon=colon):
                    self.assertEqual(tiktok_tracking(f' {label} {colon} jt-00123 \r\nProduct Name', '123'), 'JT-00123')

    def test_unsafe_or_conflicting_values_require_review(self):
        for value in ('', '---', 'JT 123', 'JT/123', 'JT123\nTracking number:JT456',
                      'JT123\nTracking number:JT123'):
            with self.subTest(value=value), self.assertRaisesRegex(PackingError, 'TikTok Tracking Number'):
                tiktok_tracking('Tracking number:' + value, '123')
        with self.assertRaisesRegex(PackingError, 'TikTok Tracking Number'):
            tiktok_tracking('Tracking number JT123', '123')

    def test_parsed_tracking_keeps_keys_fingerprints_and_names(self):
        batch = parse_pdf(self.source())
        order = batch.orders[0]
        self.assertEqual(order.tracking_id, 'JT0027423862222')
        self.assertEqual(order.key, 'TIKTOK:587176922757825966')
        legacy = replace(order, tracking_id='')
        self.assertEqual(order.fingerprint(), legacy.fingerprint())
        self.assertEqual(batch.pieces, 2)
        catalog = names.encounter(self.catalog, [batch])
        shown = names.apply_names([batch], catalog)[0]
        self.assertEqual(shown.orders[0].tracking_id, order.tracking_id)
        self.assertEqual(batch.to_dict()['orders'][0]['tracking_id'], order.tracking_id)

    def test_old_source_without_tracking_still_works(self):
        batch = parse_pdf(self.source(None))
        self.assertEqual(batch.orders[0].tracking_id, '')
        path = self.root / 'old.docx'
        build_document([batch], batch.group, '20261114', path)
        self.assertNotIn('Tracking Number:', Document(path).tables[0].cell(0, 0).text)

    def test_bad_tracking_source_is_a_recognized_error(self):
        with self.assertRaisesRegex(PackingError, 'TikTok Tracking Number') as caught:
            parse_pdf(self.source('---'))
        self.assertEqual(caught.exception.platform, 'TIKTOK')

    def test_combined_headers_keep_tracking_and_quantity_summary(self):
        batch = parse_pdf(self.source())
        lazada = Batch('lazada.pdf', 'LAZADA', 'hash', [
            Order('LAZADA', '123456', [Item('Source product', '1L, SOAP-1L', 3)], tracking_id='LAZ123')])
        path = self.root / 'combined.docx'
        build_document([lazada, batch], batch.group, '20261114', path)
        doc = Document(path)
        for table, label, tracking in zip(doc.tables[:2], ('Order Number: 123456', 'Order ID: 587176922757825966'),
                                          ('LAZ123', 'JT0027423862222')):
            header = table.cell(0, 0).text
            self.assertEqual(header.count(label), 1)
            self.assertIn('\tEmployee:__________________\tNumber __________\tTime __________', header)
            self.assertTrue(header.endswith('\nTracking Number: ' + tracking))
            self.assertTrue(table.cell(0, 0).paragraphs[0].paragraph_format.keep_with_next)
            self.assertEqual(len(table.columns), 4)
        self.assertEqual(doc.tables[-1].rows[-1].cells[3].text, '5')
        self.assertNotIn('Tracking Number:', '\n'.join(c.text for r in doc.tables[-1].rows for c in r.cells))

    def test_history_and_repeat_skip_remain_compatible(self):
        self.source()
        def layout(paths, export_pdf=False):
            for path in paths:
                c = canvas.Canvas(str(path.with_suffix('.pdf')))
                c.drawString(30, 800, 'Audit test only')
                c.save()
            return [{'path': str(p), 'pages': 1} for p in paths]
        scan = engine.scan(self.folder, self.catalog)
        selected = [{'path': e['path'], 'sha256': e['sha256']} for e in scan['entries']]
        result = engine.generate(self.folder, selected, catalog_path=self.catalog, verifier=layout, output_format='pdf')
        history_path = self.folder / '000 Output' / engine.HISTORY
        history = json.loads(history_path.read_text(encoding='utf-8'))
        output = history['outputs'][result['outputs'][0]['filename']]
        key = 'TIKTOK:587176922757825966'
        self.assertEqual(output['order_snapshots'][key]['tracking_id'], 'JT0027423862222')
        self.assertEqual(output['display_order_snapshots'][key]['tracking_id'], 'JT0027423862222')
        # Simulate immutable history written before tracking was supported.
        output['order_snapshots'][key].pop('tracking_id')
        output['display_order_snapshots'][key].pop('tracking_id')
        engine.atomic_json(history_path, history)
        before = history_path.read_bytes()
        self.assertEqual(engine.scan(self.folder, self.catalog)['entries'][0]['status'], 'DONE')
        warning = engine.generate(self.folder, selected, catalog_path=self.catalog, verifier=layout, output_format='pdf')
        self.assertEqual(warning['repeat_count'], 1)
        skipped = engine.generate(self.folder, selected, catalog_path=self.catalog, verifier=layout, output_format='pdf',
                                  repeat_confirmation=warning['repeat_token'], repeat_action='skip')
        self.assertEqual(skipped['outputs'], [])
        self.assertEqual(before, history_path.read_bytes())


if __name__ == '__main__':
    unittest.main(verbosity=2)
