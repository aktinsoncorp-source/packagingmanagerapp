import sys
import tempfile
import unittest
from pathlib import Path

from reportlab.pdfgen import canvas

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from extractors import Batch, Item, Order
from reconciliation import CODE128, reconcile


def text_pdf(path, lines):
    path.parent.mkdir(exist_ok=True, parents=True)
    pdf = canvas.Canvas(str(path), pagesize=(298, 420))
    for index, line in enumerate(lines):
        pdf.drawString(20, 380 - index * 19, line)
    pdf.save()


def barcode_pdf(path, payloads, checksum_offset=0):
    path.parent.mkdir(exist_ok=True, parents=True)
    widths = {value: pattern for pattern, value in CODE128.items()}
    pdf = canvas.Canvas(str(path), pagesize=(298, 210))
    for payload in payloads:
        data = [int(payload[i:i + 2]) for i in range(0, len(payload), 2)]
        checksum = (105 + sum((i + 1) * value for i, value in enumerate(data)) + checksum_offset) % 103
        x = 32
        for code in [105, *data, checksum, 106]:
            for index, digit in enumerate(widths[code]):
                width = int(digit) * 1.35
                if index % 2 == 0:
                    pdf.rect(x, 100, width, 30, stroke=0, fill=1)
                x += width
        pdf.showPage()
    pdf.save()


class ReconciliationTests(unittest.TestCase):
    def setUp(self):
        self.work = tempfile.TemporaryDirectory()
        self.addCleanup(self.work.cleanup)
        self.day = Path(self.work.name) / '20261123'
        self.day.mkdir()
        self.batches = {}

    def packing(self, platform, oid, pieces=2, tracking='', suffix='1'):
        relative = f'{platform}/{platform}-PL-{suffix}.pdf'
        path = self.day / relative
        text_pdf(path, [f'Order ID: {oid}', f'Tracking ID: {tracking}', 'Sample product'])
        order = Order(platform, oid, [Item('Sample product', 'Large', pieces, seller_sku='TEST-SKU')],
                      tracking_id=tracking)
        self.batches[relative] = Batch(str(path), platform, 'example-hash', [order])
        return order

    def waybill(self, carrier, oid, tracking, qty, suffix='1'):
        text_pdf(self.day / f'{carrier}/{carrier}-WB-{suffix}.pdf',
                 [f'Order ID: {oid}', f'Tracking ID: {tracking}', f'Product Quantity: {qty}'])

    def review(self, history=None):
        return reconcile(self.day, [], self.batches, history or {})

    def test_historic_folder_without_waybill_does_not_flag_orders(self):
        self.packing('SPX', '261123ABCDE123')
        result = self.review()
        self.assertEqual(result['issues'], [])
        self.assertEqual(result['counts']['packing_shipments'], 1)
        self.assertEqual(result['counts']['waybill_files'], 0)

    def test_identical_waybills_and_packing_copies_count_once(self):
        order = self.packing('SPX', '261123ABCDE123')
        self.packing('SPX', order.order_id, suffix='2')
        self.waybill('SPX', order.order_id, 'PH268806258149Q', 2)
        self.waybill('SPX', order.order_id, 'PH268806258149Q', 2, suffix='2')
        result = self.review()
        self.assertEqual(result['issues'], [])
        self.assertEqual(result['counts']['matched_shipments'], 1)
        self.assertEqual(result['counts']['waybill_shipments'], 1)
        self.assertEqual(result['waybills'][order.key]['tracking_id'], 'PH268806258149Q')

    def test_missing_lists_and_wrong_courier_quantity_keep_pdf_positions(self):
        order = self.packing('SPX', '261123ABCDE123')
        missing_label = self.packing('SPX', '261123ABCDE124', suffix='2')
        self.waybill('FLASH', order.order_id, 'P1223PCYQ83AJ', 4)
        self.waybill('SPX', '261123ABCDE125', 'PH268806258149Q', 1)
        result = self.review()
        issues = {issue['kind']: issue for issue in result['issues']}
        self.assertEqual(result['counts']['matched_shipments'], 0)
        self.assertEqual(issues['wrong_courier']['page'], 1)
        self.assertEqual(issues['wrong_courier']['related_page'], 1)
        self.assertEqual(issues['piece_count_mismatch']['order_key'], order.key)
        self.assertEqual(issues['missing_packing_list']['order_id'], '261123ABCDE125')
        self.assertEqual(issues['missing_waybill']['order_key'], missing_label.key)

    def test_image_only_lazada_split_is_verified_per_tracking_number(self):
        first = self.packing('LAZADA', '2205541123456', tracking='820173990675')
        second = self.packing('LAZADA', first.order_id, tracking='820173990678', suffix='2')
        barcode_pdf(self.day / 'LAZADA/LAZADA-WB-1.pdf', [first.tracking_id, second.tracking_id])
        result = self.review()
        self.assertEqual(result['issues'], [])
        self.assertEqual(result['counts']['matched_shipments'], 2)
        self.assertEqual(result['waybills'][first.key]['page'], 1)
        self.assertEqual(result['waybills'][second.key]['page'], 2)

    def test_corrupt_waybill_barcode_does_not_verify_the_packing_list(self):
        order = self.packing('LAZADA', '2205541123456', tracking='820173990675')
        barcode_pdf(self.day / 'LAZADA/LAZADA-WB-1.pdf', [order.tracking_id], checksum_offset=1)
        result = self.review()
        self.assertEqual(result['counts']['matched_shipments'], 0)
        self.assertEqual({i['kind'] for i in result['issues']}, {'unreadable_waybill', 'missing_waybill'})
        self.assertEqual(result['issues'][0]['page'], 1)

    def test_conflicting_packing_list_copies_are_not_verified(self):
        order = self.packing('SPX', '261123ABCDE123')
        self.packing('SPX', order.order_id, pieces=3, suffix='2')
        self.waybill('SPX', order.order_id, 'PH268806258149Q', 2)
        result = self.review()
        self.assertEqual(result['counts']['matched_shipments'], 0)
        self.assertEqual(result['issues'][0]['kind'], 'conflicting_packing_lists')
        self.assertEqual(result['issues'][0]['related_path'], 'SPX/SPX-PL-2.pdf')

    def test_earlier_output_courier_differs_from_current_list(self):
        order = self.packing('SPX', '261123ABCDE123')
        text_pdf(self.day / '000 Output/FLASH_Packing_Checklist.pdf', [order.order_id])
        history = {'outputs': {'FLASH_Packing_Checklist.pdf': {
            'group': 'FLASH', 'order_fingerprints': {order.key: order.fingerprint()}, 'status': 'active'}}}
        result = self.review(history)
        self.assertEqual(result['counts']['covered_shipments'], 0)
        self.assertEqual(result['issues'][0]['kind'], 'wrong_output_courier')
        self.assertEqual(result['issues'][0]['related_path'], '000 Output/FLASH_Packing_Checklist.pdf')


if __name__ == '__main__':
    unittest.main()
