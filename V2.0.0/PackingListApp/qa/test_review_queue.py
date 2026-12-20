"""The source locator follows order IDs without guessing nearby IDs or paths."""
from pathlib import Path
import sys
import tempfile
import unittest

import pypdfium2
from reportlab.pdfgen import canvas

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from review_queue import locate_page, review_issues, source_pdf


class ReviewQueueTests(unittest.TestCase):
    def test_preview_finds_the_page_containing_the_exact_order(self):
        with tempfile.TemporaryDirectory() as tmp:
            file = Path(tmp) / 'sample.pdf'
            document = canvas.Canvas(str(file))
            document.drawString(72, 700, 'Order ID: 261128ABC12345X')
            document.showPage()
            document.drawString(72, 700, 'Order ID: 261128ABC12345')
            document.save()
            with pypdfium2.PdfDocument(file) as pdf:
                self.assertEqual(locate_page(pdf, '261128ABC12345'), 2)
                self.assertIsNone(locate_page(pdf, '261128ABC123'))

    def test_review_carries_parser_page_and_source_order(self):
        folder = Path.cwd()
        entries = [{'path': 'LAZADA/broken.pdf', 'status': 'ERROR',
                    'message': 'Page 11: expected one Lazada Order Number.', 'platform': 'LAZADA'}]
        source = [{'reasons': ['missing_sku'], 'sources': [{'path': str(folder / 'SPX/packing.pdf'),
                   'product': 'MENTHOL CRYSTAL', 'variation': '100 G', 'order_id': '261128ABC12345'}]}]
        issues = review_issues(folder, entries, {'issues': []}, source)
        self.assertEqual([(i['kind'], i['path']) for i in issues],
                         [('packing_file', 'LAZADA/broken.pdf'), ('missing_sku', 'SPX/packing.pdf')])
        self.assertEqual(issues[0]['page'], 11)
        self.assertEqual(issues[1]['order_id'], '261128ABC12345')
        self.assertIsNone(source_pdf(folder, '../other.pdf'))


if __name__ == '__main__':
    unittest.main()
