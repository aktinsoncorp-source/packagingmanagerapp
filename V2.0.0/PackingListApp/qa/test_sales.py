"""Sales reports must reconcile, deduplicate and leave packing state unchanged."""
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

APP = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP / 'src'))
import engine
import sales
from extractors import Batch, Item, Order, PackingError, file_hash
from openpyxl import load_workbook
from test_regeneration import layout


class SalesTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(dir=APP / 'qa')
        self.folder = Path(self.temp.name) / '20261003'
        self.folder.mkdir()
        self.catalog = Path(self.temp.name) / 'names.json'
        self.batches = {}
        self.parser = patch.object(engine, 'parse_pdf', side_effect=lambda path, **kwargs: self.batches[Path(path).name])
        self.parser.start()

    def tearDown(self):
        self.parser.stop()
        self.temp.cleanup()

    def source(self, name, platform, orders):
        path = self.folder / name
        path.write_text(name + str(orders), encoding='utf-8')
        self.batches[name] = Batch(str(path), platform, file_hash(path), orders)
        return path

    def export(self):
        return engine.handle({'action': 'sales_export', 'folder': str(self.folder), 'catalog_path': str(self.catalog)})

    def read(self, result, sheet='Item Sales'):
        book = load_workbook(result['path'], data_only=False)
        try:
            return list(book[sheet].values)
        finally:
            book.close()

    def test_platform_dedup_variations_order_counts_and_traceability(self):
        self.source('SPX.pdf', 'SPX', [Order('SPX', '00001234567890123456789', [Item('Soap', 'Lemon', 2), Item('Soap', 'Lemon', 1), Item('Soap', 'Rose', 3)])])
        self.source('FLASH.pdf', 'FLASH', [Order('FLASH', '00001234567890123456789', [Item('Soap', 'Lemon', 2), Item('Soap', 'Lemon', 1), Item('Soap', 'Rose', 3)])])
        self.source('LAZADA.pdf', 'LAZADA', [Order('LAZADA', '00001234567890123456789', [Item('Soap', 'Lemon', 4)])])
        result = self.export()
        self.assertEqual((result['orders'], result['quantity'], result['items']), (2, 10, 2))
        self.assertEqual([row[:8] for row in self.read(result)[1:]], [('2026-10-03', 'SOAP', 'LEMON', 7, 2, 3, 4, 0), ('2026-10-03', 'SOAP', 'ROSE', 3, 1, 3, 0, 0)])
        detail = self.read(result, 'Order Items')
        self.assertEqual(len(detail), 5)
        self.assertEqual(detail[1][2], '00001234567890123456789')
        self.assertTrue(all(len(row[10]) == 64 and len(row[11]) == 64 for row in detail[1:]))
        self.assertEqual(result['filename'], '2026-10-03_Item_Sales_1.xlsx')
        self.assertEqual(engine.scan(self.folder)['entries'][0]['status'], 'READY')
        self.assertFalse((self.folder / '000 Output' / engine.HISTORY).exists())

    def test_name_aliases_independent_fallback_and_literal_excel_text(self):
        self.source('SPX.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2), Item('Alias', 'L', 3), Item('=1+1', '', 1)])])
        catalog = {'revision': 3, 'rows': [{'original_product': 'SOAP', 'original_variation': 'LEMON',
                    'alternative_product': 'CLEANER', 'alternative_variation': 'CITRUS',
                    'aliases': [{'original_product': 'ALIAS', 'original_variation': 'L'}]}]}
        with patch.object(sales, 'load_catalog', return_value=catalog):
            result = self.export()
        rows = [row[:8] for row in self.read(result)]
        self.assertIn(('2026-10-03', 'CLEANER', 'CITRUS', 5, 1, 5, 0, 0), rows)
        book = load_workbook(result['path'])
        try:
            self.assertEqual(book['Item Sales']['B2'].value, '=1+1')
            self.assertEqual(book['Item Sales']['B2'].data_type, 's')
            self.assertEqual(book['Order Items']['E2'].value, 'Soap')
            self.assertEqual(book['Order Items']['F4'].value, None)
        finally:
            book.close()

    def test_reexport_is_snapshot_and_numbering_never_overwrites(self):
        self.source('SPX.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2)])])
        first = self.export()
        digest = file_hash(first['path'])
        second = self.export()
        third = self.export()
        Path(second['path']).unlink()
        self.assertTrue(self.export()['filename'].endswith('_4.xlsx'))
        self.assertEqual(file_hash(first['path']), digest)
        self.assertEqual(self.read(first), self.read(third))

    def test_conflicting_orders_refuse_partial_export(self):
        self.source('one.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2)])])
        self.source('two.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 3)])])
        with self.assertRaisesRegex(PackingError, 'Resolve'):
            self.export()
        self.assertFalse(list((self.folder / '000 Output').glob('*.xlsx')))

    def test_recognized_error_refuses_partial_export(self):
        self.source('one.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2)])])
        with patch.object(engine, 'parse_pdf', side_effect=PackingError('Missing product section')):
            with self.assertRaisesRegex(PackingError, 'Resolve'):
                self.export()

    def test_source_change_during_export_publishes_nothing(self):
        self.source('one.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2)])])
        with patch.object(sales, 'file_hash', return_value='changed'):
            with self.assertRaisesRegex(PackingError, 'changed during export'):
                self.export()
        self.assertFalse(list((self.folder / '000 Output').glob('*.xlsx')))
        self.assertFalse(list((self.folder / '000 Output' / engine.INTERNAL).glob('.sales-*')))

    def test_exact_mixed_missing_and_duplicate_price_values(self):
        self.source('one.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2, '12.50')])])
        result=self.export()
        self.assertEqual(self.read(result)[1][8:], (12.5, 'Source unit price'))
        self.assertEqual(self.read(result, 'Order Items')[1][12], 12.5)
        self.source('two.pdf', 'SPX', [Order('SPX', 'B', [Item('Soap', 'Lemon', 1, '15.00')])])
        result=self.export()
        self.assertEqual(self.read(result)[1][8:], (None, 'Multiple source prices; see Order Items'))
        self.source('copy.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2, '13.00')])])
        with self.assertRaisesRegex(PackingError, 'Conflicting'):
            self.export()

    def test_inventory_grid_by_category_full_day_and_no_history(self):
        items = [Item('Talc Powder', '250 GRAMS', 3), Item('Talc Powder', '25kg', 4),
                 Item('Mineral Oil', '1 litre', 2), Item('Soap DIY kit', '1 KIT (25 LIT YIELD)', 7),
                 Item('Pine E.O. (dropper)', '30ml', 1), Item('Lemon scent', '1 lit', 5),
                 Item('Blue colorant liquid', '500 ml', 3), Item('X (M) P.O.', '60 ML', 2),
                 Item('Y (W) P.O.', '250 ML', 1), Item('=2+2', '', 2)]
        for platform in ['SPX', 'FLASH']:
            self.source(platform+'.pdf', platform, [Order(platform, 'A', items)])
        self.source('split.pdf', 'LAZADA', [Order('LAZADA', 'B', [Item('Talc Powder', '250 G', q)], tracking_id=t)
                                             for t, q in [('one', 1), ('two', 2)]])
        request = dict(action='inventory_export', folder=str(self.folder), catalog_path=str(self.catalog))
        result = engine.handle(request)
        self.assertEqual(result['quantity'], 33)
        self.assertEqual(result['filename'], '2026-10-03_Inventory_List_Online_1.xlsx')
        book = load_workbook(result['path'])
        try:
            sheet = book['Inventory List']
            rows = list(sheet.values)
            self.assertEqual(rows[0], ('INVENTORY LIST: ONLINE', None, None, None, 'DATE:', '10032026'))
            self.assertEqual(rows[1], ('CHEMICALS', '100 ML / G', '250 ML / G', '1 KG / L', '2 KG', 'SACK (25KG)'))
            self.assertIn(('TALC POWDER', None, 6, None, None, 4), rows)
            self.assertIn(('MINERAL OIL', None, None, 2, None, None), rows)
            self.assertIn(('SOAP DIY KIT', None, None, 7, None, None), rows)
            self.assertEqual([row[0].value for row in sheet if row[0].fill.fgColor.rgb.endswith('FFFF00')],
                             ['CHEMICALS', 'HOUSEHOLD SCENT', 'LIQUID COLORANT', 'DIY KITS', 'ESSENTIAL OIL',
                              'FRAGRANCE OIL MALE', 'FRAGRANCE OIL FEMALE', 'UNCATEGORIZED', 'TOTAL'])
            self.assertEqual(sheet['A' + str(len(rows)-1)].data_type, 's')
            self.assertEqual(rows[-1], ('TOTAL', 33, None, None, None, None))
            self.assertEqual(sheet.page_setup.paperSize, int(sheet.PAPERSIZE_A4))
        finally:
            book.close()
        self.assertTrue(engine.handle(request)['filename'].endswith('_2.xlsx'))
        self.assertEqual(engine.handle(dict(request, output_format='pdf'))['quantity'], 33)
        with self.assertRaisesRegex(PackingError, 'Excel or PDF'):
            engine.handle(dict(request, output_format='docx'))
        self.assertFalse((self.folder / '000 Output' / engine.HISTORY).exists())

    def test_inventory_preserves_distinct_units_and_overflow_sizes(self):
        import inventory
        sizes = ['1 KG', '1 LIT', '3 LIT', '1 GAL', '3.5 L', '500 G', '100 ML', '100 G', '50 KG']
        totals = {('CHEMICALS', 'SAMPLE', size): i for i, size in enumerate(sizes, 1)}
        totals['UNCATEGORIZED', 'NO STOCK MOVEMENT', '1 L'] = 0
        sections = inventory.inventory_sections(totals, 45)
        self.assertGreater(len(sections), 1)
        self.assertNotIn('NO STOCK MOVEMENT', {row[0] for section in sections for row in section})
        cells = {label: count for header, product, *_ in sections
                 for label, count in zip(header[1:], product[1:]) if count}
        self.assertEqual(cells, {'1 KG': 1, '1 L': 2, '3 L': 3, '1 GAL': 4, '3.5 L': 5,
                                 '500 G': 6, '100 ML': 7, '100 G': 8, '50 KG': 9})
        with self.assertRaisesRegex(PackingError, 'reconcile'):
            inventory.inventory_sections(totals, 46)

    def test_inventory_uses_saved_category_for_the_linked_sku_only(self):
        from names import export_excel, import_excel, save_catalog

        code = 'SLES-70-1KG'
        self.catalog.with_name('SkuCatalog.json').write_text(json.dumps({
            'schema': 1, 'records': [{'sku': code, 'original_product': 'Shopee SLES',
                                      'original_variation': '1 KG', 'sku_aliases': [
                                          {'platform': platform, 'sku': code} for platform in ('SHOPEE', 'TIKTOK')
                                      ]}]
        }), encoding='utf8')
        saved = save_catalog(self.catalog, [
            dict(sku=code, sku_scope='CATALOG', original_product='Shopee SLES',
                 original_variation='1 KG', alternative_product='SLES', alternative_variation='1 KG',
                 category='HOUSEHOLD SCENT', locked=True),
            dict(original_product='Out of season', category='DIY KITS'),
        ], 0)
        excel = self.catalog.with_suffix('.xlsx')
        export_excel(excel, saved)
        imported = import_excel(excel, saved['rows'])['rows']
        self.assertEqual({r['category'] for r in imported}, {'HOUSEHOLD SCENT', 'DIY KITS'})
        self.source('SPX.pdf', 'SPX', [Order('SPX', 'A', [Item('Shopee SLES', '1 KG', 48, seller_sku=code)])])
        self.source('TikTok.pdf', 'TIKTOK', [
            Order('TIKTOK', 'B', [Item('TikTok SLES', 'Default', 30, seller_sku=code)])
        ])
        request = dict(action='inventory_export', folder=str(self.folder), catalog_path=str(self.catalog))
        report = self.read(engine.handle(request), 'Inventory List')
        self.assertEqual([r[0] for r in report[1:]], ['HOUSEHOLD SCENT', 'SLES', 'TOTAL'])
        self.assertEqual(report[2][4], 78)
        self.assertEqual(self.read(self.export())[1][1:4], ('SLES', '1 KG', 78))

    def test_inventory_pdf_repeats_category_and_verifies_every_cell(self):
        import pdfplumber
        import inventory
        items = [Item(f'SLES & More <{n:03}>', '1 KG', n + 1) for n in range(115)]
        self.source('SPX.pdf', 'SPX', [Order('SPX', 'A', items)])
        request = dict(action='inventory_export', folder=str(self.folder), catalog_path=str(self.catalog),
                       output_format='pdf')
        result = engine.handle(request)
        self.assertEqual(result['filename'], '2026-10-03_Inventory_List_Online_1.pdf')
        with pdfplumber.open(result['path']) as report:
            self.assertGreater(len(report.pages), 2)
            rows = []
            for page in report.pages:
                header, *products = page.extract_table()
                self.assertEqual(header[0], 'CHEMICALS')
                self.assertIn('10032026', page.extract_text())
                rows.extend(products)
        self.assertEqual(rows[-1][:2], ['TOTAL', '6,670'])
        self.assertEqual([(r[0], int(r[3])) for r in rows[:-1]], [(i.product.upper(), i.pieces) for i in items])
        with patch.object(inventory, '_verify_inventory_pdf', side_effect=PackingError('Bad print')):
            with self.assertRaisesRegex(PackingError, 'Bad print'):
                engine.handle(request)
        self.assertEqual(len(list((self.folder / '000 Output').glob('*.pdf'))), 1)

    def test_empty_date_makes_no_workbook(self):
        with self.assertRaisesRegex(PackingError, 'No readable'):
            self.export()
        self.assertFalse(list((self.folder / '000 Output').glob('*.xlsx')))

    def test_lazada_split_shipments_keep_quantities_and_tracking_without_counting_copies(self):
        orders = [Order('LAZADA', '001234567890', [Item('Oil', '1 L', qty)], tracking_id=tracking)
                  for tracking, qty in [('001234', 4), ('005678', 16)]]
        self.source('split.pdf', 'LAZADA', orders)
        self.source('copy.pdf', 'LAZADA', orders[:1])
        result = self.export()
        self.assertEqual((result['orders'], result['shipments'], result['quantity']), (1, 2, 20))
        self.assertEqual(self.read(result)[1][3:5], (20, 1))
        details = self.read(result, 'Order Items')
        self.assertEqual(details[0][-1], 'tracking_id')
        self.assertEqual({(row[2], row[8], row[-1]) for row in details[1:]},
                         {('001234567890', 4, '001234'), ('001234567890', 16, '005678')})
        info = dict(self.read(result, 'Export Info')[1:])
        self.assertEqual((info['total_orders'], info['total_shipments']), (1, 2))

    def test_packing_history_unchanged_and_reprint_does_not_add_sales(self):
        self.source('SPX.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 2)])])
        entry = engine.scan(self.folder)['entries'][0]
        selected = [{'path': entry['path'], 'sha256': entry['sha256']}]
        engine.generate(self.folder, selected, verifier=layout)
        warning = engine.generate(self.folder, selected, verifier=layout)
        engine.generate(self.folder, selected, verifier=layout, repeat_confirmation=warning['repeat_token'])
        before = {p: p.read_bytes() for p in (self.folder / '000 Output' / engine.INTERNAL).iterdir() if p.is_file()}
        result = self.export()
        self.assertEqual(result['quantity'], 2)
        self.assertEqual(before, {p: p.read_bytes() for p in before})
        self.assertEqual(engine.scan(self.folder)['entries'][0]['status'], 'DONE')
        self.source('SPX.pdf', 'SPX', [Order('SPX', 'A', [Item('Soap', 'Lemon', 5)])])
        with self.assertRaisesRegex(PackingError, 'Resolve'):
            self.export()


if __name__ == '__main__':
    unittest.main()
