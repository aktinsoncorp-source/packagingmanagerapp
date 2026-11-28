"""Order-level comparison, targeted printing, and immutable coverage."""

import unittest
from pathlib import Path

import test_regeneration as fixtures

engine = fixtures.engine
layout = fixtures.layout
generate_approved = fixtures.generate_approved


class TargetedRevisionTests(unittest.TestCase):
    setUp = fixtures.RegenerationTests.setUp
    tearDown = fixtures.RegenerationTests.tearDown
    parse = fixtures.RegenerationTests.parse
    source = fixtures.RegenerationTests.source
    history = fixtures.RegenerationTests.history
    scan = fixtures.RegenerationTests.scan

    def selection(self, name='one.pdf'):
        entry = next(row for row in self.scan()['entries'] if Path(row['path']).name == name)
        return {**{key: entry[key] for key in ('path', 'sha256', 'platform', 'courier')},
                'revision': entry['requires_revision']}

    def make(self, selection, repeat_action='include'):
        return generate_approved(self.folder, selection, verifier=layout, repeat_action=repeat_action)['outputs'][0]

    def test_preselect_changed_order_and_preserve_unchanged_coverage(self):
        self.source('one.pdf', ['A', 'B'])
        first = self.make([self.selection()])
        first_digest = fixtures.file_hash(first['path'])
        self.items['one.pdf'][0].items[0].pieces = 7
        selected = self.selection()
        preview = engine.revision_preview(self.folder, selected)
        self.assertTrue(preview['requires_revision'])
        self.assertEqual(preview['suggested_order_keys'], ['SHOPEE:A'])
        changed, unchanged = preview['orders']
        self.assertEqual((changed['status'], unchanged['status']), ('changed', 'unchanged'))
        self.assertEqual(changed['before']['items'][0]['pieces'], 2)
        self.assertEqual(changed['after']['items'][0]['pieces'], 7)

        replacement = self.make([{**selected, 'order_keys': preview['suggested_order_keys']}], 'skip')
        self.assertEqual(fixtures.file_hash(first['path']), first_digest)
        saved = self.history()['outputs']
        self.assertEqual(saved[replacement['filename']]['orders'], ['SHOPEE:A'])
        self.assertEqual(saved[first['filename']]['status'], 'partially superseded')
        self.assertEqual(saved[first['filename']]['superseded_orders'], ['SHOPEE:A'])
        self.assertEqual(self.history()['orders']['SHOPEE:B']['output'], first['filename'])
        outputs = {row['filename']: row for row in self.scan()['outputs']}
        self.assertEqual(outputs[first['filename']]['replacements'], [replacement['filename']])
        self.assertEqual(self.scan()['entries'][0]['status'], 'DONE')

    def test_repeat_confirmation_uses_only_chosen_orders_and_honors_skip(self):
        self.source('one.pdf', ['A', 'B'])
        first = self.make([self.selection()])
        initial_history = self.history()
        selected = self.selection()
        chosen = [{**selected, 'order_keys': ['SHOPEE:B']}]
        warning = engine.generate(self.folder, chosen, verifier=layout)
        self.assertEqual(warning['repeat_count'], 1)
        token = warning['repeat_token']
        skipped = engine.generate(self.folder, chosen, verifier=layout, repeat_action='skip', repeat_confirmation=token)
        self.assertEqual(skipped['outputs'], [])
        self.assertEqual(initial_history, self.history())
        different = [{**selected, 'order_keys': ['SHOPEE:A']}]
        self.assertTrue(engine.generate(self.folder, different, verifier=layout,
                                        repeat_confirmation=token)['confirmation_required'])
        printed = engine.generate(self.folder, chosen, verifier=layout, repeat_confirmation=token)['outputs'][0]
        records = self.history()['outputs']
        self.assertEqual(records[first['filename']]['superseded_orders'], ['SHOPEE:B'])
        self.assertEqual(records[printed['filename']]['orders'], ['SHOPEE:B'])

    def test_partial_revision_leaves_removed_orders_pending_full_review(self):
        self.source('one.pdf', ['A', 'B'])
        first = self.make([self.selection()])
        self.source('one.pdf', ['A'], quantity=7)
        selected = self.selection()
        preview = engine.revision_preview(self.folder, selected)
        removed = next(row for row in preview['orders'] if row['status'] == 'removed')
        self.assertEqual(removed['key'], 'SHOPEE:B')
        self.assertIsNone(removed['after'])
        partial = self.make([{**selected, 'order_keys': ['SHOPEE:A']}])
        self.assertEqual(self.history()['outputs'][partial['filename']]['removed_orders'], [])
        self.assertEqual(self.history()['outputs'][first['filename']]['superseded_orders'], ['SHOPEE:A'])
        self.assertTrue(self.selection()['revision'])
        full = self.make([self.selection()])
        self.assertEqual(self.history()['outputs'][full['filename']]['removed_orders'], ['SHOPEE:B'])
        self.assertEqual(self.scan()['entries'][0]['status'], 'DONE')

    def test_invalid_or_stale_order_selection_is_rejected(self):
        self.source('one.pdf', ['A', 'B'])
        selected = self.selection()
        for keys in ([], ['SHOPEE:A', 'SHOPEE:A'], {'SHOPEE:A': True}, ['SHOPEE:C']):
            with self.subTest(keys=keys), self.assertRaises(engine.PackingError):
                engine.generate(self.folder, [{**selected, 'order_keys': keys}], verifier=layout)
        self.source('one.pdf', ['A'])
        with self.assertRaisesRegex(engine.PackingError, 'changed'):
            engine.revision_preview(self.folder, selected)

    def test_changed_price_only_passes_the_repeat_skip_path(self):
        self.source('one.pdf', ['A'])
        self.items['one.pdf'][0].items[0].unit_price = '50.00'
        first = self.make([self.selection()])
        self.items['one.pdf'][0].items[0].unit_price = '75.00'
        selected = self.selection()
        self.assertTrue(selected['revision'])
        row = engine.revision_preview(self.folder, selected)['orders'][0]
        self.assertEqual(row['changes'], ['Unit or total price'])
        replacement = self.make([{**selected, 'order_keys': [row['key']]}], 'skip')
        records = self.history()['outputs']
        self.assertEqual(records[first['filename']]['status'], 'superseded')
        self.assertEqual(records[replacement['filename']]['order_snapshots']['SHOPEE:A']['items'][0]['unit_price'], '75.00')

    def test_newer_output_invalidates_review_and_repeat_tokens(self):
        self.source('one.pdf', ['A', 'B'])
        selected = self.selection()
        self.make([selected])
        chosen = [{**selected, 'order_keys': ['SHOPEE:A']}]
        preview = engine.revision_preview(self.folder, selected)
        reviewed = [{**chosen[0], 'review_token': preview['review_token']}]
        warning = engine.generate(self.folder, chosen, verifier=layout)
        recent = self.make(chosen)
        with self.assertRaisesRegex(engine.PackingError, 'changed after review'):
            engine.generate(self.folder, reviewed, verifier=layout)
        next_warning = engine.generate(self.folder, chosen, verifier=layout,
                                      repeat_confirmation=warning['repeat_token'])
        self.assertTrue(next_warning['confirmation_required'])
        self.assertNotEqual(next_warning['repeat_token'], warning['repeat_token'])
        self.assertEqual(self.history()['outputs'][recent['filename']]['status'], 'active')


if __name__ == '__main__':
    unittest.main()
