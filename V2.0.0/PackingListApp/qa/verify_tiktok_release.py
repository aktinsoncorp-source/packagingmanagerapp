"""Verify real combined PDFs in an isolated copy, using source or packaged code."""
import argparse
import json
from pathlib import Path
import shutil
import sys


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--source-date', required=True, type=Path)
    parser.add_argument('--catalog-dir', required=True, type=Path)
    parser.add_argument('--destination', required=True, type=Path)
    parser.add_argument('--code', type=Path, default=Path(__file__).resolve().parents[1] / 'src')
    args = parser.parse_args()
    sys.path.insert(0, str(args.code.resolve()))
    import engine
    from extractors import parse_pdf, file_hash
    import pdfplumber
    import pypdfium2 as pdfium

    root = args.destination.resolve()
    root.mkdir(parents=True, exist_ok=False)
    folder = root / args.source_date.name
    data = root / 'data'
    data.mkdir()
    for name in ('ProductNames.json', 'SkuCatalog.json'):
        shutil.copy2(args.catalog_dir / name, data / name)
    originals = {}
    for source in args.source_date.rglob('*.pdf'):
        if '000 Output' in source.parts or '-PL-' not in source.name:
            continue
        batch = parse_pdf(source)
        if batch.platform not in ('LAZADA', 'TIKTOK'):
            continue
        originals[str(source)] = file_hash(source)
        target = folder / batch.platform / source.name
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)
    catalog = data / 'ProductNames.json'
    scan = engine.scan(folder, catalog)
    assert all(e['status'] == 'READY' for e in scan['entries']), scan['entries']
    batches = [parse_pdf(folder / e['path']) for e in scan['entries']]
    orders = [o for b in batches for o in b.orders]
    assert any(o.platform == 'TIKTOK' and o.tracking_id for o in orders)
    selected = [{'path': e['path'], 'sha256': e['sha256']} for e in scan['entries']]
    generated = engine.generate(folder, selected, catalog_path=catalog, output_format='pdf')
    assert len(generated['outputs']) == 1, generated
    output = generated['outputs'][0]
    pdf_path = Path(output['path'])
    with pdfplumber.open(pdf_path) as pdf:
        texts = [p.extract_text() or '' for p in pdf.pages]
        for page in pdf.pages:
            assert abs(page.width - 595.3) < 2 and abs(page.height - 841.9) < 2
        for order in orders:
            matching = [t for t in texts if order.order_id in t]
            assert len(matching) == 1, order.key
            if order.tracking_id:
                assert 'Tracking Number: ' + order.tracking_id in matching[0], order.key
        summary_page = next(i for i, t in enumerate(texts) if 'Product Picking Summary' in t)
        assert summary_page > 0 and 'Tracking Number:' not in texts[summary_page]
    history_path = folder / '000 Output' / engine.HISTORY
    history_before = history_path.read_bytes()
    record = json.loads(history_before)['outputs'][output['filename']]
    for order in orders:
        assert record['order_snapshots'][order.key]['tracking_id'] == order.tracking_id
        assert record['display_order_snapshots'][order.key]['tracking_id'] == order.tracking_id
        assert record['order_fingerprints'][order.key] == order.fingerprint()
    assert all(e['status'] == 'DONE' for e in engine.scan(folder, catalog)['entries'])
    warning = engine.generate(folder, selected, catalog_path=catalog, output_format='pdf')
    skipped = engine.generate(folder, selected, catalog_path=catalog, output_format='pdf',
                              repeat_confirmation=warning['repeat_token'], repeat_action='skip')
    assert not skipped['outputs'] and history_path.read_bytes() == history_before
    for path, digest in originals.items():
        assert file_hash(path) == digest
    with pdfium.PdfDocument(pdf_path) as pdf:
        for i, page in enumerate(pdf, 1):
            page.render(scale=1.4).to_pil().save(root / f'page-{i}.png')
    report = {'ok': True, 'version': engine.VERSION, 'pdf': str(pdf_path),
              'orders': len(orders), 'pieces': sum(o.pieces for o in orders),
              'tiktok_tracking_headers': sum(o.platform == 'TIKTOK' and bool(o.tracking_id) for o in orders),
              'pages': len(texts), 'summary_page': summary_page + 1,
              'source_hashes': originals, 'history_and_repeat_skip': True}
    (root / 'verification.json').write_text(json.dumps(report, indent=2), encoding='utf-8')
    print(json.dumps(report, indent=2), flush=True)


if __name__ == '__main__':
    main()
