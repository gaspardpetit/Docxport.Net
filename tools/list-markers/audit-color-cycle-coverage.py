#!/usr/bin/env python3
"""Reproduce the bounded HTML marker color/cycle coverage inventory."""
from pathlib import Path
import argparse
import concurrent.futures
import hashlib
import json
import subprocess

from bs4 import BeautifulSoup
import pymupdf
from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[2]
POPULATION = 'fixtures/docx/regressions/list-markers/HtmlMarkerUsableDuplicateNormalOwnColor/word-evidence.json'
CHECKPOINT_BASE = '62605baa200f8ee70f0869d6ad05e0d38e257788'


def sha(data):
    return hashlib.sha256(data).hexdigest()


def read_json(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def records(data):
    return data.get('cases', []) if isinstance(data, dict) else data


def owner(source, cache):
    group = (ROOT / source).parent.parent
    for name in ['word-evidence.json', 'inline-word-evidence.json']:
        path = group / name
        if not path.exists():
            continue
        if path not in cache:
            cache[path] = records(read_json(path))
        for row in cache[path]:
            if not isinstance(row, dict):
                continue
            if row.get('source') == source or (not row.get('source') and row.get('case') == Path(source).stem):
                return path, row
    raise ValueError(f'No owner evidence: {source}')


def rgb(value):
    return ''.join(f'{round(v * 255):02X}' for v in value)


def paint(pdf, labels=None):
    doc = pymupdf.open(stream=pdf, filetype='pdf')
    glyphs, baselines = set(), []
    normalize = lambda text: ''.join(text.split())
    remaining = list(labels) if labels else None
    for page in doc:
        for block in page.get_text('rawdict')['blocks']:
            for line in block.get('lines', []):
                chars = [(c['c'], span['color'], c['origin'][1]) for span in line['spans'] for c in span['chars'] if not c['c'].isspace()]
                if not chars:
                    continue
                if remaining is not None:
                    if not remaining or not ''.join(c[0] for c in chars).startswith(normalize(remaining[0])):
                        continue
                    chars = chars[:len(normalize(remaining.pop(0)))]
                glyphs.update(f'{c[1]:06X}' for c in chars)
                baselines.append(chars[0][2])
        # All fixtures in this inventory have one page. Do not silently compare
        # decorations using baseline coordinates from another page.
        if len(doc) != 1:
            raise ValueError('Multi-page paint comparison needs a separate measurement')
    if remaining or not baselines:
        raise ValueError('Marker text could not be isolated in the retained PDF')
    strikes, underlines = set(), set()
    for drawing in doc[0].get_drawings():
        rect = drawing['rect']
        if rect.width <= .2 or rect.height > 4:
            continue
        color = drawing.get('fill') if drawing.get('fill') is not None else drawing.get('color')
        if color is None:
            continue
        y = (rect.y0 + rect.y1) / 2
        baseline = min(baselines, key=lambda b: abs(b-y))
        if abs(baseline-y) > 8:
            continue
        (strikes if y < baseline else underlines).add(rgb(color))
    return {'glyphRgb': sorted(glyphs), 'strikeRgb': sorted(strikes), 'underlineRgb': sorted(underlines)}


def family(source, case):
    if 'history' in case:
        return 'revision-history'
    if any(word in source for word in ['Theme', 'Rgb', 'Modifiers']) or case in ['mixed-theme', 'near-theme', 'unknown-theme']:
        return 'theme-color-policy'
    return 'style-import-identity'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--cli', type=Path, required=True)
    parser.add_argument('--exports-dir', type=Path, default=ROOT/'output/marker-color-cycle-coverage')
    parser.add_argument('--output', type=Path, default=ROOT/'docs/list-marker-color-cycle-inventory.json')
    parser.add_argument('--browser-channel', default=None, help='For example msedge; otherwise installed Playwright Chromium')
    parser.add_argument('--reuse-exports', action='store_true', help='Use already verified checkpoint exports; output hashes are still checked')
    parser.add_argument('--check', action='store_true', help='Compare the regenerated inventory with the committed report')
    args = parser.parse_args()
    args.exports_dir.mkdir(parents=True, exist_ok=True)
    data = read_json(ROOT/POPULATION)
    population = data['cases'] + data['promotedCases'] + data['reusedHtmlControls']
    assert len(population) == len({v['source'] for v in population}) == 2336
    cache, resolved = {}, []
    for row in population:
        source = row['source']
        evidence, info = owner(source, cache)
        source_hash = sha((ROOT/source).read_bytes())
        assert source_hash == row['sourceSha256'] == info['sourceSha256'], source
        pdf = source.replace('fixtures/docx/', 'truth/pdf-word/').replace('.docx', '.pdf')
        if 'wordPdfSha256' in info:
            expected_pdf = info['wordPdfSha256']
        else:
            # Revision fixtures retain separate accepted/rejected Word views.
            expected_pdf = info['acceptedWord']['pdfSha256']
            pdf = pdf.replace('/source/', '/accepted/')
        pdf_hash = sha((ROOT/pdf).read_bytes())
        assert pdf_hash == expected_pdf, source
        expected = row.get('afterSha256Lf') or row['cliOutputs']['accepted']['afterSha256Lf']
        resolved.append((source, source_hash, pdf, pdf_hash, evidence, info, expected))

    def export(item):
        source, source_hash, pdf, pdf_hash, evidence, info, expected = item
        dest = args.exports_dir/(Path(source).parent.parent.name+'.'+Path(source).stem+'.html')
        if not (args.reuse_exports and dest.exists()):
            subprocess.run(['dotnet', str(args.cli.resolve()), str(ROOT/source), '--format=html', '--no-progress', '-o', str(dest)], check=True, capture_output=True)
        actual = sha(dest.read_bytes().replace(b'\r\n', b'\n'))
        assert actual == expected, f'Accepted HTML differs from checkpoint: {source}'
        return dest

    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        exports = list(pool.map(export, resolved))
    print(f'Verified {len(resolved)} source/PDF pairs and accepted HTML exports.', flush=True)
    guarded, inline = [], []
    with sync_playwright() as pw:
        browser = pw.chromium.launch(**({'channel': args.browser_channel} if args.browser_channel else {}))
        page = browser.new_page()
        for item, exported in zip(resolved, exports):
            source, source_hash, pdf, pdf_hash, evidence, info, expected = item
            if evidence.name == 'inline-word-evidence.json':
                inline.append({'source': source, 'sourceSha256': source_hash, 'wordPdf': pdf, 'wordPdfSha256': pdf_hash, 'evidence': evidence.relative_to(ROOT).as_posix()})
            flags = sorted(k for k, v in info.items() if 'guard' in k.lower() and v is True)
            if not flags:
                continue
            row = {'source': source, 'sourceSha256': source_hash, 'wordPdf': pdf, 'wordPdfSha256': pdf_hash,
                   'evidence': evidence.relative_to(ROOT).as_posix(), 'case': info['case'], 'historicalGuardFlags': flags,
                   'family': family(source, info['case']), 'acceptedHtmlSha256Lf': expected}
            soup = BeautifulSoup(exported.read_bytes(), 'html.parser')
            markers = soup.select('.dxp-marker')
            try:
                labels = info['expectedVisibleLabels']
                assert [m.get_text().strip() for m in markers] == labels, source
                row['wordPaint'] = paint((ROOT/pdf).read_bytes(), labels)
                style = ''.join(str(s) for s in soup.find_all('style'))
                page.set_content(style+'<style>body{font:12pt Arial;background:#ddd}div{margin:12pt 0}.dxp-marker{white-space:pre}</style>'+''.join('<div>'+str(m)+'</div>' for m in markers))
                page.evaluate('document.fonts.ready')
                rendered = page.pdf(print_background=True)
                paint_dir = args.exports_dir/'guard-paint'
                paint_dir.mkdir(exist_ok=True)
                (paint_dir/(Path(source).parent.parent.name+'.'+Path(source).stem+'.pdf')).write_bytes(rendered)
                row['htmlPaint'] = paint(rendered)
                row['classification'] = 'accepted-boundary' if row['wordPaint'] == row['htmlPaint'] else 'confirmed-paint-mismatch'
                row['disposition'] = 'retain-tested-boundary' if row['classification'] == 'accepted-boundary' else 'deferred'
            except ValueError as error:
                row['classification'] = 'unmeasured'
                row['disposition'] = 'deferred'
                row['measurementLimit'] = str(error)
            guarded.append(row)
        browser.close()
    counts = {name: sum(v['classification'] == name for v in guarded) for name in ['accepted-boundary', 'confirmed-paint-mismatch', 'unmeasured']}
    aggregate = ''.join('\t'.join([s, sh, ph, expected])+'\n' for s, sh, _, ph, _, _, expected in sorted(resolved, key=lambda v: v[0]))
    report = {'scope': 'Bounded HTML marker color/cycle checkpoint. Accepted HTML hashes cover the retained corpus. Guard comparison measures isolated marker glyph/strike/underline RGB only, not geometry, font selection or universal OOXML conformance.',
              'schemaVersion': 2, 'checkpointBaseCommit': CHECKPOINT_BASE,
              'resolverSourceSha256Lf': sha((ROOT/'DocxportNet/walker/Context/DxpStyleResolver.cs').read_bytes().replace(b'\r\n', b'\n')),
              'populationManifest': POPULATION,
              'populationManifestSha256': sha((ROOT/POPULATION).read_bytes()),
              'sourceCount': len(resolved), 'ownerEvidenceCount': len(resolved), 'acceptedHtmlExportCount': len(exports),
              'corpusSha256Lf': sha(aggregate.encode()), 'inlineEvidenceCount': len(inline), 'guardCount': len(guarded),
              'guardClassifications': counts, 'inlineEvidence': sorted(inline, key=lambda v: v['source']),
              'guardedCases': sorted(guarded, key=lambda v: v['source'])}
    result = json.dumps(report, indent=2)+'\n'
    if args.check:
        assert args.output.read_text(encoding='utf-8') == result, 'Inventory changed; review the measured differences before updating it'
    else:
        args.output.write_text(result, encoding='utf-8', newline='\n')
    print(json.dumps(counts), flush=True)


if __name__ == '__main__':
    main()
