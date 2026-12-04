/**
 * Tests for the Stock Refill ZIP helpers (browser port of stock_refil_pages.py)
 * Run: node test/stock-refill.test.js
 */
const assert = require('assert');
const fs = require('fs');
const path = require('path');

let passed = 0;
function test(name, fn) {
    fn();
    passed += 1;
    console.log('ok - ' + name);
}

function loadFunctions(names) {
    const source = fs.readFileSync(path.join(__dirname, '..', 'script.js'), 'utf8');
    const sources = names.map(name => {
        const marker = `\nfunction ${name}(`;
        const start = source.indexOf(marker);
        if (start === -1) throw new Error(`${name} was not found in script.js`);
        const ends = ['\nfunction ', '\nasync function ', '\nconst ', '\nlet ', '\nif (']
            .map(token => source.indexOf(token, start + marker.length))
            .filter(index => index !== -1);
        return source.slice(start, ends.length ? Math.min(...ends) : source.length);
    });
    return new Function(`${sources.join('\n')}\nreturn { ${names.join(', ')} };`)();
}

const h = loadFunctions([
    'stockRefillParsePrints',
    'stockRefillRoundSets',
    'stockRefillSafeName',
    'stockRefillOutputName',
    'stockRefillFindExactPdf',
    'stockRefillBuildPlan',
    'stockRefillZipName',
    'stockRefillPinsetPartRanges',
    'stockRefillTotalPinsetName',
    'stockRefillComposeZipEntries'
]);

test('rounds prints up to the next multiple of 25 (0 -> 25)', () => {
    assert.strictEqual(h.stockRefillRoundSets(0), 25);
    assert.strictEqual(h.stockRefillRoundSets(1), 25);
    assert.strictEqual(h.stockRefillRoundSets(25), 25);
    assert.strictEqual(h.stockRefillRoundSets(26), 50);
    assert.strictEqual(h.stockRefillRoundSets(74), 75);
    assert.strictEqual(h.stockRefillRoundSets(101), 125);
});

test('parses Prints like Python int(): whole numbers only', () => {
    assert.strictEqual(h.stockRefillParsePrints(' 12 '), 12);
    assert.strictEqual(h.stockRefillParsePrints('+3'), 3);
    assert.strictEqual(h.stockRefillParsePrints('-4'), -4);
    assert.strictEqual(h.stockRefillParsePrints('0'), 0);
    assert.strictEqual(h.stockRefillParsePrints('5.5'), null);
    assert.strictEqual(h.stockRefillParsePrints('1,200'), null);
    assert.strictEqual(h.stockRefillParsePrints('abc'), null);
    assert.strictEqual(h.stockRefillParsePrints(''), null);
});

test('renames to "{sku} {rounded} sets.pdf"', () => {
    assert.strictEqual(h.stockRefillOutputName('jb-hr40', 50), 'jb-hr40 50 sets.pdf');
    assert.strictEqual(h.stockRefillOutputName('JB-BD96', 25), 'JB-BD96 25 sets.pdf');
});

test('matches only the exact {sku}.pdf file (not substrings)', () => {
    const files = [
        { id: '1', name: 'jb-hr400.pdf' },
        { id: '2', name: 'old jb-hr40.pdf' },
        { id: '3', name: 'jb-hr40.pdf' },
        { id: '4', name: 'JB-BD96.PDF' }
    ];
    assert.strictEqual(h.stockRefillFindExactPdf('jb-hr40', files).id, '3');
    assert.strictEqual(h.stockRefillFindExactPdf('jb-bd96', files).id, '4');
    assert.strictEqual(h.stockRefillFindExactPdf('jb-hr4', files), null);
});

test('builds the plan: valid rows, missing SKUs and skipped rows', () => {
    const plan = h.stockRefillBuildPlan([
        { row: 2, sku: 'jb-hr40', prints: '26' },
        { row: 3, sku: 'jb-bd96', prints: '0' },
        { row: 4, sku: 'jb-missing', prints: '10' },
        { row: 5, sku: 'jb-neg', prints: '-2' },
        { row: 6, sku: 'jb-text', prints: 'n/a' },
        { row: 7, sku: '', prints: '5' },
        { row: 8, sku: '', prints: '' }
    ], [
        { id: 'a', name: 'jb-hr40.pdf' },
        { id: 'b', name: 'jb-bd96.pdf' },
        { id: 'c', name: 'jb-missing-old.pdf' }
    ]);

    assert.deepStrictEqual(plan.items.map(item => [item.fileId, item.outName]), [
        ['a', 'jb-hr40 50 sets.pdf'],
        ['b', 'jb-bd96 25 sets.pdf']
    ]);
    assert.deepStrictEqual(plan.missing.map(item => [item.sku, item.rounded]), [['jb-missing', 25]]);
    assert.deepStrictEqual(plan.skipped.map(item => item.row), [5, 6, 7]);
});

test('splits pinset parts into max 150-page ranges', () => {
    assert.deepStrictEqual(h.stockRefillPinsetPartRanges(42), [
        { name: 'pinset-1set part1.pdf', start: 0, end: 42 }
    ]);
    assert.deepStrictEqual(h.stockRefillPinsetPartRanges(150), [
        { name: 'pinset-1set part1.pdf', start: 0, end: 150 }
    ]);

    const ranges = h.stockRefillPinsetPartRanges(320);
    assert.deepStrictEqual(ranges.map(range => range.name), [
        'pinset-1set part1.pdf',
        'pinset-1set part2.pdf',
        'pinset-1set part3.pdf'
    ]);
    assert.deepStrictEqual(ranges.map(range => range.end - range.start), [150, 150, 20]);
    assert.deepStrictEqual(ranges.map(range => range.start), [0, 150, 300]);

    assert.deepStrictEqual(h.stockRefillPinsetPartRanges(0), []);
});

test('names the totalpinset marker file', () => {
    assert.strictEqual(h.stockRefillTotalPinsetName(320), 'totalpinset=320.xyz');
});

test('composes ZIP entries with pinset parts, totalpinset, then renamed sets', () => {
    const parts = [
        { name: 'pinset-1set part1.pdf', data: new Uint8Array([1, 2, 3]) },
        { name: 'pinset-1set part2.pdf', data: new Uint8Array([4, 5]) }
    ];
    const entries = h.stockRefillComposeZipEntries(
        parts,
        42,
        [
            { fileId: 'a', outName: 'jb-hr40 50 sets.pdf' },
            { fileId: 'b', outName: 'jb-bd96 25 sets.pdf' },
            { fileId: 'c', outName: 'jb-hr40 50 sets.pdf' },
            { fileId: 'missing', outName: 'jb-missing 25 sets.pdf' }
        ],
        new Map([
            ['a', new Uint8Array([10])],
            ['b', new Uint8Array([11])],
            ['c', new Uint8Array([12])]
        ])
    );

    assert.deepStrictEqual(entries.map(entry => entry.name), [
        'pinset-1set part1.pdf',
        'pinset-1set part2.pdf',
        'totalpinset=42.xyz',
        'jb-hr40 50 sets.pdf',
        'jb-bd96 25 sets.pdf'
    ]);
    assert.strictEqual(entries[0].data, parts[0].data);
    assert.strictEqual(entries[1].data, parts[1].data);
    assert.deepStrictEqual([...entries[2].data], [104, 101, 108, 108, 111]);
    assert.deepStrictEqual([...entries[3].data], [10]);
    assert.deepStrictEqual([...entries[4].data], [11]);
});

test('compose with totalPages 0 has no totalpinset entry', () => {
    const entries = h.stockRefillComposeZipEntries([], 0, [], new Map());
    assert.deepStrictEqual(entries, []);
});

test('ZIP name is stock-refill_YYYY-MM-DD.zip', () => {
    assert.strictEqual(h.stockRefillZipName(new Date(2026, 11, 3)), 'stock-refill_2026-12-03.zip');
});

console.log(`\n${passed} tests passed\n`);
