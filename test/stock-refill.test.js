/**
 * Tests for the Stock Refill ZIP tab (browser port of stock_refil_pages.py)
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
    'stockRefillSplitPlan',
    'stockRefillTotalPinsetName',
    'stockRefillSortPinsetFiles',
    'stockRefillZipName'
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

test('splits pinset pages into 150-page parts with Python names', () => {
    assert.deepStrictEqual(h.stockRefillSplitPlan(0, 150), []);
    assert.deepStrictEqual(h.stockRefillSplitPlan(150, 150), [{ name: 'pinset-1set part1.pdf', start: 0, end: 150 }]);
    assert.deepStrictEqual(h.stockRefillSplitPlan(151, 150).map(part => [part.name, part.start, part.end]), [
        ['pinset-1set part1.pdf', 0, 150],
        ['pinset-1set part2.pdf', 150, 151]
    ]);
    assert.strictEqual(h.stockRefillSplitPlan(451, 150).length, 4);
    assert.strictEqual(h.stockRefillTotalPinsetName(451), 'totalpinset=451.xyz');
});

test('pinset merge order is by file name and skips merged_document.pdf', () => {
    const sorted = h.stockRefillSortPinsetFiles([
        { name: 'b.pdf' }, { name: 'merged_document.pdf' }, { name: 'A.pdf' }, { name: 'notes.txt' }, { name: 'c.PDF' }
    ]);
    assert.deepStrictEqual(sorted.map(file => file.name), ['A.pdf', 'b.pdf', 'c.PDF']);
});

test('ZIP name is stock-refill_YYYY-MM-DD.zip', () => {
    assert.strictEqual(h.stockRefillZipName(new Date(2026, 11, 3)), 'stock-refill_2026-12-03.zip');
});

console.log(`\n${passed} tests passed\n`);
