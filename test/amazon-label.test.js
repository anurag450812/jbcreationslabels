/**
 * Tests for Amazon label cropping helpers (SKU pairing, multi-page orders, quantities).
 * Run: node test/amazon-label.test.js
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

function quiet(fn) {
    const original = console.log;
    console.log = () => {};
    try {
        return fn();
    } finally {
        console.log = original;
    }
}

const fixtures = require('./fixtures/amazon-invoice-items.json');

const h = loadFunctions([
    'extractAmazonSKU',
    'extractAmazonLineItemQuantities',
    'parseAmazonInvoicePageInfo',
    'groupAmazonOrderPages',
    'buildAmazonLabelInfoText',
    'withAmazonOcrTimeout'
]);

test('extractAmazonSKU returns invoice-ordered SKUs with correct quantities', () => {
    const expected = {
        page2: [{ sku: 'jb-sv64', qty: '1' }, { sku: 'jb-bd40', qty: '1' }],
        page3: [],
        page5: [{ sku: 'jb-sv27', qty: '1' }],
        page9: [{ sku: 'jb-ch-fk17', qty: '2' }]
    };

    Object.keys(expected).forEach(key => {
        const result = quiet(() => h.extractAmazonSKU(fixtures[key]));
        assert.deepStrictEqual(result, expected[key], `${key} mismatch`);
    });
});

test('extractAmazonSKU finds a SKU split across newline-wrapped items', () => {
    const items = [
        { str: 'Tax Invoice/Bill of Supply/Cash Memo', transform: [1, 0, 0, 1, 10, 800] },
        { str: 'Description', transform: [1, 0, 0, 1, 50, 700] },
        { str: 'Qty ', transform: [1, 0, 0, 1, 380, 700] },
        { str: 'Product | B0TEST123 ( ', transform: [1, 0, 0, 1, 50, 650] },
        { str: 'jb-split )', transform: [1, 0, 0, 1, 50, 640] },
        { str: 'HSN:12345678', transform: [1, 0, 0, 1, 50, 630] }
    ];

    const result = quiet(() => h.extractAmazonSKU(items));
    assert.ok(result.some(entry => entry.sku === 'jb-split'), 'expected jb-split to be found');
});

test('extractAmazonLineItemQuantities returns one quantity per line item', () => {
    const page2 = quiet(() => h.extractAmazonLineItemQuantities(fixtures.page2));
    assert.deepStrictEqual(page2.map(String), ['1', '1']);

    const page9 = quiet(() => h.extractAmazonLineItemQuantities(fixtures.page9));
    assert.strictEqual(page9.length, 1);
    assert.strictEqual(String(page9[0]), '2');
});

test('parseAmazonInvoicePageInfo detects invoices and page numbers', () => {
    const invoice = h.parseAmazonInvoicePageInfo('Tax Invoice/Bill of Supply/Cash Memo\nPage 2 of 2');
    assert.strictEqual(invoice.isInvoice, true);
    assert.strictEqual(invoice.page, 2);
    assert.strictEqual(invoice.total, 2);

    const label = h.parseAmazonInvoicePageInfo('');
    assert.strictEqual(label.isInvoice, false);
    assert.strictEqual(label.page, null);
    assert.strictEqual(label.total, null);
});

test('groupAmazonOrderPages groups the 15-page Real Amazon layout into 7 orders', () => {
    const invoiceTexts = {
        1: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 2',
        2: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 2 of 2',
        4: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 1',
        6: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 1',
        8: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 1',
        10: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 1',
        12: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 1',
        14: 'Tax Invoice/Bill of Supply/Cash Memo\nPage 1 of 1'
    };

    const pageInfos = [];
    for (let i = 0; i < 15; i++) {
        pageInfos.push(h.parseAmazonInvoicePageInfo(invoiceTexts[i] || ''));
    }

    assert.deepStrictEqual(h.groupAmazonOrderPages(pageInfos), [
        { labelPageIdx: 0, invoicePageIdxs: [1, 2] },
        { labelPageIdx: 3, invoicePageIdxs: [4] },
        { labelPageIdx: 5, invoicePageIdxs: [6] },
        { labelPageIdx: 7, invoicePageIdxs: [8] },
        { labelPageIdx: 9, invoicePageIdxs: [10] },
        { labelPageIdx: 11, invoicePageIdxs: [12] },
        { labelPageIdx: 13, invoicePageIdxs: [14] }
    ]);
});

test('groupAmazonOrderPages falls back to pairs when no invoice text is readable', () => {
    const pageInfos = Array.from({ length: 5 }, () => h.parseAmazonInvoicePageInfo(''));
    assert.deepStrictEqual(h.groupAmazonOrderPages(pageInfos), [
        { labelPageIdx: 0, invoicePageIdxs: [1] },
        { labelPageIdx: 2, invoicePageIdxs: [3] },
        { labelPageIdx: 4, invoicePageIdxs: [] }
    ]);
});

test('buildAmazonLabelInfoText uses multi-qty marker and single-SKU format', () => {
    assert.strictEqual(
        h.buildAmazonLabelInfoText(
            [{ sku: 'jb-sv64', qty: '1' }, { sku: 'jb-bd40', qty: '1' }],
            1,
            '376168290134'
        ),
        'Multi Quantity Order | AWB: 376168290134'
    );

    assert.strictEqual(
        h.buildAmazonLabelInfoText([{ sku: 'jb-sv27', qty: '1' }], 1, 'X'),
        'SKU: jb-sv27 | AWB: X'
    );

    assert.strictEqual(
        h.buildAmazonLabelInfoText([{ sku: 'jb-ch-fk17', qty: '2' }], 2, 'X'),
        'Multi Quantity Order | AWB: X'
    );
});

(async () => {
    const fastResult = await h.withAmazonOcrTimeout(Promise.resolve('ok'), 1000);
    assert.strictEqual(fastResult, 'ok', 'fast promise should resolve');

    let timeoutError = null;
    try {
        await h.withAmazonOcrTimeout(new Promise(() => {}), 20);
    } catch (error) {
        timeoutError = error;
    }
    assert.ok(timeoutError, 'never-resolving promise should reject');
    assert.ok(/timed out/.test(timeoutError.message), 'error message should mention timed out');

    passed += 1;
    console.log('ok - withAmazonOcrTimeout resolves fast promises and times out slow ones');
    console.log(`\n${passed} tests passed\n`);
})().catch(error => {
    console.error(error);
    process.exit(1);
});
