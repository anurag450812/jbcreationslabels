/**
 * Tests for SKU Drive automation order file parser
 * Run: node test/sku-drive-parser.test.js
 * 
 * Tests the browser-based order file parsing logic for Amazon, Meesho, and Flipkart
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

// File type identification (matching Python script logic)
function identifySkuDriveFileType(filename) {
    const lowerName = filename.toLowerCase();
    
    // Meesho: orders_ + date pattern
    if (lowerName.includes('orders_') && /\d{4}-\d{2}-\d{2}/.test(lowerName)) {
        return 'Meesho';
    }
    
    // Flipkart: order-csv
    if (lowerName.includes('order-csv')) {
        return 'Flipkart';
    }
    
    // Amazon: 10+ digit filename.txt
    if (/^\d{10,}\.txt$/i.test(filename)) {
        return 'Amazon';
    }
    
    return 'Unknown';
}

// SKU column finder (case-insensitive)
function findSkuColumn(columns, possibleSkuColumns) {
    const columnsLower = columns.map(c => c.toLowerCase());
    
    for (const possibleCol of possibleSkuColumns) {
        const index = columnsLower.indexOf(possibleCol);
        if (index !== -1) {
            return columns[index];
        }
    }
    
    return null;
}

// Meesho filter logic
function filterMeeshoRows(data, creditColumn, filterReasons) {
    return data.filter(row => {
        const creditValue = String(row[creditColumn] || '').trim().toLowerCase();
        return filterReasons.includes(creditValue);
    });
}

// STOCK ANALYSIS filter logic (matching Apps Script)
function filterStockAnalysisSkus(rows) {
    const filtered = [];
    
    // Skip header row (index 0), filter out blank SKUs, Grand Total, and non-positive quantities
    for (let i = 1; i < rows.length; i++) {
        const skuCell = String(rows[i][2] || '').trim(); // Column C
        const quantityCell = rows[i][3]; // Column D
        
        // Skip blank SKUs, "Grand Total", and non-positive quantities
        if (!skuCell || skuCell.toLowerCase() === 'grand total') continue;
        
        const quantity = Number(quantityCell);
        if (isNaN(quantity) || quantity <= 0) continue;
        
        filtered.push({
            sku: skuCell,
            quantity: quantity
        });
    }
    
    return filtered;
}

// Tests
test('identifies Meesho file by orders_ prefix and date', () => {
    assert.strictEqual(identifySkuDriveFileType('orders_2024-01-15.xlsx'), 'Meesho');
    assert.strictEqual(identifySkuDriveFileType('ORDERS_2024-12-25.csv'), 'Meesho');
    assert.strictEqual(identifySkuDriveFileType('orders.xlsx'), 'Unknown'); // No date
});

test('identifies Flipkart file by order-csv keyword', () => {
    assert.strictEqual(identifySkuDriveFileType('order-csv.csv'), 'Flipkart');
    assert.strictEqual(identifySkuDriveFileType('flipkart_order-csv_123.xlsx'), 'Flipkart');
    assert.strictEqual(identifySkuDriveFileType('ORDER-CSV.txt'), 'Flipkart');
});

test('identifies Amazon file by 10+ digit filename.txt', () => {
    assert.strictEqual(identifySkuDriveFileType('1234567890.txt'), 'Amazon');
    assert.strictEqual(identifySkuDriveFileType('12345678901234.txt'), 'Amazon');
    assert.strictEqual(identifySkuDriveFileType('123456789.txt'), 'Unknown'); // Only 9 digits
    assert.strictEqual(identifySkuDriveFileType('1234567890.csv'), 'Unknown'); // Wrong extension
});

test('returns Unknown for unrecognized files', () => {
    assert.strictEqual(identifySkuDriveFileType('random.xlsx'), 'Unknown');
    assert.strictEqual(identifySkuDriveFileType('data.csv'), 'Unknown');
});

test('finds SKU column case-insensitively', () => {
    const columns = ['Order ID', 'SKU', 'Quantity'];
    const possibleSkuColumns = ['sku', 'product id', 'item code'];
    
    assert.strictEqual(findSkuColumn(columns, possibleSkuColumns), 'SKU');
});

test('finds alternative SKU column names', () => {
    const columns1 = ['Order ID', 'Product ID', 'Quantity'];
    const columns2 = ['Order', 'Item Code', 'Price'];
    const columns3 = ['Order', 'Seller SKU', 'Price'];
    const possibleSkuColumns = ['sku', 'product id', 'item code', 'seller sku'];
    
    assert.strictEqual(findSkuColumn(columns1, possibleSkuColumns), 'Product ID');
    assert.strictEqual(findSkuColumn(columns2, possibleSkuColumns), 'Item Code');
    assert.strictEqual(findSkuColumn(columns3, possibleSkuColumns), 'Seller SKU');
});

test('returns null when no SKU column found', () => {
    const columns = ['Order ID', 'Price', 'Quantity'];
    const possibleSkuColumns = ['sku', 'product id', 'item code'];
    
    assert.strictEqual(findSkuColumn(columns, possibleSkuColumns), null);
});

test('filters Meesho rows by credit entry reason', () => {
    const data = [
        { 'SKU': 'jb-hr40', 'Reason for Credit Entry': 'PENDING' },
        { 'SKU': 'jb-hr41', 'Reason for Credit Entry': 'HOLD' },
        { 'SKU': 'jb-hr42', 'Reason for Credit Entry': 'CANCELLED' },
        { 'SKU': 'jb-hr43', 'Reason for Credit Entry': 'PENDING' }
    ];
    const creditColumn = 'Reason for Credit Entry';
    const filterReasons = ['pending', 'hold'];
    
    const filtered = filterMeeshoRows(data, creditColumn, filterReasons);
    
    assert.strictEqual(filtered.length, 3);
    assert.strictEqual(filtered[0].SKU, 'jb-hr40');
    assert.strictEqual(filtered[1].SKU, 'jb-hr41');
    assert.strictEqual(filtered[2].SKU, 'jb-hr43');
});

test('filters STOCK ANALYSIS rows correctly', () => {
    // Matching the structure from sample_sku.csv (Columns A, B, C, D)
    // Column C = SKU, Column D = Quantity
    const rows = [
        ['ColA', 'ColB', 'jb-ch-bd96', 'COUNTA of jb-ch-bd96'], // Header row
        ['', '', '', '0'],
        ['', '', '', '1'],
        ['', '', 'jb-ch-bd85', '1'],
        ['', '', 'jb-ch-bd96', '1'],
        ['', '', '', '3'],
        ['', '', 'jb-hr40', '43'],
        ['', '', 'jb-hr41', '2'],
        ['', '', '', '0'], // Zero quantity, should be filtered out
        ['', '', 'Grand Total', '318'] // Grand Total, should be filtered out
    ];
    
    const filtered = filterStockAnalysisSkus(rows);
    
    // Should skip header, blank SKUs, Grand Total, and zero/negative quantities
    assert.strictEqual(filtered.length, 4);
    assert.strictEqual(filtered[0].sku, 'jb-ch-bd85');
    assert.strictEqual(filtered[0].quantity, 1);
    assert.strictEqual(filtered[1].sku, 'jb-ch-bd96');
    assert.strictEqual(filtered[1].quantity, 1);
    assert.strictEqual(filtered[2].sku, 'jb-hr40');
    assert.strictEqual(filtered[2].quantity, 43);
    assert.strictEqual(filtered[3].sku, 'jb-hr41');
    assert.strictEqual(filtered[3].quantity, 2);
});

test('filters out blank SKU rows in STOCK ANALYSIS', () => {
    const rows = [
        ['ColA', 'ColB', 'SKU', 'Quantity'], // Header
        ['', '', '', '5'], // Blank SKU
        ['', '', '  ', '3'], // Whitespace SKU
        ['', '', 'jb-hr40', '10']
    ];
    
    const filtered = filterStockAnalysisSkus(rows);
    
    assert.strictEqual(filtered.length, 1);
    assert.strictEqual(filtered[0].sku, 'jb-hr40');
});

test('filters out Grand Total row in STOCK ANALYSIS', () => {
    const rows = [
        ['ColA', 'ColB', 'SKU', 'Quantity'], // Header
        ['', '', 'jb-hr40', '10'],
        ['', '', 'Grand Total', '100'],
        ['', '', 'jb-hr41', '5']
    ];
    
    const filtered = filterStockAnalysisSkus(rows);
    
    assert.strictEqual(filtered.length, 2);
    assert.strictEqual(filtered[0].sku, 'jb-hr40');
    assert.strictEqual(filtered[1].sku, 'jb-hr41');
});

test('filters out non-positive quantities in STOCK ANALYSIS', () => {
    const rows = [
        ['ColA', 'ColB', 'SKU', 'Quantity'], // Header
        ['', '', 'jb-hr40', '10'],
        ['', '', 'jb-hr41', '0'],
        ['', '', 'jb-hr42', '-5'],
        ['', '', 'jb-hr43', 'invalid'],
        ['', '', 'jb-hr44', '5']
    ];
    
    const filtered = filterStockAnalysisSkus(rows);
    
    assert.strictEqual(filtered.length, 2);
    assert.strictEqual(filtered[0].sku, 'jb-hr40');
    assert.strictEqual(filtered[0].quantity, 10);
    assert.strictEqual(filtered[1].sku, 'jb-hr44');
    assert.strictEqual(filtered[1].quantity, 5);
});

// SKU normalization and matching tests
function normalizeSkuForMatching(sku) {
    return sku.toLowerCase().replace(/\s+/g, '').replace(/^jb-/, '');
}

test('normalizes SKU for Drive PDF matching', () => {
    assert.strictEqual(normalizeSkuForMatching('JB-HR40'), 'hr40');
    assert.strictEqual(normalizeSkuForMatching('jb-hr40'), 'hr40');
    assert.strictEqual(normalizeSkuForMatching('HR40'), 'hr40');
    assert.strictEqual(normalizeSkuForMatching('  JB-HR40  '), 'hr40');
    assert.strictEqual(normalizeSkuForMatching('JB-BD 96'), 'bd96');
});

test('SKU matching between STOCK ANALYSIS and Drive PDFs', () => {
    const stockSkus = ['jb-hr40', 'JB-BD96', 'ml03'];
    const drivePdfs = [
        { name: 'jb-hr40.pdf', skuKey: 'jb-hr40' },
        { name: 'bd96.pdf', skuKey: 'bd96' },
        { name: 'JB-ML03.pdf', skuKey: 'jb-ml03' }
    ];
    
    // Normalize and match
    const matches = stockSkus.map(sku => {
        const normalized = normalizeSkuForMatching(sku);
        return drivePdfs.find(pdf => {
            const pdfNormalized = normalizeSkuForMatching(pdf.skuKey);
            return pdfNormalized === normalized;
        });
    });
    
    assert.ok(matches[0]); // jb-hr40 matches
    assert.ok(matches[1]); // JB-BD96 matches bd96.pdf
    assert.ok(matches[2]); // ml03 matches JB-ML03.pdf
});

function loadSkuDriveParsePdfName() {
    const source = fs.readFileSync(path.join(__dirname, '..', 'script.js'), 'utf8');
    const marker = 'function skuDriveParsePdfName(';
    const startIndex = source.indexOf(marker);

    if (startIndex === -1) {
        throw new Error('skuDriveParsePdfName was not found in script.js');
    }

    const nextFunctionIndex = source.indexOf('\nfunction ', startIndex + marker.length);
    const functionSource = source.slice(startIndex, nextFunctionIndex === -1 ? source.length : nextFunctionIndex);
    const factory = new Function(`${functionSource}\nreturn skuDriveParsePdfName;`);
    return factory();
}

const skuDriveParsePdfName = loadSkuDriveParsePdfName();

test('skuDriveParsePdfName groups standard file names', () => {
    assert.deepStrictEqual(skuDriveParsePdfName('jb-fr-pr03.pdf'), {
        prefix: 'jb-fr',
        subgroup: 'pr',
        classification: 'grouped'
    });

    assert.deepStrictEqual(skuDriveParsePdfName('jb-ch-rk01.pdf'), {
        prefix: 'jb-ch',
        subgroup: 'rk',
        classification: 'grouped'
    });

    assert.deepStrictEqual(skuDriveParsePdfName('jb-ch-rk31.pdf'), {
        prefix: 'jb-ch',
        subgroup: 'rk',
        classification: 'grouped'
    });

    assert.deepStrictEqual(skuDriveParsePdfName('jb-rk75.pdf'), {
        prefix: 'jb',
        subgroup: 'rk',
        classification: 'grouped'
    });

    assert.deepStrictEqual(skuDriveParsePdfName('jb-fr-pr03 - Copy.pdf'), {
        prefix: 'jb-fr',
        subgroup: 'pr',
        classification: 'grouped'
    });

    assert.deepStrictEqual(skuDriveParsePdfName('jb-ch-rk01 - Copy (2).pdf'), {
        prefix: 'jb-ch',
        subgroup: 'rk',
        classification: 'grouped'
    });

    assert.deepStrictEqual(skuDriveParsePdfName('jb-fr - pr03.pdf'), {
        prefix: 'jb',
        subgroup: 'fr',
        classification: 'grouped'
    });
});

test('skuDriveParsePdfName sends malformed names to unclassified', () => {
    assert.strictEqual(skuDriveParsePdfName('plainfile.pdf').classification, 'unclassified');
    assert.strictEqual(skuDriveParsePdfName('jb-fr-3.pdf').classification, 'unclassified');
    assert.strictEqual(skuDriveParsePdfName('-rk75.pdf').classification, 'unclassified');
    assert.strictEqual(skuDriveParsePdfName('jb - fr - pr03.pdf').classification, 'unclassified');
});

function loadSkuDriveNamedFunctions(names) {
    const source = fs.readFileSync(path.join(__dirname, '..', 'script.js'), 'utf8');
    const sources = names.map(name => {
        const marker = `function ${name}(`;
        const startIndex = source.indexOf(marker);

        if (startIndex === -1) {
            throw new Error(`${name} was not found in script.js`);
        }

        const nextFunctionIndex = source.indexOf('\nfunction ', startIndex + marker.length);
        return source.slice(startIndex, nextFunctionIndex === -1 ? source.length : nextFunctionIndex);
    });

    const factory = new Function(`${sources.join('\n')}\nreturn { ${names.join(', ')} };`);
    return factory();
}

const skuDriveHelpers = loadSkuDriveNamedFunctions([
    'skuDrivePickCopiesToMove',
    'skuDriveNormalizeSkuKey',
    'skuDriveGetNextCopyIndexBySku',
    'skuDriveComputePasteCopies'
]);

test('skuDrivePickCopiesToMove moves one copy per stacked card when Match is on', () => {
    const cards = [
        { id: 'a', copies: [{ key: 'a1' }, { key: 'a2' }, { key: 'a3' }] },
        { id: 'b', copies: [{ key: 'b1' }] }
    ];

    assert.deepStrictEqual(
        skuDriveHelpers.skuDrivePickCopiesToMove(cards, true).sort(),
        ['a3', 'b1']
    );
});

test('skuDrivePickCopiesToMove moves every copy when Match is off', () => {
    const cards = [
        { id: 'a', copies: [{ key: 'a1' }, { key: 'a2' }, { key: 'a3' }] },
        { id: 'b', copies: [{ key: 'b1' }] }
    ];

    assert.deepStrictEqual(
        skuDriveHelpers.skuDrivePickCopiesToMove(cards, false).sort(),
        ['a1', 'a2', 'a3', 'b1']
    );
});

test('skuDriveGetNextCopyIndexBySku continues per-SKU copy numbering', () => {
    const nextIndexes = skuDriveHelpers.skuDriveGetNextCopyIndexBySku([
        { sku: 'JB-HR40', copyIndex: 1 },
        { sku: 'jb-hr40', copyIndex: 3 },
        { sku: 'JB-BD96', copyIndex: 2 }
    ]);

    assert.strictEqual(nextIndexes.hr40, 3);
    assert.strictEqual(nextIndexes.bd96, 2);
});

test('skuDriveComputePasteCopies repeats clipboard counts on every paste', () => {
    const nextIndexes = skuDriveHelpers.skuDriveGetNextCopyIndexBySku([
        { sku: 'JB-HR40', copyIndex: 5 }
    ]);
    const clipboard = [
        { sku: 'JB-HR40', fileId: 'pdf-a', fileName: 'jb-hr40.pdf', count: 5 }
    ];

    const firstPaste = skuDriveHelpers.skuDriveComputePasteCopies(clipboard, nextIndexes);
    assert.strictEqual(firstPaste.length, 5);
    assert.deepStrictEqual(firstPaste.map(copy => copy.copyIndex), [6, 7, 8, 9, 10]);
    assert.strictEqual(nextIndexes.hr40, 10);

    const secondPaste = skuDriveHelpers.skuDriveComputePasteCopies(clipboard, nextIndexes);
    assert.strictEqual(secondPaste.length, 5);
    assert.deepStrictEqual(secondPaste.map(copy => copy.copyIndex), [11, 12, 13, 14, 15]);
    assert.strictEqual(nextIndexes.hr40, 15);
});

test('skuDriveComputePasteCopies handles individual cards and multiple SKUs', () => {
    const nextIndexes = skuDriveHelpers.skuDriveGetNextCopyIndexBySku([
        { sku: 'jb-hr40', copyIndex: 2 },
        { sku: 'jb-bd96', copyIndex: 1 }
    ]);
    const clipboard = [
        { sku: 'JB-HR40', fileId: 'pdf-a', fileName: 'jb-hr40.pdf', count: 1 },
        { sku: 'JB-BD96', fileId: 'pdf-b', fileName: 'jb-bd96.pdf', count: 3 }
    ];

    const pasted = skuDriveHelpers.skuDriveComputePasteCopies(clipboard, nextIndexes);

    assert.strictEqual(pasted.length, 4);
    assert.deepStrictEqual(pasted.filter(copy => copy.sku === 'JB-HR40').map(copy => copy.copyIndex), [3]);
    assert.deepStrictEqual(pasted.filter(copy => copy.sku === 'JB-BD96').map(copy => copy.copyIndex), [2, 3, 4]);
});

const skuDriveUndoHelpers = loadSkuDriveNamedFunctions([
    'skuDriveCloneWorkspaceState',
    'skuDrivePushUndoSnapshot',
    'skuDriveFormatPrefetchStatus'
]);

test('skuDriveCloneWorkspaceState deep-copies copies, dropped keys and batches', () => {
    const state = {
        expandedPdfs: [{ key: 'k1', sku: 'JB-HR40', copyIndex: 1 }],
        movedCopyKeys: new Set(['k1']),
        moveBatches: [{ keys: ['k1'], labels: ['hr40'] }],
        copyCounter: 4
    };
    const snapshot = skuDriveUndoHelpers.skuDriveCloneWorkspaceState(state);

    state.expandedPdfs[0].copyIndex = 9;
    state.expandedPdfs.push({ key: 'k2' });
    state.movedCopyKeys.add('k2');
    state.moveBatches[0].keys.push('k2');
    state.copyCounter = 10;

    assert.strictEqual(snapshot.expandedPdfs.length, 1);
    assert.strictEqual(snapshot.expandedPdfs[0].copyIndex, 1);
    assert.deepStrictEqual(snapshot.movedCopyKeys, ['k1']);
    assert.deepStrictEqual(snapshot.moveBatches[0].keys, ['k1']);
    assert.strictEqual(snapshot.copyCounter, 4);
});

test('skuDrivePushUndoSnapshot keeps only the most recent steps', () => {
    let stack = [];
    for (let i = 1; i <= 35; i++) {
        stack = skuDriveUndoHelpers.skuDrivePushUndoSnapshot(stack, { step: i }, 30);
    }

    assert.strictEqual(stack.length, 30);
    assert.strictEqual(stack[0].step, 6);
    assert.strictEqual(stack[29].step, 35);
});

test('skuDriveFormatPrefetchStatus shows cached progress then Ready', () => {
    assert.strictEqual(skuDriveUndoHelpers.skuDriveFormatPrefetchStatus(0, 0), '');
    assert.strictEqual(skuDriveUndoHelpers.skuDriveFormatPrefetchStatus(14, 38), 'Cached 14/38');
    assert.strictEqual(skuDriveUndoHelpers.skuDriveFormatPrefetchStatus(38, 38), 'Ready');
});

console.log(`\n${passed} tests passed\n`);
