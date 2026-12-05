/**
 * Tests for the SKU search helpers (normalize + match)
 * Run: node test/sku-search.test.js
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
    'skuSearchNormalize',
    'skuSearchFindMatches',
    'skuSearchBuildAddedCopy'
]);

test('normalizes SKUs by stripping .pdf and seller account prefixes', () => {
    assert.strictEqual(h.skuSearchNormalize('  JB-CH-RK77.pdf '), 'ch-rk77');
    assert.strictEqual(h.skuSearchNormalize('x-ch-rk77'), 'ch-rk77');
    assert.strictEqual(h.skuSearchNormalize('q-bd10'), 'bd10');
    assert.strictEqual(h.skuSearchNormalize('CH-RK77'), 'ch-rk77');
    assert.strictEqual(h.skuSearchNormalize('rk77'), 'rk77');
    assert.strictEqual(h.skuSearchNormalize('jb-x-rk77'), 'rk77');
    assert.strictEqual(h.skuSearchNormalize(null), '');
});

const files = [
    { id: '1', name: 'jb-rk77.pdf' },
    { id: '2', name: 'jb-ch-rk77.pdf' },
    { id: '3', name: 'x-ch-rk77.pdf' },
    { id: '4', name: 'jb-rk770.pdf' }
];

test('matches account-prefixed variants and never the wrong SKU', () => {
    ['ch-rk77', 'CH-RK77', 'jb-ch-rk77', 'x-ch-rk77 ', 'ch-rk77.pdf'].forEach(query => {
        const ids = h.skuSearchFindMatches(query, files).map(file => file.id);
        assert.ok(ids.includes('2'), `${query} should match id 2`);
        assert.ok(ids.includes('3'), `${query} should match id 3`);
        assert.ok(!ids.includes('1'), `${query} should not match id 1`);
        assert.ok(!ids.includes('4'), `${query} should not match id 4`);
    });
});

test('prefers jb- files for a non-prefixed query', () => {
    assert.strictEqual(h.skuSearchFindMatches('ch-rk77', files)[0].id, '2');
});

test('prefers the exact raw file name when the account prefix is given', () => {
    assert.strictEqual(h.skuSearchFindMatches('x-ch-rk77', files)[0].id, '3');
});

test('matches only the exact SKU, not substrings', () => {
    assert.deepStrictEqual(h.skuSearchFindMatches('rk77', files).map(file => file.id), ['1']);
    assert.deepStrictEqual(h.skuSearchFindMatches('rk7', files), []);
    assert.deepStrictEqual(h.skuSearchFindMatches('zz99', files), []);
});

test('empty input matches nothing', () => {
    assert.deepStrictEqual(h.skuSearchFindMatches('', files), []);
});

test('does not mutate the input array', () => {
    const original = files.slice();
    h.skuSearchFindMatches('ch-rk77', files);
    assert.deepStrictEqual(files, original);
});

test('builds a first added copy from a file name', () => {
    const existing = [];
    const result = h.skuSearchBuildAddedCopy({ id: 'f1', name: 'jb-ch-rk77.pdf' }, existing, 4);
    assert.strictEqual(result.copyCounter, 5);
    assert.deepStrictEqual(result.copy, {
        sku: 'jb-ch-rk77',
        copyIndex: 1,
        fileId: 'f1',
        fileName: 'jb-ch-rk77.pdf',
        thumbnailUrl: null,
        key: 'copy-5-f1-1'
    });
    assert.deepStrictEqual(existing, []);
});

test('increments copyIndex and reuses sku for same fileId', () => {
    const existing = [
        { sku: 'custom-sku', fileId: 'f1', fileName: 'jb-ch-rk77.pdf', copyIndex: 1, key: 'copy-1-f1-1' },
        { sku: 'other', fileId: 'f2', fileName: 'jb-zz99.pdf', copyIndex: 1, key: 'copy-2-f2-1' }
    ];
    const snapshot = JSON.parse(JSON.stringify(existing));
    const result = h.skuSearchBuildAddedCopy({ id: 'f1', name: 'jb-ch-rk77.pdf' }, existing, 9);
    assert.strictEqual(result.copyCounter, 10);
    assert.strictEqual(result.copy.sku, 'custom-sku');
    assert.strictEqual(result.copy.copyIndex, 2);
    assert.strictEqual(result.copy.fileId, 'f1');
    assert.strictEqual(result.copy.key, 'copy-10-f1-2');
    assert.deepStrictEqual(existing, snapshot);
});

test('starts at copyIndex 1 for a different fileId', () => {
    const existing = [
        { sku: 'custom-sku', fileId: 'f1', fileName: 'jb-ch-rk77.pdf', copyIndex: 2, key: 'copy-2-f1-2' }
    ];
    const result = h.skuSearchBuildAddedCopy({ id: 'f2', name: 'x-bd10.pdf' }, existing, 2);
    assert.strictEqual(result.copyCounter, 3);
    assert.strictEqual(result.copy.sku, 'x-bd10');
    assert.strictEqual(result.copy.copyIndex, 1);
    assert.strictEqual(result.copy.key, 'copy-3-f2-1');
});

console.log(`\n${passed} tests passed\n`);
