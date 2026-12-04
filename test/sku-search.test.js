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
    'skuSearchFindMatches'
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

console.log(`\n${passed} tests passed\n`);
