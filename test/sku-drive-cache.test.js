/**
 * Tests for the SKU Drive persistent cache helpers
 * Run: node test/sku-drive-cache.test.js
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
        const ends = ['\nfunction ', '\nasync function ', '\nconst ', '\nlet ', '\nif ']
            .map(token => source.indexOf(token, start + marker.length))
            .filter(index => index !== -1);
        return source.slice(start, ends.length ? Math.min(...ends) : source.length);
    });
    return new Function(`${sources.join('\n')}\nreturn { ${names.join(', ')} };`)();
}

const h = loadFunctions([
    'skuDrivePdfCacheEntryUsable',
    'skuDrivePickCacheEvictions',
    'skuDriveListingIsFresh'
]);

test('cache entry is usable when sizes match or expected size is unknown', () => {
    const entry = { bytes: new Uint8Array([1, 2, 3]), size: 5 };
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable(entry, 5), true);
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable(entry, undefined), true);
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable(entry, null), true);
});

test('cache entry with size 0 is usable regardless of expected size', () => {
    const entry = { bytes: new Uint8Array([1, 2, 3]), size: 0 };
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable(entry, 999), true);
});

test('cache entry is not usable when size differs', () => {
    const entry = { bytes: new Uint8Array([1, 2, 3]), size: 5 };
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable(entry, 6), false);
});

test('cache entry is not usable when bytes are empty or entry is null', () => {
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable({ bytes: new Uint8Array(0), size: 5 }, 5), false);
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable({ bytes: null, size: 5 }, 5), false);
    assert.strictEqual(h.skuDrivePdfCacheEntryUsable(null, 5), false);
});

test('no evictions when total is under the cap', () => {
    const entries = [
        { key: 'a', size: 10, usedAt: 1 },
        { key: 'b', size: 20, usedAt: 2 }
    ];
    assert.deepStrictEqual(h.skuDrivePickCacheEvictions(entries, 60), []);
});

test('evicts oldest usedAt entries first until under the cap', () => {
    const entries = [
        { key: 'a', size: 40, usedAt: 3 },
        { key: 'b', size: 30, usedAt: 1 },
        { key: 'c', size: 30, usedAt: 2 }
    ];
    assert.deepStrictEqual(h.skuDrivePickCacheEvictions(entries, 60), ['b', 'c']);
});

test('eviction selection does not mutate the input entries', () => {
    const entries = [
        { key: 'a', size: 40, usedAt: 3 },
        { key: 'b', size: 30, usedAt: 1 },
        { key: 'c', size: 30, usedAt: 2 }
    ];
    const snapshot = entries.map(entry => ({ ...entry }));
    h.skuDrivePickCacheEvictions(entries, 60);
    assert.deepStrictEqual(entries, snapshot);
});

test('listing is fresh within the freshness window', () => {
    assert.strictEqual(h.skuDriveListingIsFresh(1000, 1500, 1000), true);
    assert.strictEqual(h.skuDriveListingIsFresh(1000, 1000, 1000), true);
});

test('listing is stale after the freshness window', () => {
    assert.strictEqual(h.skuDriveListingIsFresh(1000, 3000, 1000), false);
    assert.strictEqual(h.skuDriveListingIsFresh(1000, 2000, 1000), false);
});

test('listing is not fresh for NaN or future savedAt', () => {
    assert.strictEqual(h.skuDriveListingIsFresh(NaN, 1000, 1000), false);
    assert.strictEqual(h.skuDriveListingIsFresh(2000, 1000, 1000), false);
});

console.log(`\n${passed} tests passed\n`);
