/**
 * Tests for the SKU search note + download log helpers
 * Run: node test/sku-search-log.test.js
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
    'skuSearchLogAdd',
    'skuSearchNoteText'
]);

test('adds the newest entry first', () => {
    const first = { ok: true, text: 'a.pdf', at: 1 };
    const second = { ok: false, text: 'Not found: zz99', at: 2 };
    const log = h.skuSearchLogAdd([first], second);
    assert.deepStrictEqual(log, [second, first]);
});

test('caps the log at 10 entries by default', () => {
    let log = [];
    for (let index = 0; index < 15; index += 1) {
        log = h.skuSearchLogAdd(log, { ok: true, text: `f${index}.pdf`, at: index });
    }
    assert.strictEqual(log.length, 10);
    assert.strictEqual(log[0].text, 'f14.pdf');
    assert.strictEqual(log[9].text, 'f5.pdf');
});

test('honours a custom max', () => {
    let log = [];
    for (let index = 0; index < 6; index += 1) {
        log = h.skuSearchLogAdd(log, { ok: true, text: `f${index}.pdf`, at: index }, 3);
    }
    assert.deepStrictEqual(log.map(entry => entry.text), ['f5.pdf', 'f4.pdf', 'f3.pdf']);
});

test('does not mutate the input array', () => {
    const original = [{ ok: true, text: 'a.pdf', at: 1 }];
    const snapshot = original.slice();
    const log = h.skuSearchLogAdd(original, { ok: true, text: 'b.pdf', at: 2 });
    assert.deepStrictEqual(original, snapshot);
    assert.notStrictEqual(log, original);
});

test('ignores null entries', () => {
    const original = [{ ok: true, text: 'a.pdf', at: 1 }];
    const log = h.skuSearchLogAdd(original, null);
    assert.deepStrictEqual(log, original);
    assert.notStrictEqual(log, original);
});

test('builds note text for each state', () => {
    assert.strictEqual(h.skuSearchNoteText('searching', 'zz99'), 'Searching…');
    assert.strictEqual(h.skuSearchNoteText('found', 'jb-zz99.pdf'), 'Found & downloaded: jb-zz99.pdf');
    assert.strictEqual(h.skuSearchNoteText('added', 'jb-ch-rk77.pdf'), 'Added: jb-ch-rk77.pdf');
    assert.strictEqual(h.skuSearchNoteText('missing', 'zz99'), 'File not found: zz99');
    assert.strictEqual(h.skuSearchNoteText('error', 'boom'), 'Error: boom');
    assert.strictEqual(h.skuSearchNoteText('unknown', 'zz99'), '');
});

test('missing state includes the raw SKU', () => {
    assert.strictEqual(h.skuSearchNoteText('missing', 'zz99'), 'File not found: zz99');
});

console.log(`\n${passed} tests passed\n`);
