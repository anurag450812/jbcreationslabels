const assert = require('assert');

(async () => {
    const core = await import('../netlify/lib/drive-core.mjs');

    let passed = 0;
    async function test(name, fn) {
        try {
            await fn();
            passed += 1;
            console.log('ok - ' + name);
        } catch (error) {
            console.error('not ok - ' + name);
            console.error(error && error.stack ? error.stack : error);
            process.exit(1);
        }
    }

    function fromB64Url(value) {
        return Buffer.from(value.replace(/-/g, '+').replace(/_/g, '/'), 'base64');
    }

    async function makePem() {
        const pair = await crypto.subtle.generateKey(
            {
                name: 'RSASSA-PKCS1-v1_5',
                modulusLength: 2048,
                publicExponent: new Uint8Array([1, 0, 1]),
                hash: 'SHA-256'
            },
            true,
            ['sign', 'verify']
        );
        const pkcs8 = new Uint8Array(await crypto.subtle.exportKey('pkcs8', pair.privateKey));
        const pem = `-----BEGIN PRIVATE KEY-----\n${Buffer.from(pkcs8).toString('base64')}\n-----END PRIVATE KEY-----`;
        return { pair, pem };
    }

    await test('skuKeyFor normalizes names', async () => {
        assert.strictEqual(core.skuKeyFor('JB-CH-RK77.pdf'), 'jb-ch-rk77');
        assert.strictEqual(core.skuKeyFor('a b.PDF'), 'ab');
    });

    await test('isValidFileId rejects unsafe ids', async () => {
        assert.strictEqual(core.isValidFileId('1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU'), true);
        for (const id of ['../etc', '', 'a', 'abc/def', null]) {
            assert.strictEqual(core.isValidFileId(id), false, String(id));
        }
    });

    await test('isAllowedParent checks membership', async () => {
        const set = new Set(['F']);
        assert.strictEqual(core.isAllowedParent(['x', 'F'], set), true);
        assert.strictEqual(core.isAllowedParent(['x'], set), false);
        assert.strictEqual(core.isAllowedParent(undefined, set), false);
    });

    await test('fileCacheControl picks immutable only when versioned', async () => {
        assert.ok(core.fileCacheControl('2026-01-01T00:00:00Z').includes('immutable'));
        assert.ok(core.fileCacheControl('').includes('max-age=300'));
    });

    await test('parseServiceAccount rejects invalid configurations without leaking input', async () => {
        const inputs = [
            'not base64 !!!',
            Buffer.from(JSON.stringify({ type: 'user', client_email: 'a@b.c', private_key: '-----BEGIN PRIVATE KEY-----x' })).toString('base64'),
            Buffer.from(JSON.stringify({ type: 'service_account', client_email: 'a@b.c', private_key: 'nope' })).toString('base64')
        ];
        for (const input of inputs) {
            assert.throws(() => core.parseServiceAccount(input), (error) => {
                assert.strictEqual(error.message, 'Invalid service account configuration');
                assert.ok(!error.message.includes(input));
                return true;
            });
        }
    });

    await test('signJwt produces a verifiable RS256 token', async () => {
        const { pair, pem } = await makePem();
        const nowSec = 1700000000;
        const jwt = await core.signJwt({ client_email: 'svc@example.com', private_key: pem }, nowSec);
        const parts = jwt.split('.');
        assert.strictEqual(parts.length, 3);
        const signature = fromB64Url(parts[2]);
        const verified = await crypto.subtle.verify(
            'RSASSA-PKCS1-v1_5',
            pair.publicKey,
            signature,
            new TextEncoder().encode(`${parts[0]}.${parts[1]}`)
        );
        assert.strictEqual(verified, true);
        const claims = JSON.parse(fromB64Url(parts[1]).toString('utf8'));
        assert.strictEqual(claims.iss, 'svc@example.com');
        assert.strictEqual(claims.scope, core.DRIVE_SCOPE);
        assert.strictEqual(claims.aud, core.TOKEN_URL);
        assert.strictEqual(claims.exp - claims.iat, 3600);
    });

    await test('drive handler enforces device, method, config, id and path', async () => {
        const verifyFalse = async () => false;
        const verifyTrue = async () => true;
        const client = {
            configured: true,
            listAll: async () => [],
            fetchFile: async () => ({ status: 404 })
        };
        const makeRequest = (path, method = 'GET') => new Request('https://example.com' + path, { method });
        const jsonType = (res) => (res.headers.get('content-type') || '').includes('application/json');

        let handler = core.createDriveHandler({ client, verifyDevice: verifyFalse });
        let res = await handler(makeRequest('/api/drive/list'));
        assert.strictEqual(res.status, 401);

        handler = core.createDriveHandler({ client, verifyDevice: verifyTrue });
        res = await handler(makeRequest('/api/drive/list', 'POST'));
        assert.strictEqual(res.status, 405);

        handler = core.createDriveHandler({ client: null, verifyDevice: verifyTrue });
        res = await handler(makeRequest('/api/drive/list'));
        assert.strictEqual(res.status, 503);

        handler = core.createDriveHandler({ client, verifyDevice: verifyTrue });
        res = await handler(makeRequest('/api/drive/file/..%2Fx'));
        assert.strictEqual(res.status, 400);

        res = await handler(makeRequest('/api/drive/unknown'));
        assert.strictEqual(res.status, 404);
        assert.ok(jsonType(res));

        res = await handler(makeRequest('/api/drive/list'));
        assert.strictEqual(res.status, 200);
        const body = await res.json();
        assert.strictEqual(body.success, true);
        assert.strictEqual(body.count, 0);
        assert.strictEqual(body.source, 'drive-api');
    });

    await test('createDriveClient lists, caches token and guards parents', async () => {
        const { pem } = await makePem();
        const saJsonB64 = Buffer.from(JSON.stringify({
            type: 'service_account',
            client_email: 'svc@example.com',
            private_key: pem
        })).toString('base64');

        const ROOT = core.DRIVE_FOLDER_ID;
        const ROOT_PDF = { id: 'ROOTFILE0001', name: 'Root SKU.pdf', size: '111', mimeType: 'application/pdf', modifiedTime: '2026-01-01T00:00:00Z', parents: [ROOT] };
        const SUB_FOLDER = { id: 'SUB', name: 'Subfolder', mimeType: 'application/vnd.google-apps.folder', parents: [ROOT] };
        const SUB_PDF = { id: 'SUBFILE0001', name: 'Sub.PDF', size: '222', mimeType: 'application/pdf', modifiedTime: '2026-01-02T00:00:00Z', parents: ['SUB'] };

        let tokenCalls = 0;
        const fakeFetch = async (input, init) => {
            const url = new URL(String(input));
            if (url.href === core.TOKEN_URL) {
                tokenCalls += 1;
                return new Response(JSON.stringify({ access_token: 't', expires_in: 3600 }), { status: 200 });
            }
            if (url.pathname === '/drive/v3/files') {
                const q = url.searchParams.get('q') || '';
                if (q.includes(`'${ROOT}' in parents`)) {
                    return new Response(JSON.stringify({ files: [ROOT_PDF, SUB_FOLDER] }), { status: 200 });
                }
                if (q.includes("'SUB' in parents")) {
                    return new Response(JSON.stringify({ files: [SUB_PDF] }), { status: 200 });
                }
                return new Response(JSON.stringify({ files: [] }), { status: 200 });
            }
            const fileMatch = /^\/drive\/v3\/files\/([^/]+)$/.exec(url.pathname);
            if (fileMatch) {
                const id = fileMatch[1];
                if (url.searchParams.get('alt') === 'media') {
                    return new Response('%PDF-1.4 fake', {
                        status: 200,
                        headers: { 'content-type': 'application/pdf', 'content-length': '13' }
                    });
                }
                if (id === 'SUBFILE0001') {
                    return new Response(JSON.stringify({ ...SUB_PDF, trashed: false }), { status: 200 });
                }
                if (id === 'OTHERFILE001') {
                    return new Response(JSON.stringify({ id, name: 'other.pdf', parents: ['OTHER'], mimeType: 'application/pdf', trashed: false }), { status: 200 });
                }
                return new Response(JSON.stringify({ error: { code: 404 } }), { status: 404 });
            }
            return new Response('not found', { status: 404 });
        };

        const client = core.createDriveClient({ saJsonB64, fetchImpl: fakeFetch });
        assert.strictEqual(client.configured, true);

        const first = await client.listAll(true);
        const second = await client.listAll(true);
        assert.strictEqual(first.length, 2);
        assert.deepStrictEqual(first.map((entry) => entry.id), ['ROOTFILE0001', 'SUBFILE0001']);
        assert.strictEqual(first[0].skuKey, 'rootsku');
        assert.strictEqual(first[0].webViewLink, 'https://drive.google.com/file/d/ROOTFILE0001/view?usp=drivesdk');
        assert.strictEqual(second.length, 2);
        assert.strictEqual(tokenCalls, 1);

        const allowed = await client.fetchFile('SUBFILE0001');
        assert.strictEqual(allowed.status, 200);
        assert.ok(allowed.body);
        assert.strictEqual(allowed.contentLength, '13');
        assert.strictEqual(await new Response(allowed.body).text(), '%PDF-1.4 fake');

        const forbidden = await client.fetchFile('OTHERFILE001');
        assert.strictEqual(forbidden.status, 403);

        const missing = await client.fetchFile('MISSING0001');
        assert.strictEqual(missing.status, 404);
    });

    console.log(`\n${passed} tests passed\n`);
})().catch((error) => {
    console.error(error && error.stack ? error.stack : error);
    process.exit(1);
});
