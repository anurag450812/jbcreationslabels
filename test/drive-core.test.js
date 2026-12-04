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

    async function makeServiceAccount() {
        const { pem } = await makePem();
        return Buffer.from(JSON.stringify({
            type: 'service_account',
            client_email: 'svc@example.com',
            private_key: pem
        })).toString('base64');
    }

    function makeStore(initialData) {
        const data = initialData ? JSON.parse(JSON.stringify(initialData)) : {};
        const store = {
            data,
            getCalls: 0,
            setCalls: 0,
            async get(key, options) {
                store.getCalls += 1;
                assert.strictEqual(options && options.type, 'json');
                return Object.prototype.hasOwnProperty.call(data, key) ? data[key] : null;
            },
            async setJSON(key, value) {
                store.setCalls += 1;
                data[key] = value;
            }
        };
        return store;
    }

    function makeIndexClient(files) {
        const client = {
            configured: true,
            listCalls: 0,
            tokenInfo: async () => ({ accessToken: 'tok', expiresAt: 1000 }),
            async listAll() {
                client.listCalls += 1;
                return files;
            }
        };
        return client;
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

    await test('cached token is reused until it expires', async () => {
        const saJsonB64 = await makeServiceAccount();
        let clock = 1000000;
        let tokenCalls = 0;
        const fakeFetch = async (input) => {
            const url = new URL(String(input));
            if (url.href === core.TOKEN_URL) {
                tokenCalls += 1;
                return new Response(JSON.stringify({ access_token: 't' + tokenCalls, expires_in: 3600 }), { status: 200 });
            }
            return new Response('not found', { status: 404 });
        };
        const client = core.createDriveClient({ saJsonB64, fetchImpl: fakeFetch, now: () => clock });

        const first = await client.tokenInfo();
        const second = await client.tokenInfo();
        assert.strictEqual(tokenCalls, 1);
        assert.strictEqual(first.accessToken, 't1');
        assert.strictEqual(second.accessToken, 't1');
        assert.strictEqual(first.expiresAt, 1000000 + 3600 * 1000);

        clock = first.expiresAt + 1;
        const third = await client.tokenInfo();
        assert.strictEqual(tokenCalls, 2);
        assert.strictEqual(third.accessToken, 't2');
    });

    await test('Drive 401 retries once with a fresh token', async () => {
        const saJsonB64 = await makeServiceAccount();
        let tokenCalls = 0;
        let listCalls = 0;
        const authSeen = [];
        const fakeFetch = async (input, init) => {
            const url = new URL(String(input));
            if (url.href === core.TOKEN_URL) {
                tokenCalls += 1;
                return new Response(JSON.stringify({ access_token: 't' + tokenCalls, expires_in: 3600 }), { status: 200 });
            }
            if (url.pathname === '/drive/v3/files') {
                listCalls += 1;
                authSeen.push(init && init.headers ? init.headers.authorization : '');
                if (listCalls === 1) return new Response('unauthorized', { status: 401 });
                return new Response(JSON.stringify({
                    files: [{
                        id: 'ROOTFILE0001',
                        name: 'Root SKU.pdf',
                        size: '111',
                        mimeType: 'application/pdf',
                        modifiedTime: '2026-01-01T00:00:00Z'
                    }]
                }), { status: 200 });
            }
            return new Response('not found', { status: 404 });
        };
        const client = core.createDriveClient({ saJsonB64, fetchImpl: fakeFetch, now: () => 1000000 });

        const files = await client.listAll();
        assert.strictEqual(files.length, 1);
        assert.strictEqual(files[0].id, 'ROOTFILE0001');
        assert.strictEqual(tokenCalls, 2);
        assert.deepStrictEqual(authSeen, ['Bearer t1', 'Bearer t2']);
    });

    await test('listAll walks the tree root first and maps listing entries', async () => {
        const saJsonB64 = await makeServiceAccount();
        const ROOT = core.DRIVE_FOLDER_ID;
        const ROOT_PDF = { id: 'ROOTFILE0001', name: 'Root SKU.pdf', size: '111', mimeType: 'application/pdf', modifiedTime: '2026-01-01T00:00:00Z', parents: [ROOT] };
        const SUB_FOLDER = { id: 'SUB', name: 'Subfolder', mimeType: 'application/vnd.google-apps.folder', parents: [ROOT] };
        const SUB_PDF = { id: 'SUBFILE0001', name: 'Sub.PDF', size: '222', mimeType: 'application/pdf', modifiedTime: '2026-01-02T00:00:00Z', parents: ['SUB'] };

        let tokenCalls = 0;
        const fakeFetch = async (input) => {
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
            return new Response('not found', { status: 404 });
        };

        const client = core.createDriveClient({ saJsonB64, fetchImpl: fakeFetch });
        assert.strictEqual(client.configured, true);

        const first = await client.listAll();
        const second = await client.listAll();
        assert.strictEqual(first.length, 2);
        assert.deepStrictEqual(first.map((entry) => entry.id), ['ROOTFILE0001', 'SUBFILE0001']);
        assert.strictEqual(first[0].skuKey, 'rootsku');
        assert.strictEqual(first[0].webViewLink, 'https://drive.google.com/file/d/ROOTFILE0001/view?usp=drivesdk');
        assert.strictEqual(second.length, 2);
        assert.strictEqual(tokenCalls, 1);
    });

    await test('drive handler enforces device, method, config, path and token', async () => {
        const verifyFalse = async () => false;
        const verifyTrue = async () => true;
        const client = {
            configured: true,
            tokenInfo: async () => ({ accessToken: 'access-123', expiresAt: 456 }),
            listAll: async () => []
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
        res = await handler(makeRequest('/api/drive/unknown'));
        assert.strictEqual(res.status, 404);
        assert.ok(jsonType(res));

        res = await handler(makeRequest('/api/drive/token'));
        assert.strictEqual(res.status, 200);
        const tokenBody = await res.json();
        assert.strictEqual(tokenBody.success, true);
        assert.strictEqual(tokenBody.accessToken, 'access-123');
        assert.strictEqual(tokenBody.expiresAt, 456);
    });

    await test('drive handler returns 502 JSON when listing throws', async () => {
        const originalError = console.error;
        console.error = () => {};
        try {
            const client = {
                configured: true,
                tokenInfo: async () => ({ accessToken: 'tok', expiresAt: 1 }),
                listAll: async () => { throw new Error('boom'); }
            };
            const handler = core.createDriveHandler({
                client,
                verifyDevice: async () => true,
                store: null,
                now: () => 0
            });
            const res = await handler(new Request('https://example.com/api/drive/list'));
            assert.strictEqual(res.status, 502);
            assert.ok((res.headers.get('content-type') || '').includes('application/json'));
            const body = await res.json();
            assert.strictEqual(body.success, false);
            assert.strictEqual(body.message, 'Drive fast path error');
        } finally {
            console.error = originalError;
        }
    });

    await test('index: empty store lists Drive and saves the index', async () => {
        const files = [{ id: 'F1', name: 'a.pdf' }];
        const client = makeIndexClient(files);
        const store = makeStore();
        const handler = core.createDriveHandler({
            client,
            store,
            verifyDevice: async () => true,
            now: () => 1000
        });

        const res = await handler(new Request('https://example.com/api/drive/list'));
        assert.strictEqual(res.status, 200);
        const body = await res.json();
        assert.strictEqual(body.source, 'drive-index');
        assert.strictEqual(body.count, 1);
        assert.deepStrictEqual(body.files, files);
        assert.strictEqual(client.listCalls, 1);
        assert.ok(store.data[core.INDEX_KEY]);
        assert.deepStrictEqual(store.data[core.INDEX_KEY].files, files);
        assert.strictEqual(typeof store.data[core.INDEX_KEY].savedAt, 'number');
    });

    await test('index: fresh store is served without calling Drive', async () => {
        const files = [{ id: 'F1', name: 'a.pdf' }];
        const client = makeIndexClient(files);
        const store = makeStore({ [core.INDEX_KEY]: { files, savedAt: 1000 } });
        const handler = core.createDriveHandler({
            client,
            store,
            verifyDevice: async () => true,
            now: () => 2000
        });

        const res = await handler(new Request('https://example.com/api/drive/list'));
        assert.strictEqual(res.status, 200);
        const body = await res.json();
        assert.strictEqual(client.listCalls, 0);
        assert.strictEqual(body.count, 1);
        assert.strictEqual(body.savedAt, 1000);
        assert.deepStrictEqual(body.files, files);
    });

    await test('index: stale store is served immediately and refreshed via waitUntil', async () => {
        const oldFiles = [{ id: 'OLD', name: 'old.pdf' }];
        const newFiles = [{ id: 'NEW', name: 'new.pdf' }];
        const client = makeIndexClient(newFiles);
        const store = makeStore({ [core.INDEX_KEY]: { files: oldFiles, savedAt: 0 } });
        let refresh = null;
        const handler = core.createDriveHandler({
            client,
            store,
            verifyDevice: async () => true,
            waitUntil: (p) => { refresh = p; },
            now: () => core.INDEX_MAX_AGE_MS + 1
        });

        const res = await handler(new Request('https://example.com/api/drive/list'));
        assert.strictEqual(res.status, 200);
        const body = await res.json();
        assert.deepStrictEqual(body.files, oldFiles);
        assert.strictEqual(body.count, 1);
        assert.ok(refresh && typeof refresh.then === 'function');

        await refresh;
        assert.strictEqual(client.listCalls, 1);
        assert.deepStrictEqual(store.data[core.INDEX_KEY].files, newFiles);
    });

    await test('index: refresh=1 forces a Drive listing', async () => {
        const oldFiles = [{ id: 'OLD', name: 'old.pdf' }];
        const newFiles = [{ id: 'NEW', name: 'new.pdf' }];
        const client = makeIndexClient(newFiles);
        const store = makeStore({ [core.INDEX_KEY]: { files: oldFiles, savedAt: 5000 } });
        const handler = core.createDriveHandler({
            client,
            store,
            verifyDevice: async () => true,
            now: () => 6000
        });

        const res = await handler(new Request('https://example.com/api/drive/list?refresh=1'));
        assert.strictEqual(res.status, 200);
        const body = await res.json();
        assert.strictEqual(client.listCalls, 1);
        assert.deepStrictEqual(body.files, newFiles);
        assert.deepStrictEqual(store.data[core.INDEX_KEY].files, newFiles);
    });

    await test('index: a throwing store.get still lists from Drive', async () => {
        const files = [{ id: 'F1', name: 'a.pdf' }];
        const client = makeIndexClient(files);
        const store = {
            data: {},
            async get() { throw new Error('blobs down'); },
            async setJSON(key, value) { this.data[key] = value; }
        };
        const handler = core.createDriveHandler({
            client,
            store,
            verifyDevice: async () => true,
            now: () => 1000
        });

        const res = await handler(new Request('https://example.com/api/drive/list'));
        assert.strictEqual(res.status, 200);
        const body = await res.json();
        assert.deepStrictEqual(body.files, files);
        assert.strictEqual(client.listCalls, 1);
    });

    console.log(`\n${passed} tests passed\n`);
})().catch((error) => {
    console.error(error && error.stack ? error.stack : error);
    process.exit(1);
});
