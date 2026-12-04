export const DRIVE_FOLDER_ID = '1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU';
export const DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.readonly';
export const TOKEN_URL = 'https://oauth2.googleapis.com/token';
export const INDEX_MAX_AGE_MS = 5 * 60 * 1000;
export const INDEX_KEY = 'drive-index-v1';
const FOLDER_MIME = 'application/vnd.google-apps.folder';
const encoder = new TextEncoder();
const decoder = new TextDecoder();

export function skuKeyFor(name) {
  return String(name || '').toLowerCase().replace(/\.pdf$/i, '').replace(/\s+/g, '');
}

export function toListingEntry(f) {
  return {
    id: f.id,
    name: f.name,
    skuKey: skuKeyFor(f.name),
    size: Number(f.size) || 0,
    mimeType: f.mimeType,
    modifiedTime: f.modifiedTime || '',
    webViewLink: `https://drive.google.com/file/d/${f.id}/view?usp=drivesdk`,
  };
}

export function isValidFileId(id) {
  return typeof id === 'string' && /^[A-Za-z0-9_-]{10,200}$/.test(id);
}

export function isAllowedParent(parents, allowedSet) {
  return Array.isArray(parents) && parents.some((p) => allowedSet.has(p));
}

export function base64UrlEncode(input) {
  const bytes = typeof input === 'string'
    ? encoder.encode(input)
    : input instanceof Uint8Array
      ? input
      : new Uint8Array(input);
  let binary = '';
  for (let i = 0; i < bytes.length; i += 1) binary += String.fromCharCode(bytes[i]);
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

export function parseServiceAccount(b64) {
  try {
    const binary = atob(b64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
    const json = JSON.parse(decoder.decode(bytes));
    if (
      json.type !== 'service_account'
      || typeof json.client_email !== 'string'
      || typeof json.private_key !== 'string'
      || !json.private_key.includes('PRIVATE KEY')
    ) {
      throw new Error('invalid');
    }
    return { client_email: json.client_email, private_key: json.private_key };
  } catch (error) {
    throw new Error('Invalid service account configuration');
  }
}

export function buildJwtClaims(email, nowSec) {
  return { iss: email, scope: DRIVE_SCOPE, aud: TOKEN_URL, iat: nowSec, exp: nowSec + 3600 };
}

export function pemToPkcs8(pem) {
  const clean = String(pem || '')
    .replace(/-----BEGIN [^-]+-----/g, '')
    .replace(/-----END [^-]+-----/g, '')
    .replace(/\s+/g, '');
  const binary = atob(clean);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

export async function signJwt(sa, nowSec) {
  const header = base64UrlEncode(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claims = base64UrlEncode(JSON.stringify(buildJwtClaims(sa.client_email, nowSec)));
  const key = await crypto.subtle.importKey(
    'pkcs8',
    pemToPkcs8(sa.private_key),
    { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' },
    false,
    ['sign'],
  );
  const signature = await crypto.subtle.sign('RSASSA-PKCS1-v1_5', key, encoder.encode(`${header}.${claims}`));
  return `${header}.${claims}.${base64UrlEncode(new Uint8Array(signature))}`;
}

export function createDriveClient({ saJsonB64, fetchImpl = fetch, now = () => Date.now() }) {
  let sa;
  let saParsed = false;
  let token = { value: '', expiresAt: 0 };
  let tokenInflight = null;

  function getServiceAccount() {
    if (!saParsed) {
      saParsed = true;
      try {
        sa = saJsonB64 ? parseServiceAccount(saJsonB64) : null;
      } catch (error) {
        sa = null;
      }
    }
    return sa;
  }

  function invalidateToken() {
    token = { value: '', expiresAt: 0 };
  }

  async function getToken(force = false) {
    const t = now();
    if (!force && token.value && t < token.expiresAt - 5 * 60 * 1000) return token.value;
    if (tokenInflight) return tokenInflight;
    tokenInflight = (async () => {
      const serviceAccount = getServiceAccount();
      if (!serviceAccount) throw new Error('Drive fast path not configured');
      const assertion = await signJwt(serviceAccount, Math.floor(Date.now() / 1000)) /* JWT iat must be real time; now() only drives the cache */;
      const body = new URLSearchParams({
        grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
        assertion,
      }).toString();
      const res = await fetchImpl(TOKEN_URL, {
        method: 'POST',
        headers: { 'content-type': 'application/x-www-form-urlencoded' },
        body,
      });
      let data = null;
      try {
        data = await res.json();
      } catch (error) {
        data = null;
      }
      if (!data || typeof data.access_token !== 'string' || !data.access_token) {
        throw new Error(`token request failed: ${res.status}`);
      }
      const lifetime = Number(data.expires_in) || 3600;
      token = { value: data.access_token, expiresAt: now() + lifetime * 1000 };
      return token.value;
    })().catch((error) => {
      invalidateToken();
      throw error;
    }).finally(() => {
      tokenInflight = null;
    });
    return tokenInflight;
  }

  async function tokenInfo() {
    const accessToken = await getToken();
    return { accessToken, expiresAt: token.expiresAt };
  }

  async function driveGet(path, params = {}) {
    const query = new URLSearchParams();
    Object.keys(params || {}).forEach((key) => {
      if (params[key] !== undefined && params[key] !== null) query.set(key, String(params[key]));
    });
    query.set('supportsAllDrives', 'true');
    const url = `https://www.googleapis.com/drive/v3/${path}?${query.toString()}`;
    let res = await fetchImpl(url, {
      headers: { authorization: `Bearer ${await getToken()}` },
    });
    if (res.status === 401) {
      invalidateToken();
      res = await fetchImpl(url, {
        headers: { authorization: `Bearer ${await getToken(true)}` },
      });
    }
    return res;
  }

  async function listChildren(folderId) {
    const files = [];
    const folders = [];
    let pageToken = '';
    do {
      const params = {
        q: `'${folderId}' in parents and trashed=false and (mimeType='application/pdf' or mimeType='${FOLDER_MIME}')`,
        pageSize: 1000,
        fields: 'nextPageToken,files(id,name,size,mimeType,modifiedTime,parents)',
        includeItemsFromAllDrives: true,
      };
      if (pageToken) params.pageToken = pageToken;
      const res = await driveGet('files', params);
      if (!res.ok) throw new Error(`Drive list failed: ${res.status}`);
      const data = await res.json();
      const items = Array.isArray(data.files) ? data.files : [];
      items.forEach((item) => {
        if (item.mimeType === FOLDER_MIME) folders.push(item.id);
        else files.push(item);
      });
      pageToken = data.nextPageToken || '';
    } while (pageToken);
    return { files, folders };
  }

  async function listAll() {
    let level = [DRIVE_FOLDER_ID];
    const folderSet = new Set([DRIVE_FOLDER_ID]);
    const entries = [];
    while (level.length) {
      const results = await Promise.all(level.map((folderId) => listChildren(folderId)));
      results.forEach((result) => {
        result.files.forEach((file) => entries.push(toListingEntry(file)));
      });
      const next = [];
      results.forEach((result) => {
        result.folders.forEach((folderId) => {
          if (folderSet.has(folderId)) return;
          folderSet.add(folderId);
          next.push(folderId);
        });
      });
      level = next;
    }
    return entries;
  }

  return {
    get configured() {
      return !!getServiceAccount();
    },
    getToken,
    tokenInfo,
    invalidateToken,
    driveGet,
    listChildren,
    listAll,
  };
}

export async function refreshIndex(client, store) {
  const files = await client.listAll();
  const value = { files, savedAt: Date.now() };
  try {
    await store.setJSON(INDEX_KEY, value);
  } catch (error) {
  }
  return value;
}

export async function getIndex({ client, store, force, waitUntil, now = () => Date.now() }) {
  if (!force && store) {
    let cached = null;
    try {
      cached = await store.get(INDEX_KEY, { type: 'json' });
    } catch (error) {
      cached = null;
    }
    if (cached && Array.isArray(cached.files) && cached.files.length) {
      const stale = now() - cached.savedAt > INDEX_MAX_AGE_MS;
      if (stale && waitUntil) {
        const p = refreshIndex(client, store).catch(() => {});
        waitUntil(p);
      }
      return { ...cached, stale };
    }
  }
  return refreshIndex(client, store || { setJSON: async () => {} });
}

export function createDriveHandler({ client, verifyDevice, store = null, waitUntil = null, now = () => Date.now() }) {
  return async function handler(request) {
    function json(obj, status) {
      return new Response(JSON.stringify(obj), {
        status,
        headers: {
          'content-type': 'application/json; charset=utf-8',
          'cache-control': 'no-store',
          'x-content-type-options': 'nosniff',
        },
      });
    }

    try {
      if (!(await verifyDevice(request))) return json({ success: false, message: 'Device not approved' }, 401);
      if (request.method !== 'GET') return json({ success: false, message: 'Method not allowed' }, 405);
      if (!client || !client.configured) return json({ success: false, message: 'Drive fast path not configured' }, 503);

      const url = new URL(request.url);
      const path = url.pathname;

      if (path === '/api/drive/token') {
        const t = await client.tokenInfo();
        return json({ success: true, accessToken: t.accessToken, expiresAt: t.expiresAt }, 200);
      }

      if (path === '/api/drive/list') {
        const force = url.searchParams.get('refresh') === '1';
        const idx = await getIndex({ client, store, force, waitUntil, now });
        return json({
          success: true,
          message: 'PDFs listed successfully',
          files: idx.files,
          count: idx.files.length,
          savedAt: idx.savedAt,
          source: 'drive-index',
        }, 200);
      }

      return json({ success: false, message: 'Not found' }, 404);
    } catch (error) {
      console.error(error && error.message);
      return json({ success: false, message: 'Drive fast path error' }, 502);
    }
  };
}
