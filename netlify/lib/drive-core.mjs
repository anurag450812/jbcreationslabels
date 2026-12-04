export const DRIVE_FOLDER_ID = '1LcyWvc48OMt1AdNXNsNiQ_O9yjD1DdGU';
export const DRIVE_SCOPE = 'https://www.googleapis.com/auth/drive.readonly';
export const TOKEN_URL = 'https://oauth2.googleapis.com/token';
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

export function fileCacheControl(v) {
  return v ? 'private, max-age=31536000, immutable' : 'private, max-age=300';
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
  let allowedFolders = { set: null, at: 0 };
  let listing = { body: null, at: 0 };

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

  async function getToken() {
    const t = now();
    if (token.value && t < token.expiresAt - 5 * 60 * 1000) return token.value;
    if (tokenInflight) return tokenInflight;
    tokenInflight = (async () => {
      const serviceAccount = getServiceAccount();
      if (!serviceAccount) throw new Error('Drive fast path not configured');
      const assertion = await signJwt(serviceAccount, Math.floor(now() / 1000));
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
    })().finally(() => {
      tokenInflight = null;
    });
    return tokenInflight;
  }

  async function driveGet(path, params = {}) {
    const accessToken = await getToken();
    const query = new URLSearchParams();
    Object.keys(params || {}).forEach((key) => {
      if (params[key] !== undefined && params[key] !== null) query.set(key, String(params[key]));
    });
    query.set('supportsAllDrives', 'true');
    return fetchImpl(`https://www.googleapis.com/drive/v3/${path}?${query.toString()}`, {
      headers: { authorization: `Bearer ${accessToken}` },
    });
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

  async function listAll(force = false) {
    const t = now();
    if (!force && listing.body && t - listing.at < 60 * 1000) return listing.body;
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
    allowedFolders = { set: folderSet, at: t };
    folderSet.forEach((id) => knownInside.add(id));
    listing = { body: entries, at: now() };
    return entries;
  }

  async function allowedFolderSet(force = false) {
    const t = now();
    if (!force && allowedFolders.set && t - allowedFolders.at < 10 * 60 * 1000) return allowedFolders.set;
    await listAll(force);
    return allowedFolders.set;
  }

  // Folder ids known to be the test folder or one of its descendants.
  const knownInside = new Set([DRIVE_FOLDER_ID]);
  const knownOutside = new Map(); // folderId -> checkedAt

  // True when one of the parents is the test folder or (walking up at most
  // 8 levels) a descendant of it. Files directly in the test folder need no
  // extra request, so the first download on a cold edge instance stays fast.
  async function isInsideAllowedFolder(parents) {
    if (!Array.isArray(parents) || parents.length === 0) return false;
    if (parents.some((p) => knownInside.has(p))) return true;
    if (allowedFolders.set && isAllowedParent(parents, allowedFolders.set)) return true;
    for (const start of parents) {
      const outsideAt = knownOutside.get(start);
      if (outsideAt && now() - outsideAt < 10 * 60 * 1000) continue;
      const chain = [];
      let current = start;
      let inside = false;
      for (let depth = 0; depth < 8 && current; depth += 1) {
        if (knownInside.has(current)) { inside = true; break; }
        chain.push(current);
        const res = await driveGet(`files/${current}`, { fields: 'id,parents' });
        if (!res.ok) break;
        const info = await res.json();
        current = Array.isArray(info.parents) && info.parents.length ? info.parents[0] : '';
      }
      if (inside) {
        chain.forEach((id) => knownInside.add(id));
        return true;
      }
      knownOutside.set(start, now());
    }
    return false;
  }

  async function cancelBody(promise) {
    try {
      const res = await promise;
      if (res && res.body && typeof res.body.cancel === 'function') await res.body.cancel();
    } catch (error) {
    }
  }

  async function fetchFile(fileId) {
    const metaPromise = driveGet(`files/${fileId}`, { fields: 'id,name,parents,mimeType,size,modifiedTime,trashed' });
    const mediaPromise = driveGet(`files/${fileId}`, { alt: 'media' });
    mediaPromise.catch(() => {});
    let meta;
    try {
      meta = await metaPromise;
    } catch (error) {
      await cancelBody(mediaPromise);
      return { status: 502 };
    }
    if (!meta.ok) {
      await cancelBody(mediaPromise);
      return { status: meta.status === 404 ? 404 : 502 };
    }
    let m;
    try {
      m = await meta.json();
    } catch (error) {
      await cancelBody(mediaPromise);
      return { status: 502 };
    }
    if (m.trashed || m.mimeType !== 'application/pdf') {
      await cancelBody(mediaPromise);
      return { status: 403 };
    }
    if (!(await isInsideAllowedFolder(m.parents))) {
      await cancelBody(mediaPromise);
      return { status: 403 };
    }
    let media;
    try {
      media = await mediaPromise;
    } catch (error) {
      return { status: 502 };
    }
    if (!media.ok) return { status: 502 };
    return {
      status: 200,
      body: media.body,
      meta: m,
      contentLength: media.headers.get('content-length'),
    };
  }

  return {
    get configured() {
      return !!getServiceAccount();
    },
    getToken,
    driveGet,
    listChildren,
    listAll,
    allowedFolderSet,
    fetchFile,
  };
}

export function createDriveHandler({ client, verifyDevice }) {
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

      const path = new URL(request.url).pathname;

      if (path === '/api/drive/list') {
        const files = await client.listAll();
        return json({ success: true, message: 'PDFs listed successfully', files, count: files.length, source: 'drive-api' }, 200);
      }

      const fileMatch = /^\/api\/drive\/file\/([^/]+)$/.exec(path);
      if (fileMatch) {
        const id = decodeURIComponent(fileMatch[1]);
        if (!isValidFileId(id)) return json({ success: false, message: 'Invalid file id' }, 400);
        const r = await client.fetchFile(id);
        if (r.status !== 200) {
          const message = r.status === 403
            ? 'File not in the allowed folder'
            : r.status === 404
              ? 'File not found'
              : 'Drive fetch failed';
          return json({ success: false, message }, r.status);
        }
        return new Response(r.body, {
          status: 200,
          headers: {
            'content-type': 'application/pdf',
            ...(r.contentLength ? { 'content-length': r.contentLength } : {}),
            'cache-control': fileCacheControl(new URL(request.url).searchParams.get('v')),
            'x-drive-modified-time': r.meta.modifiedTime || '',
            'x-content-type-options': 'nosniff',
            'content-disposition': `inline; filename*=UTF-8''${encodeURIComponent(r.meta.name || 'file.pdf')}`,
          },
        });
      }

      return json({ success: false, message: 'Not found' }, 404);
    } catch (error) {
      console.error(error && error.message);
      return json({ success: false, message: 'Drive fast path error' }, 502);
    }
  };
}
