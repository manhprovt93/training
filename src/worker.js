const CERTS_URL = 'https://www.googleapis.com/oauth2/v3/certs';

const ALLOWED_FN = new Set([
  'getBootstrap', 'getTableData', 'getDashboardData', 'getChangeToken',
  'registerTraining', 'updateScoreFast', 'getLatestTrainingInfo',
]);

let certCache = { keys: [], expires: 0 };

export default {
  async fetch(request, env) {
    const url = new URL(request.url);

    if (url.pathname === '/config') {
      return json({ clientId: env.GOOGLE_CLIENT_ID, domain: env.ALLOWED_DOMAIN || '' });
    }
    if (url.pathname === '/api') return handleApi(request, env);

    return env.ASSETS.fetch(request);
  },
};

async function handleApi(request, env) {
  if (request.method !== 'POST') return json({ ok: false, message: 'Method not allowed' }, 405);

  const token = (request.headers.get('Authorization') || '').replace(/^Bearer\s+/i, '');
  let user;
  try {
    user = await verifyGoogleToken(token, env);
  } catch (e) {
    return json({ ok: false, message: e.message }, 401);
  }

  let body;
  try {
    body = await request.json();
  } catch {
    return json({ ok: false, message: 'Dữ liệu không hợp lệ' }, 400);
  }
  if (!body || !ALLOWED_FN.has(body.fn)) return json({ ok: false, message: 'Hàm không hợp lệ' }, 400);

  if (!env.API_SECRET) return json({ ok: false, message: 'Worker chưa có API_SECRET' }, 500);

  try {
    const res = await fetch(env.APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        secret: env.API_SECRET,
        email: user.email,
        fn: body.fn,
        payload: body.payload || {},
      }),
      redirect: 'follow',
    });
    const text = await res.text();
    try {
      return json(JSON.parse(text));
    } catch {
      // Apps Script trả HTML: thường do quyền truy cập chưa để "Anyone" hoặc sai URL
      return json({ ok: false, message: `Apps Script không trả JSON (HTTP ${res.status}). Kiểm tra bản triển khai.` }, 502);
    }
  } catch {
    return json({ ok: false, message: 'Không gọi được Apps Script' }, 502);
  }
}

async function verifyGoogleToken(token, env) {
  const parts = token.split('.');
  if (parts.length !== 3) throw new Error('Chưa đăng nhập');

  let header, claims, signature;
  try {
    header = JSON.parse(decodeText(parts[0]));
    claims = JSON.parse(decodeText(parts[1]));
    signature = decodeBytes(parts[2]);
  } catch {
    throw new Error('Token không hợp lệ');
  }
  if (header.alg !== 'RS256') throw new Error('Token không hợp lệ');

  const jwk = (await getGoogleKeys()).find((k) => k.kid === header.kid);
  if (!jwk) throw new Error('Token không hợp lệ');

  const key = await crypto.subtle.importKey(
    'jwk', jwk, { name: 'RSASSA-PKCS1-v1_5', hash: 'SHA-256' }, false, ['verify']
  );
  const valid = await crypto.subtle.verify(
    'RSASSA-PKCS1-v1_5', key, signature, new TextEncoder().encode(`${parts[0]}.${parts[1]}`)
  );
  if (!valid) throw new Error('Chữ ký token không hợp lệ');

  const now = Math.floor(Date.now() / 1000);
  if (claims.aud !== env.GOOGLE_CLIENT_ID) throw new Error('Token sai ứng dụng');
  if (!['accounts.google.com', 'https://accounts.google.com'].includes(claims.iss)) throw new Error('Token sai nguồn');
  if (!(claims.exp > now)) throw new Error('Phiên đăng nhập hết hạn');
  if (claims.email_verified !== true || !claims.email) throw new Error('Email chưa được xác minh');
  if (env.ALLOWED_DOMAIN && claims.hd !== env.ALLOWED_DOMAIN) {
    throw new Error(`Vui lòng dùng email @${env.ALLOWED_DOMAIN}`);
  }
  return { email: String(claims.email).toLowerCase() };
}

async function getGoogleKeys() {
  if (Date.now() < certCache.expires) return certCache.keys;
  const res = await fetch(CERTS_URL);
  if (!res.ok) throw new Error('Không lấy được khóa Google, thử lại');
  const maxAge = Number(/max-age=(\d+)/.exec(res.headers.get('Cache-Control') || '')?.[1] || 3600);
  certCache = { keys: (await res.json()).keys, expires: Date.now() + maxAge * 1000 };
  return certCache.keys;
}

function decodeBytes(s) {
  const b = atob(s.replace(/-/g, '+').replace(/_/g, '/'));
  return Uint8Array.from(b, (c) => c.charCodeAt(0));
}

function decodeText(s) {
  return new TextDecoder().decode(decodeBytes(s));
}

function json(data, status = 200) {
  return new Response(JSON.stringify(data), {
    status,
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
  });
}
