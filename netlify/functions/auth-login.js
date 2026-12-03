const crypto = require('crypto');

const SCRYPT_PARAMS = { N: 16384, r: 8, p: 1, keylen: 64 };

// Additional server-side admin accounts (salted scrypt + SHA-256 hashes; no plaintext credentials)
const ADDITIONAL_ADMINS = [
  {
    usernameSha256: '4581259010069b0aa5cf2ad2a112ddf918ee3c1c18b24419ebda21c947a3833e',
    salt: '135eb8db1c73e6c41159bc2899d9e638',
    scryptHash: '184aed1dbc42eeac491206f7085e6eebd7fed8d1bd5d9dd9e4146517c7833b10ae6a012a6f1fb93f83d527cb84ef66ce9ff375177536d82df18fc3b07c7c6c1b'
  }
];

function safeEqual(a, b) {
  const bufA = Buffer.from(String(a || ''), 'utf8');
  const bufB = Buffer.from(String(b || ''), 'utf8');
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

function verifyScryptPassword(password, saltHex, expectedHashHex) {
  const derived = crypto.scryptSync(
    Buffer.from(String(password || ''), 'utf8'),
    Buffer.from(saltHex, 'hex'),
    SCRYPT_PARAMS.keylen,
    { N: SCRYPT_PARAMS.N, r: SCRYPT_PARAMS.r, p: SCRYPT_PARAMS.p }
  );
  const expected = Buffer.from(expectedHashHex, 'hex');
  if (derived.length !== expected.length) return false;
  return crypto.timingSafeEqual(derived, expected);
}

function getEnvAccounts(env) {
  const admins = [];
  const addEnvAdmin = (username, password) => {
    const u = String(username || '').trim();
    const p = String(password || '');
    if (u && p) admins.push({ username: u, password: p, authMethod: 'netlify-env' });
  };

  addEnvAdmin(env.ADMIN_USERNAME, env.ADMIN_PASSWORD);

  for (const key of Object.keys(env)) {
    const match = key.match(/^ADMIN_USERNAME_(\d+)$/);
    if (match) {
      addEnvAdmin(env[key], env[`ADMIN_PASSWORD_${match[1]}`]);
    }
  }

  if (env.ADMIN_USERS) {
    try {
      const parsed = JSON.parse(env.ADMIN_USERS);
      if (Array.isArray(parsed)) {
        for (const entry of parsed) {
          if (entry && typeof entry === 'object') {
            addEnvAdmin(entry.username, entry.password);
          }
        }
      }
    } catch {
      // Ignore malformed ADMIN_USERS JSON
    }
  }

  const viewers = [];
  const viewerUser = String(env.USER_USERNAME || '').trim();
  const viewerPass = String(env.USER_PASSWORD || '');
  if (viewerUser && viewerPass) {
    viewers.push({ username: viewerUser, password: viewerPass, authMethod: 'netlify-env' });
  }

  return { admins, viewers };
}

function verifyCandidate(usernameInput, passwordInput, account) {
  if (!usernameInput) return false;
  const normalized = usernameInput.toLowerCase();
  let usernameMatched = false;

  if (account.usernameSha256) {
    const inputHash = crypto.createHash('sha256').update(normalized, 'utf8').digest();
    const expectedHash = Buffer.from(account.usernameSha256, 'hex');
    usernameMatched = inputHash.length === expectedHash.length && crypto.timingSafeEqual(inputHash, expectedHash);
  } else {
    usernameMatched = safeEqual(normalized, account.username.toLowerCase());
  }

  if (!usernameMatched) return false;
  if (account.scryptHash && account.salt) {
    return verifyScryptPassword(passwordInput, account.salt, account.scryptHash);
  }
  return safeEqual(passwordInput, account.password);
}

exports.handler = async (event) => {
  const headers = {
    'Content-Type': 'application/json',
    'Cache-Control': 'no-store'
  };

  if (event.httpMethod === 'OPTIONS') {
    return { statusCode: 204, headers, body: '' };
  }

  if (event.httpMethod !== 'POST') {
    return {
      statusCode: 405,
      headers,
      body: JSON.stringify({ authenticated: false, error: 'Method not allowed' })
    };
  }

  let body = {};
  try {
    body = JSON.parse(event.body || '{}');
  } catch {
    return {
      statusCode: 400,
      headers,
      body: JSON.stringify({ authenticated: false, error: 'Invalid JSON payload' })
    };
  }

  const usernameInput = String(body.username || '').trim();
  const passwordInput = String(body.password || '');

  const { admins: envAdmins, viewers } = getEnvAccounts(process.env);
  const allAdmins = [
    ...envAdmins,
    ...ADDITIONAL_ADMINS.map((a) => ({ ...a, authMethod: 'netlify-function' }))
  ];

  if (allAdmins.length === 0) {
    return {
      statusCode: 503,
      headers,
      body: JSON.stringify({
        authenticated: false,
        error: 'Server authentication environment variables (ADMIN_USERNAME / ADMIN_PASSWORD) are not configured.'
      })
    };
  }

  const matchedAdmin = allAdmins.find((admin) => verifyCandidate(usernameInput, passwordInput, admin));
  if (matchedAdmin) {
    return {
      statusCode: 200,
      headers,
      body: JSON.stringify({
        authenticated: true,
        user: {
          username: matchedAdmin.username || usernameInput,
          role: 'admin',
          authMethod: matchedAdmin.authMethod
        }
      })
    };
  }

  const matchedViewer = viewers.find((viewer) => verifyCandidate(usernameInput, passwordInput, viewer));
  if (matchedViewer) {
    return {
      statusCode: 200,
      headers,
      body: JSON.stringify({
        authenticated: true,
        user: {
          username: matchedViewer.username,
          role: 'user',
          authMethod: matchedViewer.authMethod
        }
      })
    };
  }

  return {
    statusCode: 401,
    headers,
    body: JSON.stringify({
      authenticated: false,
      error: 'Invalid username or password.'
    })
  };
};
