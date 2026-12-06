const crypto = require('crypto');

function safeEqual(a, b) {
  const bufA = Buffer.from(String(a || ''), 'utf8');
  const bufB = Buffer.from(String(b || ''), 'utf8');
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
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

  const adminUser = (process.env.ADMIN_USERNAME || '').trim();
  const adminPass = process.env.ADMIN_PASSWORD || '';
  const viewerUser = (process.env.USER_USERNAME || '').trim();
  const viewerPass = process.env.USER_PASSWORD || '';

  if (!adminUser || !adminPass) {
    return {
      statusCode: 503,
      headers,
      body: JSON.stringify({
        authenticated: false,
        error: 'Server authentication environment variables (ADMIN_USERNAME / ADMIN_PASSWORD) are not configured.'
      })
    };
  }

  if (
    usernameInput &&
    safeEqual(usernameInput.toLowerCase(), adminUser.toLowerCase()) &&
    safeEqual(passwordInput, adminPass)
  ) {
    return {
      statusCode: 200,
      headers,
      body: JSON.stringify({
        authenticated: true,
        user: {
          username: adminUser,
          role: 'admin',
          authMethod: 'netlify-env'
        }
      })
    };
  }

  if (
    viewerUser &&
    viewerPass &&
    usernameInput &&
    safeEqual(usernameInput.toLowerCase(), viewerUser.toLowerCase()) &&
    safeEqual(passwordInput, viewerPass)
  ) {
    return {
      statusCode: 200,
      headers,
      body: JSON.stringify({
        authenticated: true,
        user: {
          username: viewerUser,
          role: 'user',
          authMethod: 'netlify-env'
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
