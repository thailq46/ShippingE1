import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import test from 'node:test';

const codeGs = fs.readFileSync(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
const packingGs = fs.readFileSync(new URL('../apps-script/OrderPacking.gs', import.meta.url), 'utf8');

function createMocks(initialSecret = 'test-secret-0123456789abcdef0123456789abcdef') {
  const mockProps = { JWT_SECRET: initialSecret };
  const mockUtilities = {
    DigestAlgorithm: { SHA_256: 'SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    getUuid: () => crypto.randomUUID(),
    newBlob: (input) => ({
      getBytes: () => Array.from(Buffer.from(typeof input === 'string' ? input : Buffer.from(input))),
      getDataAsString: () => Buffer.from(input).toString('utf8'),
    }),
    base64EncodeWebSafe: (bytes) =>
      Buffer.from(bytes.map((b) => (b < 0 ? b + 256 : b)))
        .toString('base64')
        .replace(/\+/g, '-')
        .replace(/\//g, '_'),
    base64Decode: (str) => Array.from(Buffer.from(str, 'base64')),
    computeDigest: (_alg, text) =>
      Array.from(crypto.createHash('sha256').update(String(text), 'utf8').digest()),
    computeHmacSha256Signature: (input, secret) =>
      Array.from(crypto.createHmac('sha256', String(secret)).update(String(input), 'utf8').digest()),
  };
  const mockPropertiesService = {
    getScriptProperties: () => ({
      getProperty: (k) => mockProps[k] || '',
      setProperty: (k, v) => { mockProps[k] = v; },
    }),
  };
  return { mockProps, mockUtilities, mockPropertiesService };
}

test('Apps Script files have valid JS syntax', () => {
  assert.doesNotThrow(() => new Function(codeGs));
  assert.doesNotThrow(() => new Function(packingGs));
});

test('JWT TTL is 600s (10 minutes) and password hash uses random salt', () => {
  const { mockUtilities, mockPropertiesService } = createMocks();
  const api = new Function(
    'Utilities',
    'PropertiesService',
    `${codeGs}; return { JWT_TTL_SECONDS, hashPassword, verifyPassword };`,
  )(mockUtilities, mockPropertiesService);

  assert.equal(api.JWT_TTL_SECONDS, 600);
  const h1 = api.hashPassword('Bacninh2026@');
  const h2 = api.hashPassword('Bacninh2026@');
  assert.notEqual(h1, h2);
  assert.equal(api.verifyPassword('Bacninh2026@', h1), true);
  assert.equal(api.verifyPassword('wrong', h1), false);
});

test('Cross-script JWT sign/verify enforces admin role, expiration, and secret', () => {
  const { mockProps, mockUtilities, mockPropertiesService } = createMocks();
  const codeApi = new Function(
    'Utilities',
    'PropertiesService',
    `${codeGs}; return { signJwt, verifyJwt };`,
  )(mockUtilities, mockPropertiesService);
  const packingApi = new Function(
    'Utilities',
    'PropertiesService',
    `${packingGs}; return { verifyAdminJwt };`,
  )(mockUtilities, mockPropertiesService);

  const now = Math.floor(Date.now() / 1000);
  const adminToken = codeApi.signJwt({ sub: 'u1', username: 'v1584553', role: 'admin', iat: now, exp: now + 600 }, mockProps.JWT_SECRET);
  const userToken = codeApi.signJwt({ sub: 'u2', username: 'staff', role: 'user', iat: now, exp: now + 600 }, mockProps.JWT_SECRET);
  const expiredToken = codeApi.signJwt({ sub: 'u1', username: 'v1584553', role: 'admin', iat: now - 700, exp: now - 5 }, mockProps.JWT_SECRET);

  assert.equal(packingApi.verifyAdminJwt(adminToken).ok, true);
  assert.equal(packingApi.verifyAdminJwt(userToken).error, 'FORBIDDEN_ADMIN_ONLY');
  assert.equal(packingApi.verifyAdminJwt(expiredToken).error, 'TOKEN_EXPIRED');
  assert.equal(packingApi.verifyAdminJwt('').error, 'AUTH_REQUIRED');
  assert.equal(packingApi.verifyAdminJwt(adminToken.slice(0, -2) + 'xx').error, 'TOKEN_INVALID');

  mockProps.JWT_SECRET = '';
  assert.equal(packingApi.verifyAdminJwt(adminToken).error, 'JWT_SECRET_NOT_CONFIGURED');
});
