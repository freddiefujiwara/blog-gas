import { describe, it, expect, vi, beforeEach } from 'vitest';
import { createHash, generateKeyPairSync, sign } from 'node:crypto';
import * as Code from '../src/Code.js';

// Authentication gate tests. The gate is active only when the
// AVAILABLE_GMAILS script property is set (the staging project);
// production leaves it unset and every read stays public, which is
// what the rest of the suite exercises.

let store;
const mockProperties = {
  getProperty: vi.fn(),
  setProperty: vi.fn(),
  deleteProperty: vi.fn(),
};

const mockUrlFetchApp = {
  fetch: vi.fn(),
  fetchAll: vi.fn(),
};

let lastOutput;
const mockContentService = {
  MimeType: { JSON: 'JSON', XML: 'XML' },
  createTextOutput: vi.fn(),
};

global.PropertiesService = {
  getScriptProperties: vi.fn().mockReturnValue(mockProperties),
};
global.UrlFetchApp = mockUrlFetchApp;
global.ContentService = mockContentService;
global.CacheService = { getScriptCache: vi.fn().mockReturnValue({ get: vi.fn(), put: vi.fn() }) };
const realDigest = (algorithm, input) => (algorithm === 'SHA_256'
  ? [...createHash('sha256').update(String(input), 'utf8').digest()]
    .map((byte) => (byte > 127 ? byte - 256 : byte))
  : [0, 15, 255, -1]);
global.Utilities = {
  computeDigest: vi.fn(realDigest),
  DigestAlgorithm: { MD5: 'MD5', SHA_256: 'SHA_256' },
  Charset: { UTF_8: 'UTF_8' },
};
global.console = { log: vi.fn(), error: vi.fn() };


// A throwaway RSA key stands in for Google's signing key: tests mint
// real RS256 ID tokens and seed the public half as the JWKS script
// property, exactly like production after a key fetch. Dummy only.
const { publicKey, privateKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
const TEST_KID = 'test-key-1';
const TEST_JWK = { ...publicKey.export({ format: 'jwk' }), kid: TEST_KID, alg: 'RS256', use: 'sig' };
const TEST_JWKS = JSON.stringify({ keys: [TEST_JWK] });
const base64Url = (value) => Buffer.from(
  typeof value === 'string' ? value : JSON.stringify(value), 'utf8',
).toString('base64url');
const makeIdToken = (claims = {}, header = {}) => {
  const now = Math.floor(Date.now() / 1000);
  const signingInput = [
    base64Url({ alg: 'RS256', typ: 'JWT', kid: TEST_KID, ...header }),
    base64Url({
      iss: 'https://accounts.google.com',
      aud: 'test-client-id',
      sub: 'subject-1',
      email: 'zegenvs@gmail.com',
      email_verified: true,
      iat: now,
      exp: now + 3600,
      ...claims,
    }),
  ].join('.');
  const signature = sign('sha256', Buffer.from(signingInput, 'utf8'), privateKey)
    .toString('base64url');
  return signingInput + '.' + signature;
};
const validIdToken = () => makeIdToken();
const tamperedIdToken = () => {
  const [header, , signature] = makeIdToken().split('.');
  const now = Math.floor(Date.now() / 1000);
  return [header, base64Url({
    iss: 'https://accounts.google.com', aud: 'test-client-id',
    email: 'zegenvs@gmail.com', email_verified: true, iat: now, exp: now + 3600,
  }), signature].join('.');
};

describe('authentication gate', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    store = {
      AVAILABLE_GMAILS: 'zegenvs@gmail.com, fumikazu.fujiwara@rakuten.com',
      GOOGLE_OAUTH_CLIENT_ID: 'test-client-id',
      GOOGLE_JWKS_JSON: TEST_JWKS,
    };
    mockProperties.getProperty.mockImplementation((key) => store[key] ?? null);
    mockProperties.setProperty.mockImplementation((key, value) => { store[key] = value; });
    mockProperties.deleteProperty.mockImplementation((key) => { delete store[key]; });
    mockContentService.createTextOutput.mockImplementation((s) => {
      lastOutput = s;
      return { setMimeType: vi.fn().mockReturnThis() };
    });
    global.Utilities.computeDigest.mockImplementation(realDigest);
  });

  it('is off when AVAILABLE_GMAILS is unset (production behaviour)', () => {
    delete store.AVAILABLE_GMAILS;
    expect(Code.authRequired_()).toBe(false);
    expect(Code.isAuthorizedRead_({})).toBe(true);
  });

  it('rejects reads with no token when the gate is on', () => {
    expect(Code.authRequired_()).toBe(true);
    expect(Code.isAuthorizedRead_({})).toBe(false);
    expect(Code.isAuthorizedRead_({ session_token: 'nope' })).toBe(false);
  });

  it('verifies a Google ID token for an allowed email with no UrlFetch', () => {
    expect(Code.verifyGoogleIdToken_(makeIdToken())).toBe('zegenvs@gmail.com');
    expect(Code.isAuthorizedRead_({ id_token: makeIdToken() })).toBe(true);
    expect(mockUrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('rejects a token for an email outside the allowlist', () => {
    const idToken = makeIdToken({ email: 'someone@example.com' });
    expect(() => Code.verifyGoogleIdToken_(idToken)).toThrow('forbidden email');
    expect(Code.isAuthorizedRead_({ id_token: idToken })).toBe(false);
    expect(mockUrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('rejects wrong audience, expired, tampered, and malformed tokens locally', () => {
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ aud: 'other-client' })))
      .toThrow('invalid aud');
    const now = Math.floor(Date.now() / 1000);
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ exp: now - 3600 })))
      .toThrow('token expired');
    expect(() => Code.verifyGoogleIdToken_(tamperedIdToken()))
      .toThrow('token verification failed');
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({}, { alg: 'none' })))
      .toThrow('token verification failed');
    expect(() => Code.verifyGoogleIdToken_('not-a-jwt'))
      .toThrow('token verification failed');
    expect(mockUrlFetchApp.fetch).not.toHaveBeenCalled();
  });

  it('rejects bad iss/nbf/iat/email claims and a missing client ID', () => {
    const now = Math.floor(Date.now() / 1000);
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ iss: 'https://example.com' })))
      .toThrow('invalid iss');
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ nbf: now + 3600 })))
      .toThrow('token verification failed');
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ iat: now + 3600 })))
      .toThrow('token verification failed');
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ email_verified: false })))
      .toThrow('email not verified');
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({ email: '' })))
      .toThrow('missing email');
    // Embedded snapshot kid: found locally, signature still checked.
    delete store.GOOGLE_JWKS_JSON;
    expect(() => Code.verifyGoogleIdToken_(makeIdToken({}, { kid: '943a3a5d7d919625a454e489b75c29adab57acba' })))
      .toThrow('token verification failed');
    expect(mockUrlFetchApp.fetch).not.toHaveBeenCalled();
    store.GOOGLE_JWKS_JSON = TEST_JWKS;
    delete store.GOOGLE_OAUTH_CLIENT_ID;
    expect(() => Code.verifyGoogleIdToken_(makeIdToken()))
      .toThrow('missing GOOGLE_OAUTH_CLIENT_ID');
  });

  it('fetches and caches the JWKS once for an unknown kid, then stays local', () => {
    delete store.GOOGLE_JWKS_JSON;
    mockUrlFetchApp.fetch.mockReturnValue({
      getResponseCode: () => 200,
      getContentText: () => TEST_JWKS,
    });
    expect(Code.verifyGoogleIdToken_(makeIdToken())).toBe('zegenvs@gmail.com');
    expect(mockUrlFetchApp.fetch).toHaveBeenCalledTimes(1);
    expect(mockUrlFetchApp.fetch.mock.calls[0][0])
      .toBe('https://www.googleapis.com/oauth2/v3/certs');
    expect(store.GOOGLE_JWKS_JSON).toBe(TEST_JWKS);
    expect(Code.verifyGoogleIdToken_(makeIdToken())).toBe('zegenvs@gmail.com');
    expect(mockUrlFetchApp.fetch).toHaveBeenCalledTimes(1);
  });

  it('fails closed for an unknown kid when the JWKS fetch fails', () => {
    delete store.GOOGLE_JWKS_JSON;
    mockUrlFetchApp.fetch.mockImplementation(() => {
      throw new Error('urlfetch quota exhausted');
    });
    expect(() => Code.verifyGoogleIdToken_(makeIdToken()))
      .toThrow('token verification failed');
    mockUrlFetchApp.fetch.mockReturnValue({
      getResponseCode: () => 500,
      getContentText: () => 'error',
    });
    expect(() => Code.verifyGoogleIdToken_(makeIdToken()))
      .toThrow('token verification failed');
    expect(store.GOOGLE_JWKS_JSON).toBeUndefined();
  });

  it('exchanges an ID token for a session that then authorizes reads', () => {
    const res = Code.exchangeSessionResponse_({ id_token: makeIdToken() });
    expect(res.error).toBeUndefined();
    expect(typeof res.session_token).toBe('string');
    expect(res.email).toBe('zegenvs@gmail.com');
    expect(Code.validateSession_(res.session_token)).toBe('zegenvs@gmail.com');
    expect(Code.isAuthorizedRead_({ session_token: res.session_token })).toBe(true);
  });

  it('exchange fails closed for a bad ID token', () => {
    expect(Code.exchangeSessionResponse_({ id_token: makeIdToken({ email: 'someone@example.com' }) })).toEqual({ error: 'unauthorized' });
    expect(Code.exchangeSessionResponse_({})).toEqual({ error: 'unauthorized' });
  });

  it('expired sessions and revoked sessions no longer authorize', () => {
    const { session_token: token } = Code.exchangeSessionResponse_({ id_token: makeIdToken() });
    const sessions = JSON.parse(store[Code.AUTH_SESSIONS_PROPERTY]);
    sessions[token].exp = Date.now() - 1;
    store[Code.AUTH_SESSIONS_PROPERTY] = JSON.stringify(sessions);
    expect(Code.validateSession_(token)).toBeNull();

    const { session_token: token2 } = Code.exchangeSessionResponse_({ id_token: makeIdToken() });
    Code.revokeSession_(token2);
    expect(Code.validateSession_(token2)).toBeNull();
  });

  it('authorizes a read carrying the share token while it is unexpired', () => {
    store.SHARE_TOKEN = 'a-long-random-share-token';
    store.SHARE_TOKEN_EXPIRES_AT = String(Date.now() + 60000);
    expect(Code.validateShareToken_('a-long-random-share-token')).toBe(true);
    expect(Code.isAuthorizedRead_({ share_token: 'a-long-random-share-token' })).toBe(true);
  });

  it('rejects a wrong or empty share token', () => {
    store.SHARE_TOKEN = 'a-long-random-share-token';
    store.SHARE_TOKEN_EXPIRES_AT = String(Date.now() + 60000);
    expect(Code.validateShareToken_('some-other-token')).toBe(false);
    expect(Code.validateShareToken_('')).toBe(false);
    expect(Code.isAuthorizedRead_({ share_token: 'some-other-token' })).toBe(false);
  });

  it('rejects an expired share token, and one with no recorded expiry', () => {
    store.SHARE_TOKEN = 'a-long-random-share-token';
    store.SHARE_TOKEN_EXPIRES_AT = String(Date.now() - 1);
    expect(Code.validateShareToken_('a-long-random-share-token')).toBe(false);
    delete store.SHARE_TOKEN_EXPIRES_AT;
    expect(Code.validateShareToken_('a-long-random-share-token')).toBe(false);
  });

  it('grants no share access when SHARE_TOKEN is unset', () => {
    expect(Code.validateShareToken_('a-long-random-share-token')).toBe(false);
    expect(Code.isAuthorizedRead_({ share_token: 'a-long-random-share-token' })).toBe(false);
  });

  it('issue_share requires a live owner session', () => {
    expect(Code.issueShareResponse_({})).toEqual({ error: 'unauthorized' });
    expect(Code.issueShareResponse_({ session_token: 'nope' })).toEqual({ error: 'unauthorized' });
    expect(store.SHARE_TOKEN).toBeUndefined();
  });

  it('a signed-in owner issues a share token that authorizes reads for 30 days', () => {
    const { session_token: session } = Code.exchangeSessionResponse_({ id_token: makeIdToken() });
    const before = Date.now();
    const res = Code.issueShareResponse_({ session_token: session });
    expect(res.error).toBeUndefined();
    expect(typeof res.share_token).toBe('string');
    expect(res.share_token.length).toBeGreaterThan(0);
    expect(res.expires_at).toBeGreaterThanOrEqual(before + Code.SHARE_TOKEN_TTL_MS);
    expect(res.expires_at).toBeLessThanOrEqual(Date.now() + Code.SHARE_TOKEN_TTL_MS);
    expect(store.SHARE_TOKEN).toBe(res.share_token);
    expect(Code.isAuthorizedRead_({ share_token: res.share_token })).toBe(true);
  });

  it('reissuing replaces the token and revokes the previous link', () => {
    // The shared digest mock returns constant bytes, which would
    // mint identical tokens; vary it so each issue differs, as the
    // real MD5 of a random input does.
    let digestByte = 0;
    global.Utilities.computeDigest.mockImplementation((algorithm, input) => {
      if (algorithm === 'SHA_256') return realDigest(algorithm, input);
      digestByte += 1;
      return [digestByte, 15, 255, -1];
    });
    const { session_token: session } = Code.exchangeSessionResponse_({ id_token: makeIdToken() });
    const first = Code.issueShareResponse_({ session_token: session });
    const second = Code.issueShareResponse_({ session_token: session });
    expect(second.share_token).not.toBe(first.share_token);
    expect(Code.validateShareToken_(first.share_token)).toBe(false);
    expect(Code.validateShareToken_(second.share_token)).toBe(true);
  });

  it('a share token cannot issue its own successor', () => {
    // Vary the digest mock (see the reissue test): with constant
    // bytes the session and share tokens would be the same string.
    let digestByte = 100;
    global.Utilities.computeDigest.mockImplementation((algorithm, input) => {
      if (algorithm === 'SHA_256') return realDigest(algorithm, input);
      digestByte += 1;
      return [digestByte, 15, 255, -1];
    });
    const { session_token: session } = Code.exchangeSessionResponse_({ id_token: makeIdToken() });
    const { share_token: share } = Code.issueShareResponse_({ session_token: session });
    expect(Code.issueShareResponse_({ share_token: share })).toEqual({ error: 'unauthorized' });
    expect(Code.issueShareResponse_({ session_token: share })).toEqual({ error: 'unauthorized' });
  });

  it('doGet answers unauthorized before any read when the gate is on', () => {
    Code.doGet({ parameter: { o: 'titles' } });
    expect(JSON.parse(lastOutput)).toEqual({ error: 'unauthorized' });
    Code.doGet({ parameter: {} });
    expect(JSON.parse(lastOutput)).toEqual({ error: 'unauthorized' });
  });

  it('doGet routes exchange_session before the gate', () => {
    Code.doGet({ parameter: { action: 'exchange_session', id_token: makeIdToken() } });
    const parsed = JSON.parse(lastOutput);
    expect(parsed.error).toBeUndefined();
    expect(typeof parsed.session_token).toBe('string');
  });
});
