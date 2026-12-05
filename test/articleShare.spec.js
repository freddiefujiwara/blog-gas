import { beforeEach, describe, expect, it, vi } from 'vitest';
import { createHash } from 'node:crypto';
import { doGet, doPost } from '../src/Code.js';

const A = 'draft-article-A';
const B = 'draft-article-B';
const tokenA = 'a1.' + '1'.repeat(64);
const tokenB = 'a1.' + '2'.repeat(64);
const ownerSession = 'test-owner-session';
const docFile = (title, parent = 'drafts') => ({
  getMimeType: () => 'doc',
  getName: () => title,
  getParents: () => { let has = true; return { hasNext: () => has, next: () => (has = false, { getId: () => parent }) }; }
});
const exampleDocument = (text) => ({
  getBody: () => ({
    getNumChildren: () => 1,
    getChild: () => ({
      getType: () => 'P',
      asParagraph: () => ({
        getText: () => text,
        getHeading: () => 'H2',
        getNumChildren: () => 2,
        getChild: i => i ? {
          getType: () => 'I',
          asInlineImage: () => ({
            getBlob: () => ({ getContentType: () => 'image/png', getBytes: () => [1,2,3] }),
            getAltDescription: () => 'private diagram',
          }),
        } : {
          getType: () => 'T',
          asText: () => ({ getText: () => text, getTextAttributeIndices: () => [0], getAttributes: () => ({}) }),
        },
      }),
    }),
  }),
});
let props;
let files;
let currentText;
let sharing;
let drive;
const post = (action, fields = {}) => doPost({ postData: { contents: JSON.stringify({ action, ...fields }) } });
const get = (parameter) => doGet({ parameter });
const make = (id = A, token = tokenA) => post('issue_article_share', { token, id, session_token: ownerSession });
const remove = (id = A) => post('revoke_article_share', { id, session_token: ownerSession });
const read = (token = tokenA) => post('read_article_share', { token });

beforeEach(() => {
  props = {
    ARTICLE_SHARE_ENABLED: '1',
    AVAILABLE_GMAILS: 'owner@example.test',
    FOLDER_ID: 'drafts',
    OWNER_SESSIONS_JSON: JSON.stringify({ [ownerSession]: { email: 'owner@example.test', exp: Date.now() + 60_000 } }),
    SHARE_TOKEN: 'legacy-site-share',
    SHARE_TOKEN_EXPIRES_AT: String(Date.now() + 60_000),
  };
  files = new Map([[A, docFile('Private A')], [B, docFile('Private B')]]);
  currentText = 'Original heading';
  sharing = 'private';
  vi.stubGlobal('PropertiesService', {
    getScriptProperties: () => ({
      getProperty: key => props[key],
      setProperty: (key, value) => { props[key] = value; },
    }),
  });
  vi.stubGlobal('LockService', { getScriptLock: () => ({ waitLock: vi.fn(), releaseLock: vi.fn() }) });
  vi.stubGlobal('ContentService', {
    MimeType: { JSON: 'JSON' },
    createTextOutput: value => ({ setMimeType: () => JSON.parse(value) }),
  });
  vi.stubGlobal('MimeType', { GOOGLE_DOCS: 'doc' });
  vi.stubGlobal('DocumentApp', {
    ElementType: { PARAGRAPH: 'P', INLINE_IMAGE: 'I', TEXT: 'T' },
    ParagraphHeading: { HEADING2: 'H2' },
    Attribute: { BOLD: 'bold', ITALIC: 'italic', LINK_URL: 'link' },
    openById: vi.fn(() => exampleDocument(currentText)),
  });
  vi.stubGlobal('Utilities', {
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeDigest: (algorithm, input) => [...createHash(algorithm).update(input).digest()],
    base64Encode: bytes => Buffer.from(bytes).toString('base64'),
    newBlob: text => ({ getDataAsString: () => text, getBytes: () => Buffer.from(text) }),
  });
  drive = {
    Access: { PRIVATE: 'private', ANYONE_WITH_LINK: 'public' },
    getFileById: vi.fn(id => files.get(id)),
    getFolderById: vi.fn(() => { throw new Error('normal image export not allowed'); }),
    createFile: vi.fn(blob => {
      const id = `private-snapshot-${files.size}`;
      let trashed = false;
      const file = {
        getId: () => id, getSharingAccess: () => sharing,
        getBlob: () => blob, isTrashed: () => trashed,
        setTrashed: value => { trashed = value; }
      };
      files.set(id, file);
      return file;
    }),
  };
  vi.stubGlobal('DriveApp', drive);
});

describe('single-article share web API', () => {
  it('freezes the article and copies only its image into a private snapshot', () => {
    expect(make()).toMatchObject({ expires_at: expect.any(Number) });
    expect(props.ARTICLE_SHARES_V1).not.toContain(tokenA);
    expect(drive.getFolderById).not.toHaveBeenCalled();
    currentText = 'Unshared new edits';
    expect(read()).toEqual({
      title: 'Private A',
      markdown: expect.stringContaining('Original heading'),
      images: [{ type: 'image/png', data: 'AQID' }],
    });
    expect(read().markdown).not.toContain(currentText);
    expect(read().markdown).not.toContain('googleusercontent');
  });

  it('cannot use the token for a second article, normal reads, RSS, or owner actions', () => {
    expect(make()).not.toHaveProperty('error');
    expect(make(B, tokenB)).not.toHaveProperty('error');
    expect(post('read_article_share', { token: tokenA, id: B })).toEqual({ error: 'unavailable' });
    expect(read().title).toBe('Private A');
    expect(read(tokenB).title).toBe('Private B');
    for (const parameter of [{ id: B }, {}, { o: 'titles' }, { o: 'rss' }, { o: 'translation-status' }]) {
      expect(get({ ...parameter, share_token: tokenA })).toEqual({ error: 'unauthorized' });
    }
    for (const action of ['issue_article_share', 'revoke_article_share', 'article_share_status']) {
      expect(post(action, { id: A, token: tokenA, session_token: tokenA })).toEqual({ error: 'unavailable' });
      expect(post(action, { id: A, token: tokenA, session_token: 'legacy-site-share' })).toEqual({ error: 'unavailable' });
    }
  });

  it('revokes and rotates only the selected article', () => {
    make(); make(B, tokenB);
    const newToken = 'a1.' + '3'.repeat(64);
    expect(make(A, newToken)).not.toHaveProperty('error');
    expect(read()).toEqual({ error: 'unavailable' });
    expect(read(newToken).title).toBe('Private A');
    expect(remove()).toEqual({ expires_at: null });
    expect(read(newToken)).toEqual({ error: 'unavailable' });
    expect(read(tokenB).title).toBe('Private B');
  });

  it('fails closed on expiry, moved file, disabled staging, and missing auth gate', () => {
    make();
    const index = props.ARTICLE_SHARES_V1;
    const entries = JSON.parse(index);
    entries[0].exp = Date.now();
    props.ARTICLE_SHARES_V1 = JSON.stringify(entries);
    expect(read()).toEqual({ error: 'unavailable' });
    props.ARTICLE_SHARES_V1 = index;
    files.set(A, docFile('Private A', 'not-drafts'));
    expect(read()).toEqual({ error: 'unavailable' });
    files.set(A, docFile('Private A'));
    delete props.ARTICLE_SHARE_ENABLED;
    expect(read()).toEqual({ error: 'unavailable' });
    props.ARTICLE_SHARE_ENABLED = '1';
    delete props.AVAILABLE_GMAILS;
    expect(make()).toEqual({ error: 'unavailable' });
    expect(read()).toEqual({ error: 'unavailable' });
  });

  it('does not expose a misconfigured snapshot', () => {
    sharing = 'public';
    expect(make()).toEqual({ error: 'unavailable' });
    expect(props.ARTICLE_SHARES_V1).toBeUndefined();
    expect(files.get('private-snapshot-2').isTrashed()).toBe(true);
    sharing = 'private';
    expect(make()).not.toHaveProperty('error');
    sharing = 'public';
    expect(read()).toEqual({ error: 'unavailable' });
  });
});
