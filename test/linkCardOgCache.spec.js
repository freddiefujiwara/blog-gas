import { createHash } from 'node:crypto';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { OG_CACHE_TTL, OG_DRIVE_CACHE_FILE_NAME, OG_DRIVE_CACHE_FOLDER_NAME, OG_DRIVE_FRESH_MS, OG_FAILURE_CACHE_TTL,
  ogCacheKey_, resolveOgData_ } from '../src/Code.js';

const url = 'https://example.com/article';
const otherUrl = 'https://example.org/other';
const api = 'https://example.net/ogp-api';
const ze = 'https://example.net/ze-cache.json';
const oldData = { title: 'Old title', image: 'https://example.com/old.jpg', description: 'Old description' };
const newData = { title: 'New title', image: 'https://example.com/new.jpg', description: 'New description' };
const now = Date.UTC(2026, 11, 11);
const html = `<meta property="og:title" content="${newData.title}"><meta property="og:image" content="${newData.image}"><meta property="og:description" content="${newData.description}">`;
const success = { getResponseCode: () => 200, getBlob: () => ({ getDataAsString: () => html }) };
const unavailable = { getResponseCode: () => 503 };
const json = (data) => ({ getResponseCode: () => 200, getContentText: () => JSON.stringify(data) });

let file, key, folder, articleCache, drive, fetchAll, fetch, hot, put, props, lock;
const entry = (fetchedAt, data = oldData, sourceUrl = url) => ({ url: sourceUrl, fetchedAt, data });
const seed = (entries) => { file = JSON.stringify(entries); };

beforeEach(() => {
  file = null;
  hot = new Map();
  props = { FOLDER_ID: 'article-folder' };
  fetchAll = vi.fn().mockReturnValue([success]);
  fetch = vi.fn();
  put = vi.fn((k, v) => hot.set(k, v));
  lock = { tryLock: vi.fn().mockReturnValue(true), releaseLock: vi.fn() };
  const currentFile = {
    getBlob: () => ({ getDataAsString: () => file }),
    setContent: vi.fn((payload) => { file = payload; }),
  };
  folder = {
    getFilesByName: vi.fn(() => ({ hasNext: () => file !== null, next: () => currentFile })),
    createFile: vi.fn((name, payload) => { file = payload; }),
  };
  articleCache = {
    getFoldersByName: vi.fn(() => ({ hasNext: () => file !== null, next: () => folder })),
    createFolder: vi.fn(() => folder),
  };
  drive = vi.fn(() => ({ getFoldersByName: () => ({ hasNext: () => true, next: () => articleCache }) }));
  vi.stubGlobal('CacheService', { getScriptCache: () => ({ getAll: (keys) => Object.fromEntries(keys.filter((k) => hot.has(k)).map((k) => [k, hot.get(k)])),
    get: (k) => hot.get(k), put }) });
  vi.stubGlobal('PropertiesService', { getScriptProperties: () => ({ getProperty: (k) => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) });
  vi.stubGlobal('DriveApp', { getFolderById: drive });
  vi.stubGlobal('LockService', { getScriptLock: () => lock });
  vi.stubGlobal('UrlFetchApp', { fetchAll, fetch });
  vi.stubGlobal('MimeType', { PLAIN_TEXT: 'PLAIN_TEXT' });
  vi.stubGlobal('Utilities', {
    formatDate: () => '2026-12-11',
    DigestAlgorithm: { MD5: 'MD5' },
    newBlob: (s) => ({ getBytes: () => Buffer.from(s) }),
    computeDigest: (_algorithm, bytes) => [...createHash('md5').update(bytes).digest()],
  });
  vi.spyOn(Date, 'now').mockReturnValue(now);
  vi.spyOn(console, 'log').mockImplementation(() => {});
  key = ogCacheKey_(url);
});

afterEach(() => { vi.restoreAllMocks(); vi.unstubAllGlobals(); });

describe('Drive-backed link-card OGP metadata', () => {
  it('keeps usable hot hits on the fast path', () => {
    hot.set(key, JSON.stringify(oldData));
    expect(resolveOgData_([url])).toEqual({ [url]: oldData });
    expect(drive).not.toHaveBeenCalled();
    expect(fetchAll).not.toHaveBeenCalled();
  });

  it('saves fetched metadata in article-cache and reuses it after a hot-cache eviction', () => {
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(articleCache.createFolder).toHaveBeenCalledWith(OG_DRIVE_CACHE_FOLDER_NAME);
    expect(folder.createFile).toHaveBeenCalledWith(OG_DRIVE_CACHE_FILE_NAME, expect.any(String), 'PLAIN_TEXT');
    expect(JSON.parse(file)).toEqual({ [key]: entry(now, newData) });
    expect(put).toHaveBeenCalledWith(key, JSON.stringify(newData), OG_CACHE_TTL);
    hot.clear();
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(fetchAll).toHaveBeenCalledTimes(1);
    expect(lock.releaseLock).toHaveBeenCalledTimes(1);
  });

  it('does not extend a hot entry beyond the remaining Drive freshness', () => {
    seed({ [key]: entry(now - OG_DRIVE_FRESH_MS + 2000) });
    expect(resolveOgData_([url])).toEqual({ [url]: oldData });
    expect(put).toHaveBeenCalledWith(key, JSON.stringify(oldData), 2);
    expect(fetchAll).not.toHaveBeenCalled();
  });

  it('refreshes on the seven-day boundary and preserves other URLs', () => {
    const otherKey = ogCacheKey_(otherUrl);
    const other = entry(now, oldData, otherUrl);
    seed({ [key]: entry(now - OG_DRIVE_FRESH_MS), [otherKey]: other });
    expect(resolveOgData_([url, otherUrl])).toEqual({ [url]: newData, [otherUrl]: oldData });
    expect(fetchAll.mock.calls[0][0].map((r) => r.url)).toEqual([url]);
    expect(JSON.parse(file)).toEqual({ [key]: entry(now, newData), [otherKey]: other });
    expect(folder.createFile).not.toHaveBeenCalled();
  });

  it('keeps the last success on failure, throttles retries, then accepts a later success', () => {
    const old = entry(now - OG_DRIVE_FRESH_MS - 1000);
    seed({ [key]: old });
    fetchAll.mockReturnValueOnce([unavailable]);
    expect(resolveOgData_([url])).toEqual({ [url]: oldData });
    expect(put).toHaveBeenCalledWith(key, '{}', OG_FAILURE_CACHE_TTL);
    expect(JSON.parse(file)).toEqual({ [key]: old });
    expect(lock.tryLock).not.toHaveBeenCalled();
    expect(resolveOgData_([url])).toEqual({ [url]: oldData });
    expect(fetchAll).toHaveBeenCalledTimes(1);
    hot.clear();
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(fetchAll).toHaveBeenCalledTimes(2);
    expect(JSON.parse(file)).toEqual({ [key]: entry(now, newData) });
  });

  it('does not persist a first lookup that failed', () => {
    fetchAll.mockReturnValue([unavailable]);
    expect(resolveOgData_([url])).toEqual({});
    expect(file).toBeNull();
    expect(articleCache.createFolder).not.toHaveBeenCalled();
    expect(put).toHaveBeenCalledWith(key, '{}', OG_FAILURE_CACHE_TTL);
  });

  it('saves successful responses from the shared API and the ze fallback', () => {
    props.OGP_API_BASE_URL = api;
    props.OGP_ZE_CACHE_URL = ze;
    fetchAll.mockReturnValue([json({ results: { [url]: newData } })]);
    fetch.mockReturnValue(json({ entries: { [otherUrl]: { ...oldData, status: 'ok' } } }));
    expect(resolveOgData_([url, otherUrl])).toEqual({ [url]: newData, [otherUrl]: oldData });
    expect(JSON.parse(file)).toEqual({ [key]: entry(now, newData), [ogCacheKey_(otherUrl)]: entry(now, oldData, otherUrl) });
  });

  it('does not overwrite a newer concurrent update', () => {
    const newer = entry(now + 1);
    lock.tryLock.mockImplementationOnce(() => { seed({ [key]: newer }); return true; });
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(JSON.parse(file)).toEqual({ [key]: newer });
  });

  it('still returns and caches fetched data when Drive is unavailable', () => {
    drive.mockImplementation(() => { throw new Error('Drive unavailable'); });
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(put).toHaveBeenCalledWith(key, JSON.stringify(newData), OG_CACHE_TTL);
    expect(lock.releaseLock).toHaveBeenCalledTimes(1);
  });

  it('serves the result even when another write holds the Drive lock', () => {
    lock.tryLock.mockReturnValue(false);
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(put).toHaveBeenCalledWith(key, JSON.stringify(newData), OG_CACHE_TTL);
    expect(file).toBeNull();
    expect(lock.releaseLock).not.toHaveBeenCalled();
  });

  it('does not overwrite an unreadable cache file', () => {
    file = 'unreadable';
    expect(resolveOgData_([url])).toEqual({ [url]: newData });
    expect(file).toBe('unreadable');
    expect(lock.releaseLock).toHaveBeenCalledTimes(1);
  });
});
