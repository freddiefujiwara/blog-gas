import { describe, it, expect, vi, beforeEach } from 'vitest';

const mockProperties = {
  getProperty: vi.fn(),
  setProperty: vi.fn(),
  deleteProperty: vi.fn(),
};
global.PropertiesService = { getScriptProperties: () => mockProperties };
global.CacheService = { getScriptCache: () => ({ get: () => null, put: () => {}, getAll: () => ({}) }) };
global.Utilities = {
  formatDate: () => '',
  computeDigest: () => [0],
  DigestAlgorithm: { MD5: 'MD5' },
  newBlob: (s) => ({ getBytes: () => new Array(String(s).length) }),
};
global.DocumentApp = { ElementType: {}, ParagraphHeading: {}, Attribute: {} };
const mockDriveApp = {
  Access: { ANYONE_WITH_LINK: 'A' },
  Permission: { VIEW: 'V' },
  getFolderById: vi.fn(),
  getFileById: vi.fn(),
};
global.DriveApp = mockDriveApp;
global.MimeType = { GOOGLE_DOCS: 'GOOGLE_DOCS', PLAIN_TEXT: 'PLAIN_TEXT', HTML: 'text/html' };
global.UrlFetchApp = { fetch: vi.fn(), fetchAll: vi.fn() };
global.LanguageApp = { translate: (s) => s };
global.ScriptApp = { getOAuthToken: () => 'token' };

const Code = await import('../src/Code.js');

const NOW = Date.parse('2026-12-09T05:00:00Z');
const DAY = 24 * 60 * 60 * 1000;

const snapshotFile = (name, markdown) => ({
  getName: () => name,
  getBlob: () => ({ getDataAsString: () => JSON.stringify({ markdown }) }),
});
const imageFile = (id, createdAt) => ({
  getId: () => id,
  getName: () => `img-${id}.png`,
  getDateCreated: () => new Date(createdAt),
  setTrashed: vi.fn(),
});
const folderOf = (files) => ({
  getFiles: () => {
    let i = 0;
    return { hasNext: () => i < files.length, next: () => files[i++] };
  },
});

describe('pruneOrphanImages_', () => {
  let props;
  beforeEach(() => {
    vi.clearAllMocks();
    props = { FOLDER_ID: 'folder1' };
    mockProperties.getProperty.mockImplementation((key) => props[key] ?? null);
    mockProperties.setProperty.mockImplementation((key, value) => { props[key] = value; });
  });

  const setup = (snapshots, images) => {
    const cacheFolder = folderOf(snapshots);
    const imageFolder = folderOf(images);
    mockDriveApp.getFolderById.mockReturnValue({
      getFoldersByName: (name) => ({
        hasNext: () => true,
        next: () => (name === Code.IMAGE_FOLDER_NAME ? imageFolder : cacheFolder),
      }),
    });
  };

  it('trashes unreferenced images older than a day and keeps the rest', () => {
    const referenced = imageFile('kept-id', NOW - 2 * DAY);
    const orphanOld = imageFile('orphan-id', NOW - 2 * DAY);
    const orphanYoung = imageFile('young-id', NOW - 60 * 1000);
    setup(
      [snapshotFile('a.json', '![x](https://lh3.googleusercontent.com/d/kept-id)')],
      [referenced, orphanOld, orphanYoung],
    );
    expect(Code.pruneOrphanImages_(NOW)).toBe(1);
    expect(orphanOld.setTrashed).toHaveBeenCalledWith(true);
    expect(referenced.setTrashed).not.toHaveBeenCalled();
    expect(orphanYoung.setTrashed).not.toHaveBeenCalled();
    expect(props.ORPHAN_IMAGE_PRUNE_LAST_AT).toBe(String(NOW));
  });

  it('does nothing when the reference scan finds no references', () => {
    const orphanOld = imageFile('orphan-id', NOW - 2 * DAY);
    setup([snapshotFile('a.json', 'no images here')], [orphanOld]);
    expect(Code.pruneOrphanImages_(NOW)).toBe(0);
    expect(orphanOld.setTrashed).not.toHaveBeenCalled();
  });

  it('trashes nothing and does not stamp the throttle when the deadline passes mid-scan', () => {
    const orphanOld = imageFile('orphan-id', NOW - 2 * DAY);
    setup(
      [snapshotFile('a.json', '![x](https://lh3.googleusercontent.com/d/kept-id)')],
      [orphanOld],
    );
    // Deadline already in the past: the reference scan is
    // incomplete, so nothing may be trashed and the next run
    // must retry instead of waiting out the throttle.
    expect(Code.pruneOrphanImages_(NOW, Date.now() - 1)).toBe(0);
    expect(orphanOld.setTrashed).not.toHaveBeenCalled();
    expect(props.ORPHAN_IMAGE_PRUNE_LAST_AT).toBeUndefined();
  });

  it('throttles to once per interval', () => {
    props.ORPHAN_IMAGE_PRUNE_LAST_AT = String(NOW - 60 * 1000);
    const orphanOld = imageFile('orphan-id', NOW - 2 * DAY);
    setup(
      [snapshotFile('a.json', '![x](https://lh3.googleusercontent.com/d/kept-id)')],
      [orphanOld],
    );
    expect(Code.pruneOrphanImages_(NOW)).toBe(0);
    expect(orphanOld.setTrashed).not.toHaveBeenCalled();
  });
});
