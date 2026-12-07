import { describe, it, expect, vi, beforeEach } from 'vitest';
import * as Code from '../src/Code.js';

// Docs API fallback conversion: a Doc produced by HTML/Word
// conversion carries a Word-style theme and DocumentApp.openById
// throws for it (observed 2026-12-08). Conversion must fall back
// to the Docs API structural JSON, and then to the previous
// snapshot served stale.

const mockCache = { get: vi.fn(), put: vi.fn(), getAll: vi.fn(), removeAll: vi.fn() };
const mockProperties = { getProperty: vi.fn(), setProperty: vi.fn(), deleteProperty: vi.fn() };
const TEST_CONFIG = {
  FOLDER_ID: 'test-folder-id',
  SITE_TITLE: 'Test Blog',
  SITE_URL: 'https://example.com/blog',
  SITE_DESCRIPTION: 'Test description',
};
const mockDriveApp = {
  getFolderById: vi.fn(),
  getFileById: vi.fn(),
  Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' },
  Permission: { VIEW: 'VIEW' },
};
const mockDocumentApp = {
  openById: vi.fn(),
  ElementType: { PARAGRAPH: 'PARAGRAPH', LIST_ITEM: 'LIST_ITEM', TABLE: 'TABLE', HORIZONTAL_RULE: 'HORIZONTAL_RULE', TEXT: 'TEXT', INLINE_IMAGE: 'INLINE_IMAGE' },
  ParagraphHeading: { NORMAL: 'NORMAL', HEADING1: 'HEADING1', HEADING2: 'HEADING2', HEADING3: 'HEADING3', HEADING4: 'HEADING4', HEADING5: 'HEADING5', HEADING6: 'HEADING6' },
  Attribute: { LINK_URL: 'LINK_URL', BOLD: 'BOLD', ITALIC: 'ITALIC' },
};
const mockUrlFetchApp = { fetch: vi.fn(), fetchAll: vi.fn() };

global.CacheService = { getScriptCache: vi.fn().mockReturnValue(mockCache) };
global.ContentService = { MimeType: { JSON: 'JSON', XML: 'XML' }, createTextOutput: vi.fn((text) => ({ text, setMimeType() { return this; } })) };
global.DriveApp = mockDriveApp;
global.DocumentApp = mockDocumentApp;
global.PropertiesService = { getScriptProperties: vi.fn().mockReturnValue(mockProperties) };
global.Utilities = {
  formatDate: vi.fn().mockReturnValue(''),
  computeDigest: vi.fn().mockReturnValue([0, 15, 255, -1]),
  DigestAlgorithm: { MD5: 'MD5' },
  newBlob: vi.fn().mockImplementation((s) => ({ getBytes: () => new Array(String(s).length), getContentType: () => 'image/png', setName() { return this; } })),
  base64Decode: vi.fn().mockImplementation((s) => [...Buffer.from(s, 'base64')]),
};
global.MimeType = { GOOGLE_DOCS: 'GOOGLE_DOCS', PLAIN_TEXT: 'PLAIN_TEXT', HTML: 'text/html' };
global.UrlFetchApp = mockUrlFetchApp;
global.LanguageApp = { translate: vi.fn((s) => s) };
global.ScriptApp = { getOAuthToken: vi.fn().mockReturnValue('test-token') };
global.console = { log: vi.fn(), error: vi.fn() };

const para = (runs, style = {}) => ({
  paragraph: {
    elements: runs.map((r) => (typeof r === 'string'
      ? { textRun: { content: r } }
      : { textRun: { content: r.text, textStyle: r.style } })),
    paragraphStyle: { namedStyleType: style.namedStyleType || 'NORMAL' },
    ...(style.bullet ? { bullet: style.bullet } : {}),
  },
});

const docJson = {
  title: '2026-12-08 テスト記事',
  body: {
    content: [
      para(['[[タグ：技術、暮らし]]\n']),
      para(['導入文です。', { text: '太字', style: { bold: true } }, 'と',
        { text: 'リンク', style: { link: { url: 'https://example.com/' } } }, '。\n']),
      para(['見出し\n'], { namedStyleType: 'HEADING_2' }),
      para(['項目1\n'], { bullet: { listId: 'list1', nestingLevel: 0 } }),
      para(['項目2\n'], { bullet: { listId: 'list1', nestingLevel: 1 } }),
      para(['```\n']),
      para(['code();\n']),
      para(['```\n']),
      {
        table: {
          tableRows: [
            { tableCells: [{ content: [para(['列1\n'])] }, { content: [para(['列2\n'])] }] },
            { tableCells: [{ content: [para(['a\n'])] }, { content: [para(['b|c\n'])] }] },
          ],
        },
      },
    ],
  },
  lists: {
    list1: { listProperties: { nestingLevels: [{ glyphType: 'BULLET' }, { glyphType: 'DECIMAL' }] } },
  },
};

const iteratorOf = (items) => {
  let i = 0;
  return { hasNext: () => i < items.length, next: () => items[i++] };
};

// Drive layout for the article-cache folder holding (or not) a
// previous snapshot for doc1.
const mockDriveWithSnapshot = (snapshot) => {
  const cacheFolder = {
    getFilesByName: vi.fn((name) => iteratorOf(
      snapshot && name === 'doc1.json'
        ? [{ getBlob: () => ({ getDataAsString: () => JSON.stringify(snapshot) }) }]
        : [])),
  };
  const parentFolder = { getFoldersByName: vi.fn(() => iteratorOf([cacheFolder])) };
  mockDriveApp.getFolderById.mockReturnValue(parentFolder);
};

describe('Docs API fallback conversion', () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mockProperties.getProperty.mockImplementation((key) => TEST_CONFIG[key] ?? null);
    mockUrlFetchApp.fetchAll.mockImplementation(() => { throw new Error('network down'); });
  });

  it('converts the API JSON like the DocumentApp path', () => {
    const md = Code.docsApiDocToMarkdown_(docJson);
    expect(md).toContain('導入文です。**太字**と[リンク](https://example.com/)。');
    expect(md).toContain('## 見出し');
    expect(md).toContain('- 項目1');
    expect(md).toContain('  1. 項目2');
    expect(md).toContain('```\ncode();\n```');
    expect(md).toContain('| 列1 | 列2 |');
    expect(md).toContain('| a | b\\|c |');
    expect(md).not.toContain('タグ');
    expect(Code.extractApiDocTags_(docJson)).toEqual(['技術', '暮らし']);
  });

  it('falls back to the Docs API when DocumentApp cannot open the Doc', () => {
    mockDocumentApp.openById.mockImplementation(() => {
      throw new Error('Unexpected error while getting the method or property openById on object DocumentApp.');
    });
    mockUrlFetchApp.fetch.mockReturnValue({
      getResponseCode: () => 200,
      getContentText: () => JSON.stringify(docJson),
    });
    const article = Code.convertArticle_('doc1', '2026-12-08 テスト記事');
    expect(article.title).toBe('2026-12-08 テスト記事');
    expect(article.tags).toEqual(['技術', '暮らし']);
    expect(article.markdown).toContain('## 見出し');
    expect(article.staleSnapshot).toBeUndefined();
    expect(mockUrlFetchApp.fetch).toHaveBeenCalledWith(
      'https://docs.googleapis.com/v1/documents/doc1',
      expect.objectContaining({ headers: { Authorization: 'Bearer test-token' } }));
  });

  it('serves the previous snapshot stale when both tiers fail', () => {
    mockDocumentApp.openById.mockImplementation(() => { throw new Error('openById failed'); });
    mockUrlFetchApp.fetch.mockReturnValue({ getResponseCode: () => 500, getContentText: () => '' });
    mockDriveWithSnapshot({
      id: 'doc1', title: '旧タイトル', markdown: '旧本文\n', tags: ['技術'], sourceModified: 1,
    });
    const article = Code.convertArticle_('doc1', '新タイトル');
    expect(article.staleSnapshot).toBe(true);
    expect(article.title).toBe('新タイトル');
    expect(article.markdown).toBe('旧本文\n');
    expect(article.tags).toEqual(['技術']);
  });

  it('throws the DocumentApp error when no tier produces anything', () => {
    mockDocumentApp.openById.mockImplementation(() => { throw new Error('openById failed'); });
    mockUrlFetchApp.fetch.mockReturnValue({ getResponseCode: () => 500, getContentText: () => '' });
    mockDriveWithSnapshot(null);
    expect(() => Code.convertArticle_('doc1', 'タイトル')).toThrow('openById failed');
  });
});

describe('HTML export fallback conversion', () => {
  const html = '<html><head><style>p{}</style></head><body class="doc-content">'
    + '<p><span>[[タグ：技術]]</span></p>'
    + '<p><span>導入</span><span style="font-weight:700">太字</span>'
    + '<a href="https://www.google.com/url?q=https://example.com/&amp;sa=D"><span>リンク</span></a></p>'
    + '<h2 style="font-weight:700"><span style="font-weight:700">見出し</span></h2>'
    + '<ul><li><span>項目1</span></li></ul>'
    + '<ol><li><span>番号1</span></li></ol>'
    + '<table><tr><td><p><span>列1</span></p></td><td><p><span>列2</span></p></td></tr>'
    + '<tr><td><p><span>a</span></p></td><td><p><span>b</span></p></td></tr></table>'
    + '</body></html>';

  beforeEach(() => {
    vi.clearAllMocks();
    mockProperties.getProperty.mockImplementation((key) => TEST_CONFIG[key] ?? null);
    mockUrlFetchApp.fetchAll.mockImplementation(() => { throw new Error('network down'); });
  });

  it('converts the HTML export like the DocumentApp path', () => {
    const md = Code.htmlExportToMarkdown_(html);
    expect(md).toContain('導入**太字**[リンク](https://example.com/)');
    expect(md).toContain('## 見出し');
    expect(md).not.toContain('## **');
    expect(md).toContain('- 項目1');
    expect(md).toContain('1. 番号1');
    expect(md).toContain('| 列1 | 列2 |');
    expect(md).not.toContain('タグ');
    expect(Code.extractHtmlExportTags_(html)).toEqual(['技術']);
  });

  it('falls back to the HTML export when the Docs API is disabled', () => {
    mockDocumentApp.openById.mockImplementation(() => { throw new Error('openById failed'); });
    mockUrlFetchApp.fetch.mockReturnValue({ getResponseCode: () => 403, getContentText: () => '' });
    mockDriveApp.getFileById.mockReturnValue({
      getName: () => '2026-12-08 テスト記事',
      getAs: () => ({ getDataAsString: () => html }),
    });
    const article = Code.convertArticle_('doc1', '2026-12-08 テスト記事');
    expect(article.tags).toEqual(['技術']);
    expect(article.markdown).toContain('## 見出し');
    expect(article.staleSnapshot).toBeUndefined();
  });
});
