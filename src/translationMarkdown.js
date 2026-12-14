// Pure Markdown transformation shared by full and differential article translations.

// Split a prose fragment that alone exceeds the per-call budget:
// at sentence boundaries where possible, hard at the limit
// otherwise. The parts rejoin with no separator.
export const splitLongText_ = (text, limit) => {
  const parts = [];
  let rest = String(text);
  // A limit below 1 can never advance the cut (the window is
  // empty, so the slice stays empty and the loop never ends):
  // it means "no split", the outcome a NaN limit already gave.
  if (!(limit >= 1)) return rest ? [rest] : [];
  while (rest.length > limit) {
    const window = rest.slice(0, limit);
    let cut = Math.max(
      window.lastIndexOf('。'), window.lastIndexOf('！'), window.lastIndexOf('？'),
      window.lastIndexOf('、'), window.lastIndexOf('. '),
    );
    cut = cut >= Math.floor(limit * 0.3) ? cut + 1 : limit;
    parts.push(rest.slice(0, cut));
    rest = rest.slice(cut);
  }
  if (rest) parts.push(rest);
  return parts;
};

/** -----------------------------
 *  Markdown protection: only prose is translated. The markdown
 *  is split into segments whose concatenation is the input, byte
 *  for byte; protected segments never enter a LanguageApp call,
 *  so they survive exactly:
 *   - fenced code blocks and inline code spans
 *   - URLs: bare-URL paragraphs (they become link cards), bare
 *     URLs inside prose, and link/image destinations — link and
 *     alt TEXT is translated, the destination never is
 *   - raw HTML: link-card blocks, music-track divs, grayout
 *     <img> lines, and any inline tag
 *   - [[...]] markers ([[目次]] and friends), full-width included
 *   - table separator rows and the structural prefixes of
 *     headings, list items and blockquotes
 *  ----------------------------- */
const INLINE_PROTECTED_RE_ = /(`+[^`]*`+)|(!?)\[([^\]]*)\]\(([^)]*)\)|(https?:\/\/\S+)|\[\[[^\]]*\]\]|［［[^］]*］］|(<[^>]*>)/g;
const LINE_PREFIX_RE_ = /^(#{1,6}\s+|\s*(?:[-*+]|\d+\.)\s+|\s*>\s?)/;
const TABLE_SEPARATOR_RE_ = /^\|?[\s:|-]+\|$/;

// Split one prose line into prose and protected pieces: the
// structural prefix and any inline code, link/image destination,
// bare URL, marker or HTML tag are protected; link text between
// them stays prose.
const splitProseLine_ = (line, segments) => {
  let rest = line;
  const prefix = rest.match(LINE_PREFIX_RE_);
  if (prefix) {
    segments.push({ text: prefix[0], prose: false });
    rest = rest.slice(prefix[0].length);
  }
  let last = 0;
  INLINE_PROTECTED_RE_.lastIndex = 0;
  let m;
  while ((m = INLINE_PROTECTED_RE_.exec(rest)) !== null) {
    if (m.index > last) segments.push({ text: rest.slice(last, m.index), prose: true });
    if (m[2] !== undefined) {
      // A link or image: [text](destination) — the text is prose,
      // the brackets and destination are protected.
      segments.push({ text: `${m[2]}[`, prose: false });
      if (m[3]) segments.push({ text: m[3], prose: true });
      segments.push({ text: `](${m[4]})`, prose: false });
    } else {
      segments.push({ text: m[0], prose: false });
    }
    last = m.index + m[0].length;
  }
  if (last < rest.length) segments.push({ text: rest.slice(last), prose: true });
};

export const splitMarkdownSegments_ = (markdown) => {
  const parts = String(markdown || '').split(/(\n{2,})/);
  const segments = [];
  let fenceOpen = false;
  parts.forEach((part) => {
    if (!part) return;
    if (/^\n{2,}$/.test(part)) {
      segments.push({ text: part, prose: false });
      return;
    }
    const trimmed = part.trim();
    // A block touched by a code fence (opened earlier, opening or
    // closing here) is protected as a whole.
    let fenced = fenceOpen;
    part.split('\n').forEach((line) => {
      if (line.trimStart().startsWith('```')) {
        fenced = true;
        fenceOpen = !fenceOpen;
      }
    });
    if (fenced) {
      segments.push({ text: part, prose: false });
      return;
    }
    if (trimmed.startsWith('<')
      || /^\[\[[^\]]*\]\]$/.test(trimmed)
      || /^［［[^］]*］］$/.test(trimmed)
      || /^https?:\/\/\S+$/.test(trimmed)) {
      segments.push({ text: part, prose: false });
      return;
    }
    // Prose block: translate line by line, keeping whole-line
    // HTML, bare URLs, markers and table separators protected.
    part.split('\n').forEach((line, i, lines) => {
      if (i > 0) segments.push({ text: '\n', prose: false });
      const lineTrimmed = line.trim();
      if (lineTrimmed.startsWith('<')
        || /^\[\[[^\]]*\]\]$/.test(lineTrimmed)
        || /^［［[^］]*］］$/.test(lineTrimmed)
        || /^https?:\/\/\S+$/.test(lineTrimmed)
        || TABLE_SEPARATOR_RE_.test(lineTrimmed)) {
        segments.push({ text: line, prose: false });
        return;
      }
      splitProseLine_(line, segments);
    });
  });
  return segments;
};

// Two independent 32-bit FNV-1a hashes over UTF-16 code units,
// plus the length: a compact, stable key for one prose fragment.
// (BigInt literals are a ParseError in Apps Script, so no 64-bit.)
export const fragmentKey_ = (text) => {
  const s = String(text);
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b1;
  for (let i = 0; i < s.length; i += 1) {
    const c = s.charCodeAt(i);
    h1 = Math.imul(h1 ^ c, 0x01000193);
    h2 = Math.imul(h2 ^ (c + i), 0x85ebca6b);
  }
  const hex = (h) => (h >>> 0).toString(16).padStart(8, '0');
  return `${hex(h1)}${hex(h2)}:${s.length}`;
};

/** -----------------------------
 *  Translation splice: when a reconversion changes only lines
 *  whose prose the translator would see is unchanged — or that
 *  carry no prose at all — the existing translations stay valid
 *  for every line except the changed ones, and those lines are
 *  language-independent by construction (link cards, images,
 *  bare URLs, code, markers, music embeds, lyrics: the
 *  protected side of splitMarkdownSegments_). Replacing the
 *  changed lines inside each language snapshot with the new
 *  Japanese lines and re-stamping it therefore yields exactly
 *  what a retranslation would serve for those lines, without
 *  spending LanguageApp quota — quota a regeneration-heavy
 *  article (the stuff list is rebuilt every 6 hours, changing
 *  only a few card and heading lines) would otherwise burn
 *  through on every cycle, serving Japanese in the meantime.
 *  Heading lines and single-bold-span title lines are the one
 *  exception: their text IS prose for the translator, but they
 *  carry names and titles, and serving the current Japanese
 *  line inside a translated article is the accepted trade-off
 *  (the next genuine prose edit retranslates the article in
 *  full anyway). Any other prose change keeps the old
 *  behaviour: the translations go stale and the backfill
 *  retranslates them.
 *  ----------------------------- */

// The prose fragments of every line of a markdown document,
// under the translator's own segmentation
// (splitMarkdownSegments_): fragmentsByLine[i] is the list of
// prose pieces overlapping line i, in order. Protected segments
// contribute nothing, so a line the translator would pass
// through untouched has an empty list. The segments concatenate
// to the input byte for byte, so walking them while counting
// newlines attributes every fragment to its line.
export const proseFragmentsByLine_ = (markdown) => {
  const text = String(markdown || '');
  const byLine = text.split('\n').map(() => []);
  let line = 0;
  splitMarkdownSegments_(text).forEach((seg) => {
    const pieces = seg.text.split('\n');
    if (seg.prose) {
      pieces.forEach((piece, k) => {
        if (piece && byLine[line + k]) byLine[line + k].push(piece);
      });
    }
    line += pieces.length - 1;
  });
  return byLine;
};

const HEADING_LINE_RE_ = /^#{1,6}\s+\S/;
const BOLD_TITLE_LINE_RE_ = /^\*\*[^*]+\*\*$/;

// The line indices at which newMarkdown differs from
// oldMarkdown and may be spliced into an existing translation,
// or null when the change is not spliceable: the line counts
// differ, or some differing line's prose changed (and the line
// is neither a heading nor a bold title line). A differing line
// is spliceable when it carries no prose in the new document
// (protected material), or when the prose fragments are the
// same in both documents (the change is confined to protected
// material inside the line — an image destination, a link
// target, an inline URL).
export const spliceableDiffIndices_ = (oldMarkdown, newMarkdown) => {
  const oldLines = String(oldMarkdown || '').split('\n');
  const newLines = String(newMarkdown || '').split('\n');
  if (oldLines.length !== newLines.length) return null;
  const oldFragments = proseFragmentsByLine_(oldMarkdown);
  const newFragments = proseFragmentsByLine_(newMarkdown);
  const indices = [];
  for (let i = 0; i < newLines.length; i += 1) {
    if (oldLines[i] === newLines[i]) continue;
    const nf = newFragments[i] || [];
    const of = oldFragments[i] || [];
    const sameProse = nf.length === of.length && nf.every((f, k) => f === of[k]);
    if (!nf.length || sameProse) {
      indices.push(i);
      continue;
    }
    const trimmed = newLines[i].trim();
    if (HEADING_LINE_RE_.test(trimmed) || BOLD_TITLE_LINE_RE_.test(trimmed)) {
      indices.push(i);
      continue;
    }
    return null;
  }
  return indices;
};

// Replace the given line indices of a translation with the
// lines of the new Japanese markdown. Null when the line
// counts disagree (the translation was made from a document
// of a different shape, so indices cannot be trusted).
export const applyLineSplice_ = (targetMarkdown, sourceMarkdown, indices) => {
  const target = String(targetMarkdown || '').split('\n');
  const source = String(sourceMarkdown || '').split('\n');
  if (target.length !== source.length) return null;
  indices.forEach((i) => { target[i] = source[i]; });
  return target.join('\n');
};
