import { applyLineSplice_, fragmentKey_, proseFragmentsByLine_, spliceableDiffIndices_, splitLongText_, splitMarkdownSegments_ } from './translationMarkdown.js';

export { applyLineSplice_, fragmentKey_, proseFragmentsByLine_, spliceableDiffIndices_, splitLongText_, splitMarkdownSegments_ };

/**
 * Site settings come from Script Properties, so the same code can be
 * reused for another site by changing the properties only.
 * Set them in Project Settings > Script Properties (see README "Setup").
 */
export const getConfig_ = () => {
  const props = PropertiesService.getScriptProperties();
  return {
    folderId: props.getProperty('FOLDER_ID') || '',
    pinnedIds: (props.getProperty('PRE_CACHE_PINNED_IDS') || '')
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean),
    siteTitle: props.getProperty('SITE_TITLE') || 'Blog',
    siteUrl: (props.getProperty('SITE_URL') || '').replace(/\/+$/, ''),
    siteDescription: props.getProperty('SITE_DESCRIPTION') || 'Recent articles',
  };
};
// One script property as a string ('' when unset).
const scriptProperty_ = (name) => String(PropertiesService.getScriptProperties().getProperty(name) || '');

// --- UrlFetch consumption meter ---
// Counts UrlFetchApp.fetch / fetchAll calls per Pacific Time day
// (the Apps Script UrlFetch quota resets at midnight Pacific) in
// Script Properties under urlfetch_count_YYYY-MM-DD, keeping the
// most recent 14 days. Counts are batched in memory and flushed
// to Script Properties only occasionally (see flushUrlFetchCount_),
// so metering does not add a property write to every fetch.
// Metering never breaks the caller: every failure is swallowed,
// and metering itself uses no UrlFetch. It is best-effort and may
// undercount: an execution that fetches fewer than
// URLFETCH_FLUSH_MIN_PENDING_ times drops its pending counts at
// exit instead of paying a Script Properties get+set per
// execution (20,000 single-fetch executions would otherwise add
// roughly 40,000 property operations for metering alone), and a
// flush that cannot take the script lock drops its counts too.
// Read the counts back with action=urlfetch_stats (owner
// authentication, or the dedicated URLFETCH_STATS_TOKEN below).
const URLFETCH_COUNT_PREFIX_ = 'urlfetch_count_';
const URLFETCH_COUNT_KEEP_DAYS_ = 14;
const URLFETCH_FLUSH_THRESHOLD_ = 50;
// Entry-point exit and the 10-second interval flush write only
// when at least this many counts are pending (see the best-effort
// note above). The 50-pending flush and the flush before a stats
// read (low frequency) always write, whatever the pending count.
// Flush minimum is 1 (2026-12-28): with a minimum of 20, small
// executions dropped their counts, so recorded totals could not
// explain account-wide UrlFetch quota exhaustion (ai-gas #64).
const URLFETCH_FLUSH_MIN_PENDING_ = 1;
const URLFETCH_FLUSH_INTERVAL_MS_ = 10000;
let urlFetchCleanupDate_ = '';
// Counts accumulate in memory first; Script Properties are written
// only on flush (see flushUrlFetchCount_), so a burst of fetches in
// one execution costs one get+set per day instead of one per fetch.
let urlFetchPending_ = {};
let urlFetchPendingTotal_ = 0;
let urlFetchPendingSince_ = 0;

function urlFetchPacificDate_(now) {
  const date = now || new Date();
  try {
    const formatted = Utilities.formatDate(date, 'America/Los_Angeles', 'yyyy-MM-dd');
    if (/^\d{4}-\d{2}-\d{2}$/.test(formatted)) return formatted;
  } catch (err) { /* fall through to Intl */ }
  try {
    const formatted = new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Los_Angeles', year: 'numeric', month: '2-digit', day: '2-digit',
    }).format(date);
    if (/^\d{4}-\d{2}-\d{2}$/.test(formatted)) return formatted;
  } catch (err) { /* fall through to UTC */ }
  return date.toISOString().slice(0, 10);
}

// Writes the in-memory pending counts to Script Properties: one
// get+set per pending day (normally a single day), plus the 14-day
// cleanup at most once per execution. Called when the pending
// total reaches URLFETCH_FLUSH_THRESHOLD_, when a fetch arrives at
// least URLFETCH_FLUSH_INTERVAL_MS_ after the first pending count
// (with minPending = URLFETCH_FLUSH_MIN_PENDING_, so a handful of
// counts is kept in memory instead of written), before
// urlFetchStats_ reads (no minPending: a stats read is low
// frequency, so it always flushes), and from
// flushUrlFetchCountOnExit_ at the exit of the main entry points.
// The get+set runs under LockService.getScriptLock() so concurrent
// executions cannot read the same current value and overwrite each
// other's addition. tryLock waits only briefly: metering must not
// stall the caller, so a flush that cannot take the lock drops
// its pending counts rather than retrying or writing unlocked.
// Where LockService is unavailable (unit tests), the write goes
// ahead unlocked instead of breaking.
function flushUrlFetchCount_(minPending) {
  try {
    if (!urlFetchPendingTotal_) return;
    if (minPending && urlFetchPendingTotal_ < minPending) return;
    const pending = urlFetchPending_;
    urlFetchPending_ = {};
    urlFetchPendingTotal_ = 0;
    urlFetchPendingSince_ = 0;
    let lock = null;
    let lockAcquired = false;
    if (typeof LockService !== 'undefined' && LockService
        && typeof LockService.getScriptLock === 'function') {
      try {
        lock = LockService.getScriptLock();
      } catch (err) {
        // Lock service present but failing: drop the counts
        // instead of writing unlocked and risking an overwrite.
        return;
      }
    }
    if (lock && typeof lock.tryLock === 'function') {
      let alreadyHeld = false;
      try {
        alreadyHeld = typeof lock.hasLock === 'function' && lock.hasLock();
      } catch (err) { alreadyHeld = false; }
      if (!alreadyHeld) {
        let acquired = false;
        try { acquired = lock.tryLock(500); } catch (err) { acquired = false; }
        if (!acquired) return; // drop pending; never stall the caller
        lockAcquired = true;
      }
      // alreadyHeld: the caller already holds the script lock, so
      // this execution is exclusive already. Do not release a lock
      // this flush did not take (tryLock is a no-op then, and
      // releaseLock would drop the caller's lock early).
    }
    try {
      const props = PropertiesService.getScriptProperties();
      const dates = Object.keys(pending).sort();
      dates.forEach((date) => {
        const key = URLFETCH_COUNT_PREFIX_ + date;
        const current = parseInt(props.getProperty(key), 10);
        props.setProperty(key, String((Number.isFinite(current) ? current : 0) + pending[date]));
      });
      const today = dates[dates.length - 1];
      if (urlFetchCleanupDate_ !== today) {
        urlFetchCleanupDate_ = today;
        const cutoff = new Date(today + 'T00:00:00Z');
        cutoff.setUTCDate(cutoff.getUTCDate() - (URLFETCH_COUNT_KEEP_DAYS_ - 1));
        const cutoffKey = URLFETCH_COUNT_PREFIX_ + cutoff.toISOString().slice(0, 10);
        const all = props.getProperties ? props.getProperties() : {};
        Object.keys(all || {}).forEach((k) => {
          if (/^urlfetch_count_\d{4}-\d{2}-\d{2}$/.test(k) && k < cutoffKey) {
            try { props.deleteProperty(k); } catch (err) { /* ignore */ }
          }
        });
      }
    } finally {
      if (lockAcquired) {
        try { lock.releaseLock(); } catch (err) { /* ignore */ }
      }
    }
  } catch (err) { /* metering must never break the caller */ }
}

// Entry-point exit flush: write only when at least
// URLFETCH_FLUSH_MIN_PENDING_ counts are pending; below that, drop
// them. Best-effort undercount, on purpose: most executions fetch
// once or twice, and a Properties get+set for each of those would
// cost about two property operations per fetch metered.
function flushUrlFetchCountOnExit_() {
  try {
    if (urlFetchPendingTotal_ >= URLFETCH_FLUSH_MIN_PENDING_) {
      flushUrlFetchCount_();
      return;
    }
    urlFetchPending_ = {};
    urlFetchPendingTotal_ = 0;
    urlFetchPendingSince_ = 0;
  } catch (err) { /* metering must never break the caller */ }
}

function recordUrlFetch_(count) {
  try {
    const n = Number(count);
    if (!Number.isFinite(n) || n <= 0) return;
    const now = Date.now();
    if (urlFetchPendingTotal_ > 0 && urlFetchPendingSince_
        && now - urlFetchPendingSince_ >= URLFETCH_FLUSH_INTERVAL_MS_) {
      // Interval flush, but only once enough counts are pending;
      // below that they stay in memory and keep accumulating.
      flushUrlFetchCount_(URLFETCH_FLUSH_MIN_PENDING_);
    }
    const today = urlFetchPacificDate_();
    if (!urlFetchPendingTotal_) urlFetchPendingSince_ = now;
    urlFetchPending_[today] = (urlFetchPending_[today] || 0) + n;
    urlFetchPendingTotal_ += n;
    if (urlFetchPendingTotal_ >= URLFETCH_FLUSH_THRESHOLD_) {
      flushUrlFetchCount_();
    }
  } catch (err) { /* metering must never break the caller */ }
}

function meteredFetch_(url, params) {
  recordUrlFetch_(1);
  return params === undefined ? UrlFetchApp.fetch(url) : UrlFetchApp.fetch(url, params);
}

function meteredFetchAll_(requests) {
  recordUrlFetch_(Array.isArray(requests) ? requests.length : 0);
  return UrlFetchApp.fetchAll(requests);
}

function urlFetchStats_() {
  flushUrlFetchCount_();
  const counts = {};
  try {
    const props = PropertiesService.getScriptProperties();
    const all = props.getProperties ? props.getProperties() : {};
    Object.keys(all || {}).sort().forEach((k) => {
      const match = /^urlfetch_count_(\d{4}-\d{2}-\d{2})$/.exec(k);
      if (!match) return;
      const value = parseInt(all[k], 10);
      counts[match[1]] = Number.isFinite(value) ? value : 0;
    });
  } catch (err) { /* return whatever was collected */ }
  return { ok: true, counts };
}

export const CACHE_TTL = 600;
export const CACHE_SIZE_LIMIT = 100000;
export const PRE_CACHE_LIMIT = 10;
export const RSS_CACHE_LIMIT = 50;
// Time budget for converting stale article snapshots in one
// preCacheAll run; articles it cannot reach stay stale and are
// picked up by the next run, so repeated runs converge.
export const SNAPSHOT_BUDGET_MS = 240000;
// Overall deadline for the article work of one preCacheAll run,
// measured from the run start. Apps Script kills an execution at
// 360 s; before this cap the stages could stack past it (the
// snapshot budget plus a second budget window for hot-set
// translation is 480 s on paper, and 2026-12-12 saw three
// timeouts in 130 runs). Work that cannot start by the deadline
// — conversion, translation, OG fetching — is deferred to the
// next run instead, and the remaining ~60 s covers the tail
// stages (cleanup, tags, dispatch) plus one in-flight call
// overshooting its check.
export const PRE_CACHE_DEADLINE_MS = 300000;
// The current preCacheAll run's overall deadline (epoch ms), or
// 0 outside a run. Conversion helpers reached from the run (OG
// resolution) cap their own budgets at it; on-demand reads and
// manual refreshes run with 0 and keep their previous behaviour.
let preCacheRunDeadline_ = 0;
export const IMAGE_FOLDER_NAME = 'images';

/**
 * [Batch Process] Run periodically to update properties
 */
export const preCacheAll = (forceDispatch = false) => {
  try { return preCacheAll_(forceDispatch); } finally { flushUrlFetchCountOnExit_(); }
};
const preCacheAll_ = (forceDispatch = false) => {
  PropertiesService.getScriptProperties().deleteProperty('DEBUG_LOGS');
  console.log('Logs cleared');

  // Stage timings: a run that dies at the execution limit leaves
  // these lines behind, so the last one printed (and the totals)
  // show where the time went.
  const runStart = Date.now();
  const runDeadline = runStart + PRE_CACHE_DEADLINE_MS;
  // Tail stages (cleanup, tags) may use half the reserve; the
  // rest covers the dispatch fetch and in-flight overshoot.
  const tailDeadline = runDeadline + 30000;
  preCacheRunDeadline_ = runDeadline;
  // Work deferred because the overall deadline passed, counted
  // for one summary line at the end of the article stage.
  let deferredArticles = 0;
  let deferredTranslations = 0;
  let stageStart = runStart;
  const stageLog = (label) => {
    const now = Date.now();
    console.log(`Stage ${label}: ${now - stageStart} ms (total ${now - runStart} ms)`);
    stageStart = now;
  };

  const cache = CacheService.getScriptCache();
  const config = getConfig_();
  const docs = listDocsSortedByTitle_(config.folderId);
  const allIds = docs.map((d) => d.id);
  const listPayload = JSON.stringify(allIds);

  const titles = titlesById_(docs);
  try {
    if (listPayload.length < CACHE_SIZE_LIMIT) {
      cache.put('0', listPayload, CACHE_TTL);
      console.log('List saved');
    }
    const titlesPayload = JSON.stringify(titles);
    if (titlesPayload.length < CACHE_SIZE_LIMIT) {
      cache.put('titles', titlesPayload, CACHE_TTL);
      console.log('Titles saved');
    }
  } catch (e) {
    console.error(`Failed to save list: ${e.message}`);
  }
  stageLog('list/titles');

  // Two layers are maintained here. The Drive snapshot layer is
  // the durable one: every article whose snapshot is missing or
  // older than its Doc is (re)converted and stored, so reads never
  // have to convert (readDriveArticleCache_ holds the freshness
  // rule). The CacheService layer is only a by-product of
  // conversion: an article converted in this run is also put into
  // CacheService when it belongs to the hot set below, while
  // unchanged articles are not re-warmed — reads serve them from
  // their Drive snapshots instead. The hot set (the newest
  // PRE_CACHE_LIMIT articles, plus any pinned articles,
  // PRE_CACHE_PINNED_IDS) now only decides conversion order and
  // budget exemption. Pinned articles no longer need special
  // storage treatment (every article gets a snapshot now); they
  // are simply converted first.
  // Translations ride on the same pass (see the translation
  // section): an article converted here is translated here too,
  // and an article whose Japanese snapshot is already fresh gets
  // any missing or stale translation built from that snapshot —
  // under the same deadline, so overflow defers to later runs.
  const targetIds = allIds.slice(0, PRE_CACHE_LIMIT);
  for (const id of config.pinnedIds) {
    if (allIds.includes(id) && !targetIds.includes(id)) targetIds.push(id);
  }
  const targetSet = new Set(targetIds);

  // Hot-set articles convert first and are exempt from the
  // snapshot budget (they are few); the remaining articles share
  // that budget. Neither exemption crosses the overall run
  // deadline: anything that cannot start by then is deferred to
  // the next run, hot set included.
  const orderedIds = [...targetIds, ...allIds.filter((id) => !targetSet.has(id))];
  const snapshotDeadline = Math.min(Date.now() + SNAPSHOT_BUDGET_MS, runDeadline);
  const convertedTags = {};

  // A project can cap the translation backfill with the
  // TRANSLATE_BACKFILL_LIMIT script property: when it holds a
  // positive integer N, only the first N articles in list order
  // (newest first) are considered for translation in this pass.
  // The staging project sets it to 1 — it only previews the
  // newest draft — so its runs stop competing with production
  // for the account-wide LanguageApp daily quota. Unset, empty
  // or invalid means no limit. The read path is unaffected: an
  // article opened directly is still translated on demand.
  const backfillLimit = Number.parseInt(scriptProperty_('TRANSLATE_BACKFILL_LIMIT'), 10);
  const backfillIds = backfillLimit > 0 ? new Set(allIds.slice(0, backfillLimit)) : null;

  // Translation stops for the rest of the day once the
  // LanguageApp quota is reported exhausted (see the quota
  // guard further down); this flag lets the pass skip the
  // attempt entirely instead of failing once per article and
  // language for the rest of the run.
  let quotaExhausted = translateQuotaBlocked_();

  // The TRANSLATE_PER_RUN_LIMIT script property caps how many
  // articles one run may freshly translate, so a burst of new
  // or changed articles spreads over several runs instead of
  // burning the day's quota in one go. Unset, empty or invalid
  // means no cap. Splice carry-overs spend no quota and are
  // not counted.
  const perRunLimit = Number.parseInt(scriptProperty_('TRANSLATE_PER_RUN_LIMIT'), 10);
  let translatedThisRun = 0;
  // Stale/missing languages skipped without an attempt, counted
  // so the run can log one summary line instead of stopping
  // silently (2026-12-11: a whole day of silent skips).
  let quotaSkips = 0;
  let cooldownSkips = 0;
  // Article id -> languages whose translation landed (or was
  // carried over) in this run. At the tail of the run the
  // persisted translation-status snapshot is updated for these
  // articles only, so the dashboard display catches up with the
  // batch without rescanning every article's snapshots.
  const translatedLangsById = new Map();
  const noteTranslated_ = (id, lang) => {
    if (!translatedLangsById.has(id)) translatedLangsById.set(id, new Set());
    translatedLangsById.get(id).add(lang);
  };

  // Freshness is decided from the snapshot index (one small file)
  // instead of downloading every snapshot just to compare stamps:
  // an entry whose stamp still matches the Doc's modified time is
  // served as-is, and its snapshot is only opened when its title
  // drifted. Articles the
  // index does not know (or cannot date) fall back to reading the
  // snapshot itself, exactly as before, and backfill their entry
  // so the next run stays cheap.
  const modifiedById = {};
  docs.forEach((d) => { modifiedById[d.id] = d.modified; });
  const snapshotIndex = readSnapshotIndex_();
  let snapshotIndexDirty = false;
  // Translated titles on record, per language. Their stamps are
  // the freshness record for the language snapshots: an entry
  // stamped with the Doc's current modified time means the
  // translation was made from the current article.
  const langTitles = { en: readLangTitles_('en'), zh: readLangTitles_('zh') };
  // Stamps dropped during this run (a title patch, or an article
  // that left the folder). They are applied to a fresh read of
  // each map at the end of the run, never to the copies above:
  // additions are recorded the moment a translation lands (see
  // ensureLangSnapshots_), so a run that is killed mid-way or
  // overlapped by the next trigger cannot take the run's recorded
  // progress with it, and this cleanup cannot clobber entries
  // another writer added meanwhile.
  const langTitlesRemoved = { en: new Set(), zh: new Set() };
  const langEntryFresh_ = (lang, id) => {
    const entry = langTitles[lang][id];
    return Boolean(entry && modifiedById[id] != null && entry.sourceModified === modifiedById[id]);
  };
  // (Re)build the language snapshots of one article whose current
  // Japanese form is in hand. Languages already fresh are
  // skipped; a language whose turn comes after the snapshot
  // deadline is left stale for a later run (or an on-demand
  // read), exactly like conversion itself. Failures keep the
  // previous snapshot and are retried next run. The language
  // order alternates with the article's position, so when the
  // budget runs out mid-article the unfinished language is not
  // always the same one. Articles outside the
  // TRANSLATE_BACKFILL_LIMIT window (backfillIds) are skipped
  // entirely.
  const ensureLangSnapshots_ = (id, article, position) => {
    if (!article) return;
    if (backfillIds && !backfillIds.has(id)) return;
    let counted = false;
    const langs = position % 2 === 0 ? ARTICLE_LANGS : [...ARTICLE_LANGS].reverse();
    for (const lang of langs) {
      if (langEntryFresh_(lang, id)) continue;
      if (Date.now() > runDeadline) { deferredTranslations += 1; continue; }
      if (quotaExhausted) { quotaSkips += 1; continue; }
      if (translateCoolingDown_(id, lang)) { cooldownSkips += 1; continue; }
      if (!targetSet.has(id) && Date.now() > snapshotDeadline) continue;
      if (!counted) {
        if (perRunLimit > 0 && translatedThisRun >= perRunLimit) return;
        counted = true;
        translatedThisRun += 1;
      }
      // The translation itself stops at the deadline (hot-set
      // articles, which may start late, get one extra budget
      // window, capped at the overall run deadline): one huge
      // article aborts and keeps its previous snapshot instead
      // of consuming the whole run. Partial fragment progress
      // is already saved per batch, so the next run resumes.
      const deadline = Math.min(
        snapshotDeadline + (targetSet.has(id) ? SNAPSHOT_BUDGET_MS : 0),
        runDeadline,
      );
      try {
        const translated = translateArticle_(article, lang, deadline);
        writeDriveArticleLangCache_(translated, lang);
        const entry = { title: translated.title, sourceModified: modifiedById[id] };
        langTitles[lang][id] = entry;
        langTitlesRemoved[lang].delete(id);
        recordLangTitle_(lang, id, entry);
        noteTranslated_(id, lang);
        console.log(`Translated: ${translated.title} (${lang})`);
      } catch (e) {
        if (isTranslateQuotaStop_(e)) quotaExhausted = true;
        else markTranslateFailed_(id, lang);
        console.error(`Failed to translate ID:${id} (${lang}): ${e.message}`);
      }
    }
  };
  // Carry the existing translations over a reconversion whose
  // changes are all spliceable (see spliceableDiffIndices_):
  // each stale language snapshot gets the changed lines from
  // the new Japanese markdown and is re-stamped through the
  // same bookkeeping as a landed translation, so the language
  // pass below sees it fresh and never calls LanguageApp for
  // it. A changed article title, or any prose change, leaves
  // every language stale, exactly as before. `previous` is the
  // outgoing Japanese snapshot, read by the caller before the
  // reconversion overwrote it. Splicing spends no LanguageApp
  // quota, so the TRANSLATE_BACKFILL_LIMIT window (which exists
  // to protect that quota) does not apply to it.
  const spliceTranslations_ = (id, previous, article) => {
    // The carry-over itself is shared with the request-time
    // conversion path (see carryTranslationsOver_); this adapter
    // only mirrors the result into the run's in-memory titles
    // maps, so the language pass below sees the carried-over
    // languages as fresh and never calls LanguageApp for them.
    for (const { lang, title } of carryTranslationsOver_(id, previous, article, modifiedById[id])) {
      langTitles[lang][id] = { title, sourceModified: modifiedById[id] };
      langTitlesRemoved[lang].delete(id);
      noteTranslated_(id, lang);
      console.log(`Translation carried over: ${title} (${lang})`);
    }
  };
  // A rename also moves the Doc's modified time (forcing a
  // reconversion), but patch a drifted snapshot title in place as
  // well so it never has to wait for one.
  const patchSnapshotTitle_ = (snapshot, id) => {
    if (titles[id] && snapshot.title !== titles[id]) {
      writeDriveArticleCache_({ ...snapshot, title: titles[id] });
      snapshot.title = titles[id];
      console.log(`Snapshot title updated: ${titles[id]}`);
      // The translations were made from the old title: drop
      // their freshness stamps so the language pass below
      // rebuilds them from the corrected article.
      ARTICLE_LANGS.forEach((lang) => {
        if (langTitles[lang][id]) {
          delete langTitles[lang][id];
          langTitlesRemoved[lang].add(id);
        }
      });
    }
  };
  const rememberIndex_ = (id, title, tags) => {
    if (modifiedById[id] == null) return;
    snapshotIndex[id] = { sourceModified: modifiedById[id], title, tags };
    snapshotIndexDirty = true;
  };

  let reconvertedCount = 0;
  const reconvertedIds = [];
  let slowestConversion = null;
  let position = 0;
  for (const id of orderedIds) {
    const articlePosition = position;
    position += 1;
    if (Date.now() > runDeadline) {
      // Overall deadline: defer every article not yet reached
      // (freshness checks included) to the next run, so the
      // tail stages still get their reserved time. Tags for
      // the deferred ids carry over from the previous map.
      deferredArticles += orderedIds.length - articlePosition;
      break;
    }
    try {
      const entry = snapshotIndex[id];
      const entryFresh = entry && modifiedById[id] != null
        && entry.sourceModified === modifiedById[id] && Array.isArray(entry.tags);
      if (entryFresh) {
        convertedTags[id] = entry.tags;
        let snapshot = null;
        if (titles[id] && entry.title !== titles[id]) {
          snapshot = readDriveArticleCache_(id);
          if (snapshot) patchSnapshotTitle_(snapshot, id);
          // entryFresh means entry.sourceModified === modifiedById[id],
          // so rememberIndex_ writes exactly the entry being refreshed.
          rememberIndex_(id, titles[id], entry.tags);
        }
        // The Japanese snapshot is current, but a translation may
        // be missing or stale (the first runs after translation
        // shipped, or a title patch above): build it from the
        // snapshot, reading the snapshot only when some language
        // actually needs it.
        if (ARTICLE_LANGS.some((lang) => !langEntryFresh_(lang, id))) {
          snapshot = snapshot || readDriveArticleCache_(id);
          if (snapshot) ensureLangSnapshots_(id, snapshot, articlePosition);
        }
        continue;
      }
      const snapshot = readDriveArticleCache_(id);
      if (snapshot) {
        // Fresh enough to serve as-is.
        patchSnapshotTitle_(snapshot, id);
        rememberIndex_(id, snapshot.title, snapshot.tags);
        convertedTags[id] = snapshot.tags;
        ensureLangSnapshots_(id, snapshot, articlePosition);
        continue;
      }
      if (!targetSet.has(id) && Date.now() > snapshotDeadline) continue;
      const conversionStart = Date.now();
      const article = convertArticle_(id, titles[id]);
      const title = article.title;
      convertedTags[id] = article.tags;
      if (article.staleSnapshot) {
        // Conversion failed on every tier; the previous snapshot
        // stays as it is. Remembering the index entry keeps the
        // article listed with its tags, but the snapshot must not
        // be rewritten (that would stamp stale text as fresh) and
        // the translations must not be rebuilt from it.
        rememberIndex_(id, title, article.tags);
        continue;
      }
      // Read the outgoing Japanese snapshot before the write
      // below replaces it: when the reconversion changed only
      // spliceable lines, the existing translations are carried
      // over instead of retranslated (see spliceTranslations_).
      const previous = readDriveArticleCacheRaw_(id);
      writeDriveArticleCache_(article);
      rememberIndex_(id, title, article.tags);
      if (previous) spliceTranslations_(id, previous, article);
      ensureLangSnapshots_(id, article, articlePosition);
      reconvertedCount += 1;
      reconvertedIds.push(id);
      const conversionMs = Date.now() - conversionStart;
      if (!slowestConversion || conversionMs > slowestConversion.ms) {
        slowestConversion = { title, ms: conversionMs };
      }

      const articlePayload = JSON.stringify(article);
      if (articlePayload.length < CACHE_SIZE_LIMIT) {
        if (targetSet.has(id)) cache.put(id, articlePayload, CACHE_TTL);
        console.log(`Saved: ${title}`);
      } else {
        console.log(`Saved to Drive cache: ${title}`);
      }
    } catch (e) {
      console.error(`Failed to save ID:${id}: ${e.message}`);
    }
  }

  stageLog(`articles (${orderedIds.length} checked, ${reconvertedCount} reconverted${slowestConversion ? `, slowest: ${slowestConversion.title} ${slowestConversion.ms} ms` : ''})`);
  if (quotaSkips || cooldownSkips) {
    console.log(`Translation skipped: quota guard ${quotaSkips}, cooldown ${cooldownSkips} (article-languages)`);
  }
  if (deferredArticles || deferredTranslations) {
    console.log(`Deferred to next run (overall deadline): ${deferredArticles} article(s), ${deferredTranslations} translation(s)`);
  }

  // Drop index entries for articles that left the folder, then
  // persist the index if anything in this run changed it.
  const liveIdSet = new Set(allIds);
  for (const id of Object.keys(snapshotIndex)) {
    if (!liveIdSet.has(id)) {
      delete snapshotIndex[id];
      snapshotIndexDirty = true;
    }
  }
  if (snapshotIndexDirty) writeSnapshotIndex_(snapshotIndex);

  // Drop translated-title entries for articles that left the
  // folder. The drops are applied to a fresh read of each map,
  // so entries recorded since this run started (its own
  // translations are already persisted; a concurrent on-demand
  // store is possible too) survive the cleanup.
  for (const lang of ARTICLE_LANGS) {
    for (const id of Object.keys(langTitles[lang])) {
      if (!liveIdSet.has(id)) {
        delete langTitles[lang][id];
        langTitlesRemoved[lang].add(id);
      }
    }
  }
  for (const lang of ARTICLE_LANGS) {
    if (!langTitlesRemoved[lang].size) continue;
    const entries = readLangTitles_(lang);
    let changed = false;
    for (const id of langTitlesRemoved[lang]) {
      if (id in entries) {
        delete entries[id];
        changed = true;
      }
    }
    if (changed) writeLangTitles_(lang, entries);
  }

  if (Date.now() > tailDeadline) {
    console.log('Cleanup deferred to next run (overall deadline)');
  } else {
    pruneOrphanSnapshots_(allIds, tailDeadline);
    pruneOrphanImages_(Date.now(), tailDeadline);
  }
  stageLog('cleanup');

  // Warm the tags map (every article, not only the ones converted
  // above) so list/titles responses can serve it straight from
  // CacheService. Converted articles seed the map from the payloads
  // just built; the rest are resolved from their cached payloads or
  // a tags-only scan. The scan budget does not always reach every
  // article (~20 cold Doc opens against a 20s budget), so the map
  // is saved even then: ids the scan could not reach carry over
  // their value from the persistent Drive copy instead of making
  // the whole map unsavable. Ids whose saved value is missing or
  // empty are scanned first on the next run, so repeated runs
  // converge to a fully resolved map instead of starving the
  // same tail every time.
  try {
    if (Date.now() > tailDeadline) throw new Error('overall deadline');
    const previousTags = readDriveTagsMap_() || {};
    const restIds = allIds.filter((id) => !(id in convertedTags));
    const needsScan = (id) => !(Array.isArray(previousTags[id]) && previousTags[id].length);
    restIds.sort((a, b) => (needsScan(a) ? 0 : 1) - (needsScan(b) ? 0 : 1));
    const { tags: restTags, complete, unresolved } = buildTagsMap_(restIds, cache, { scanDocs: true, deadline: tailDeadline });
    const unresolvedSet = new Set(unresolved);
    const tags = {};
    allIds.forEach((id) => {
      if (id in convertedTags) tags[id] = convertedTags[id];
      else if (!unresolvedSet.has(id)) tags[id] = restTags[id];
      else if (id in previousTags) tags[id] = previousTags[id];
      else tags[id] = [];
    });
    const tagsPayload = JSON.stringify(tags);
    if (tagsPayload.length < CACHE_SIZE_LIMIT) {
      cache.put(TAGS_CACHE_KEY, tagsPayload, CACHE_TTL);
      // Persist the same map to Drive: the CacheService copy expires
      // after CACHE_TTL, and getTagsMap_ falls back to this copy
      // instead of resolving most ids to no tags in the gap.
      writeDriveTagsMap_(tags);
      console.log(complete ? 'Tags saved' : `Tags saved (partial: ${unresolved.length} carried over)`);
    } else {
      console.error('Tags map too large; not saved');
    }
  } catch (e) {
    if (e.message === 'overall deadline') console.log('Tags deferred to next run (overall deadline)');
    else console.error(`Failed to save tags: ${e.message}`);
  }
  stageLog('tags');

  // Refresh the persisted translation-status snapshot for the
  // articles translated in this run only (see
  // refreshTranslationStatusForArticles_): the served snapshot
  // otherwise keeps reporting them untranslated until its
  // 6-hour serve window expires and the endpoint recomputes.
  // Best-effort, like the dispatch below.
  if (translatedLangsById.size) {
    try {
      refreshTranslationStatusForArticles_(translatedLangsById, titles);
    } catch (e) {
      console.error(`Translation status refresh failed: ${e.message}`);
    }
    stageLog('translation status');
  }

  // Kick the blog's shell/OGP generation when articles have been
  // published since the previous run. Fully best-effort: a failure
  // here is logged and never fails the cache refresh itself.
  try {
    dispatchOgpGenerationForNewArticles_(allIds, forceDispatch ? allIds : reconvertedIds.filter((id) => !config.pinnedIds.includes(id)));
  } catch (e) {
    console.error(`OGP dispatch check failed: ${e.message}`);
  }
  stageLog('ogp dispatch');

  preCacheRunDeadline_ = 0;
  console.log(`preCacheAll finished: ${Date.now() - runStart} ms`);

};

/**
 * [Manual] Re-convert one article and refresh its stores, for when
 * a snapshot must be rebuilt without editing the Doc — link-card
 * (OGP) data, for example, stays frozen inside a snapshot until
 * the Doc changes. Run from the editor with the article's Doc id,
 * or simply delete the article's snapshot file in the
 * article-cache folder and let the next read or preCacheAll run
 * rebuild it.
 */
export const refreshArticleSnapshot = (docId) => {
  const info = getDocInfoInFolder_(getConfig_().folderId, docId);
  if (!info.exists) {
    console.log(`Article not found in folder: ${docId}`);
    return null;
  }
  const article = convertArticle_(docId, info.title);
  if (article.staleSnapshot) {
    console.log(`Snapshot refresh failed, keeping previous snapshot: ${article.title}`);
    return article;
  }
  const cache = CacheService.getScriptCache();
  if (typeof cache.remove === 'function') cache.remove(docId);
  storeConvertedArticle_(article, cache);
  // Refresh the translations from the same conversion, so a
  // manual rebuild never leaves them serving the old text. A
  // translation failure only logs: the Japanese snapshot is
  // already stored, and the stale translation is rebuilt by the
  // next preCacheAll run or language read.
  for (const lang of ARTICLE_LANGS) {
    try {
      storeTranslatedArticle_(article, lang);
    } catch (e) {
      log_(`Snapshot translation failed (${lang}): ${e.message}`);
    }
  }
  console.log(`Snapshot refreshed: ${article.title}`);
  return article;
};

/**
 * Create RSS source data (JSON string) and save to PropertiesService.
 */
export const dailyRSSCache = () => {
  try {
    const cache = CacheService.getScriptCache();
    const config = getConfig_();
    const cachedList = cache.get('0');
    const allIds = cachedList ? JSON.parse(cachedList) : listDocIdsSortedByTitle_(config.folderId);
    if (!cachedList) log_('RSS Cache: No article list found in cache. Getting from Drive...');

    const itemsToSave = allIds.slice(0, RSS_CACHE_LIMIT).map((id) => {
      const cachedArticle = cache.get(id);
      if (cachedArticle) return JSON.parse(cachedArticle);
      const driveCached = readDriveArticleCache_(id);
      if (driveCached) return driveCached;
      log_(`RSS Cache: Article (ID:${id}) not in cache. Fetching from DocumentApp...`);
      try {
        const article = convertArticle_(id);
        return { id, title: article.title, markdown: article.markdown };
      } catch (e) {
        log_(`RSS Cache: Failed to fetch article ${id}: ${e.message}`);
        return null;
      }
    }).filter(Boolean).map((article) => {
      const item = {
        id: article.id,
        title: article.title,
        url: `${config.siteUrl}/${article.id}`,
        content: article.markdown,
      };
      if (getByteLength_(JSON.stringify(item)) > 9000) {
        const safeChars = Math.floor((9000 - JSON.stringify({ ...item, content: '' }).length - 10) / 3);
        item.content = `${item.content.substring(0, Math.max(0, safeChars))}...`;
      }
      return item;
    });

    if (itemsToSave.length === 0) {
      log_('RSS Cache: No articles to save.');
      return;
    }

    const buckets = [];
    let currentBucket = [];
    let totalBytes = 0;
    const TOTAL_LIMIT = 450000;

    for (const item of itemsToSave) {
      const nextBucketStr = JSON.stringify([...currentBucket, item]);
      const nextBucketBytes = getByteLength_(nextBucketStr);
      if (nextBucketBytes > 9000) {
        if (currentBucket.length > 0) {
          const bucketBytes = getByteLength_(JSON.stringify(currentBucket));
          if (totalBytes + bucketBytes > TOTAL_LIMIT) break;
          buckets.push(currentBucket);
          totalBytes += bucketBytes;
          currentBucket = [item];
        } else {
          if (totalBytes + nextBucketBytes > TOTAL_LIMIT) break;
          buckets.push([item]);
          totalBytes += nextBucketBytes;
          currentBucket = [];
        }
      } else {
        currentBucket.push(item);
      }
    }
    if (currentBucket.length > 0) {
      const bucketStr = JSON.stringify(currentBucket);
      if (totalBytes + getByteLength_(bucketStr) <= TOTAL_LIMIT) buckets.push(currentBucket);
    }

    const props = PropertiesService.getScriptProperties();
    const oldIndexStr = props.getProperty('RSS_DATA');
    if (oldIndexStr) {
      try {
        const oldKeys = JSON.parse(oldIndexStr);
        if (Array.isArray(oldKeys)) oldKeys.forEach((k) => k !== 'RSS_DATA' && props.deleteProperty(k));
      } catch (e) { /* ignore */ }
    }

    const newKeys = buckets.map((bucket, i) => {
      const key = `RSS_DATA${(i + 1).toString().padStart(3, '0')}`;
      props.setProperty(key, JSON.stringify(bucket));
      return key;
    });

    props.setProperty('RSS_DATA', JSON.stringify(newKeys));
    log_(`RSS Cache: Saved ${itemsToSave.length} articles across ${newKeys.length} properties.`);
  } catch (e) {
    log_(`RSS Cache Error: ${e.message}`);
  }
};

/**
 * Helper to get byte length of a string in GAS
 */
const getByteLength_ = s => Utilities.newBlob(s).getBytes().length;

/**
 * Clear all cache entries used by the application
 */
export const clearCacheAll = () => {
  const allIds = listDocIdsSortedByTitle_(getConfig_().folderId);
  CacheService.getScriptCache().removeAll(['0', ...allIds]);
  console.log('Cache cleared');
};

/** -----------------------------
 *  Drive-backed article snapshots: the durable store of converted
 *  articles, for every article regardless of size (CacheService
 *  above it is only a short-lived hot layer, and cannot hold
 *  payloads over 100 KB per value anyway). The converted JSON is
 *  kept in an "article-cache" subfolder of the article folder,
 *  stamped with the source Doc's last-modified time; a read only
 *  serves it when the stamp still matches, so an edited Doc is
 *  never shadowed by a stale conversion.
 *  ----------------------------- */
export const ARTICLE_CACHE_FOLDER_NAME = 'article-cache';

export const getArticleCacheFolder_ = () => {
  // Resolved per call on purpose: Apps Script does not persist module state
  // across executions, so memoizing the folder would buy nothing in
  // production (and it makes tests order-dependent).
  const parent = DriveApp.getFolderById(getConfig_().folderId);
  const folders = parent.getFoldersByName(ARTICLE_CACHE_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : parent.createFolder(ARTICLE_CACHE_FOLDER_NAME);
};

const readSnapshotFile_ = (fileName, docId) => {
  try {
    const files = getArticleCacheFolder_().getFilesByName(fileName);
    if (!files.hasNext()) return null;
    const data = JSON.parse(files.next().getBlob().getDataAsString('UTF-8'));
    const sourceModified = DriveApp.getFileById(docId).getLastUpdated().getTime();
    // Entries written before article tags existed carry no tags
    // array; treat them as missing so the article is reconverted
    // (and the entry rewritten by the next preCacheAll) instead of
    // serving a payload the API contract no longer matches.
    if (!data || data.sourceModified !== sourceModified || !data.markdown || !Array.isArray(data.tags)) return null;
    return { id: data.id, title: data.title, markdown: data.markdown, tags: data.tags };
  } catch (e) {
    log_(`Drive article cache read failed (${docId}): ${e.message}`);
    return null;
  }
};

export const readDriveArticleCache_ = (docId) => readSnapshotFile_(`${docId}.json`, docId);

// Read-through warming: an article served from its Drive
// snapshot is also stored in CacheService, so repeat views
// within CACHE_TTL take the hot layer instead of re-reading
// the snapshot file (and re-checking the Doc's modified time)
// on every request. The freshness rules are unchanged: an
// entry is written only after the snapshot passed its
// freshness check, and it lives no longer than the entry a
// conversion would have written. Oversized articles stay
// Drive-only, exactly as at conversion time.
const warmArticleCache_ = (cache, key, article) => {
  try {
    const payload = JSON.stringify(article);
    if (payload.length < CACHE_SIZE_LIMIT) {
      (cache || CacheService.getScriptCache()).put(key, payload, CACHE_TTL);
    }
  } catch (e) { /* serving the article matters more than warming */ }
};

/** -----------------------------
 *  Translated article snapshots: beside every Japanese snapshot
 *  (<id>.json) the article-cache folder can hold one snapshot per
 *  supported language (<id>.en.json / <id>.zh.json), in the same
 *  JSON format and stamped with the same source Doc modified
 *  time, so the freshness rule above applies unchanged: a
 *  translation is served only while the Doc it was made from is
 *  still current. See the translation section below.
 *  ----------------------------- */
export const ARTICLE_LANGS = ['en', 'zh'];
// LanguageApp target codes per article language.
export const LANG_TARGETS = { en: 'en', zh: 'zh-CN' };

export const langSnapshotFileName_ = (docId, lang) => `${docId}.${lang}.json`;

export const readDriveArticleLangCache_ = (docId, lang) => readSnapshotFile_(langSnapshotFileName_(docId, lang), docId);

// readSnapshotFile_ without the freshness rule: the previous
// conversion stored in a snapshot file, whatever stamp it
// carries. preCacheAll reads the outgoing Japanese snapshot
// through this before a reconversion overwrites it, to decide
// whether the existing translations can be carried over (see
// the translation splice section below); the language snapshots
// are read the same way when they are spliced.
const readSnapshotFileRaw_ = (fileName) => {
  try {
    const files = getArticleCacheFolder_().getFilesByName(fileName);
    if (!files.hasNext()) return null;
    const data = JSON.parse(files.next().getBlob().getDataAsString('UTF-8'));
    if (!data || !data.markdown || !Array.isArray(data.tags)) return null;
    return { id: data.id, title: data.title, markdown: data.markdown, tags: data.tags,
      ...(data.translationComplete === true ? { translationComplete: true } : {}) };
  } catch (e) {
    log_(`Drive article cache raw read failed (${fileName}): ${e.message}`);
    return null;
  }
};

export const readDriveArticleCacheRaw_ = (docId) => readSnapshotFileRaw_(`${docId}.json`);

export const readDriveArticleLangCacheRaw_ = (docId, lang) => readSnapshotFileRaw_(langSnapshotFileName_(docId, lang));

export const writeDriveArticleLangCache_ = (article, lang, complete = true) => {
  try {
    const sourceModified = DriveApp.getFileById(article.id).getLastUpdated().getTime();
    writeJsonFile_(langSnapshotFileName_(article.id, lang), JSON.stringify({ ...article, sourceModified, translationComplete: complete }));
  } catch (e) {
    log_(`Drive article cache write failed (${article.id}, ${lang}): ${e.message}`);
  }
};

export const writeDriveArticleCache_ = (article) => {
  try {
    const sourceModified = DriveApp.getFileById(article.id).getLastUpdated().getTime();
    const payload = JSON.stringify({ ...article, sourceModified });
    writeJsonFile_(`${article.id}.json`, payload);
    // Keep the snapshot index in step so preCacheAll can check
    // this article's freshness without downloading the snapshot
    // again. The index is a hint, never the source of truth, so
    // a failure here must not fail the snapshot write itself.
    try {
      const index = readSnapshotIndex_();
      index[article.id] = { sourceModified, title: article.title, tags: article.tags };
      writeSnapshotIndex_(index);
    } catch (e) { /* index refresh is best-effort */ }
  } catch (e) {
    log_(`Drive article cache write failed (${article.id}): ${e.message}`);
  }
};

/** -----------------------------
 *  Snapshot index: one small JSON file in the article-cache
 *  folder holding, per article, the stamp/title/tags the
 *  freshness check needs ({ [docId]: { sourceModified, title,
 *  tags } }). preCacheAll used to read every snapshot in full
 *  just to compare stamps — dozens of Drive downloads per run.
 *  With the index it reads this one small file instead, and
 *  only opens snapshots it actually has to serve or rebuild.
 *  The index is a hint, never the source of truth: a missing
 *  or stale entry falls back to reading the snapshot itself,
 *  and every snapshot write refreshes its entry.
 *  ----------------------------- */
export const SNAPSHOT_INDEX_FILE_NAME = 'index.json';

// Writes a JSON file kept in the article-cache folder, replacing
// the first copy found or creating the file when absent.
export const writeJsonFile_ = (fileName, payload) => {
  const folder = getArticleCacheFolder_();
  const files = folder.getFilesByName(fileName);
  if (files.hasNext()) {
    files.next().setContent(payload);
  } else {
    folder.createFile(fileName, payload, MimeType.PLAIN_TEXT);
  }
};

// Reads and parses a JSON file kept in the article-cache folder.
// Returns `fallback` when the file is missing, unreadable, or not
// a plain object.
export const readJsonFile_ = (fileName, fallback, logLabel) => {
  try {
    const files = getArticleCacheFolder_().getFilesByName(fileName);
    if (!files.hasNext()) return fallback;
    const data = JSON.parse(files.next().getBlob().getDataAsString('UTF-8'));
    if (!data || typeof data !== 'object' || Array.isArray(data)) return fallback;
    return data;
  } catch (e) {
    log_(`${logLabel} read failed: ${e.message}`);
    return fallback;
  }
};

export const readSnapshotIndex_ = () => readJsonFile_(SNAPSHOT_INDEX_FILE_NAME, {}, 'Snapshot index');

export const writeSnapshotIndex_ = (index) => {
  try {
    const payload = JSON.stringify(index);
    const folder = getArticleCacheFolder_();
    const files = folder.getFilesByName(SNAPSHOT_INDEX_FILE_NAME);
    let written = false;
    const seen = new Set();
    while (files.hasNext()) {
      const file = files.next();
      // Guard against iterators that hand back the same file
      // twice: each copy is handled exactly once.
      const key = typeof file.getId === 'function' ? file.getId() : file;
      if (seen.has(key)) break;
      seen.add(key);
      if (!written) {
        file.setContent(payload);
        written = true;
      } else if (typeof file.setTrashed === 'function') {
        // Duplicate index files appear when two executions create
        // the file before either can see the other's copy (Drive
        // name search is eventually consistent) — observed in
        // production on 2026-11-12, right after the index was
        // introduced. Keep exactly one copy so a later read never
        // picks a stale twin.
        file.setTrashed(true);
      }
    }
    if (!written) {
      folder.createFile(SNAPSHOT_INDEX_FILE_NAME, payload, MimeType.PLAIN_TEXT);
    }
  } catch (e) {
    log_(`Snapshot index write failed: ${e.message}`);
  }
};

/** -----------------------------
 *  Translation status: per article and language, whether the
 *  language snapshot in the article-cache folder was made from
 *  the current Japanese snapshot — the same fact the article
 *  read path acts on (a translation is served only while its
 *  sourceModified stamp still matches; see readSnapshotFile_).
 *  The status is computed from the snapshot files themselves,
 *  never from the language titles maps: those stamps are a
 *  separate record and have diverged from the snapshots before
 *  (a titles list claiming an article translated while the
 *  article itself served Japanese).
 *
 *  A full computation reads every snapshot in the cache folder,
 *  which takes minutes — far too slow to run per request (the
 *  /social dashboard calls this endpoint directly and waited
 *  ~3 minutes). The endpoint therefore serves a persisted
 *  snapshot of the result (translation-status.json in the cache
 *  folder, next to the snapshot index), mirrored into
 *  CacheService for serving. The endpoint recomputes only when
 *  the snapshot is missing or older than
 *  TRANSLATION_STATUS_SERVE_MS, so the served generatedAt can
 *  never drift without bound. Between recomputations,
 *  preCacheAll updates the snapshot incrementally for the
 *  articles it translated in that run only
 *  (refreshTranslationStatusForArticles_), so a finished
 *  translation stops showing as untranslated without a full
 *  rescan of every article.
 *  ----------------------------- */

// The sourceModified stamps of every snapshot file in the
// cache folder, collected in ONE pass over the folder and keyed
// by file name (duplicate files under one name do occur; see
// writeSnapshotIndex_ — every copy contributes its stamp).
// Files that cannot be read or parsed contribute nothing. The
// previous shape — one getFilesByName search per article and
// language — cost a Drive search per snapshot and took minutes
// over the whole folder; a single iteration is far cheaper.
export const collectSnapshotStamps_ = () => {
  const stampsByName = new Map();
  try {
    const files = getArticleCacheFolder_().getFiles();
    const seen = new Set();
    while (files.hasNext()) {
      const file = files.next();
      // Same duplicate-iterator guard as writeSnapshotIndex_:
      // each copy is handled exactly once.
      const key = typeof file.getId === 'function' ? file.getId() : file;
      if (seen.has(key)) break;
      seen.add(key);
      // Only article snapshots carry a stamp worth collecting.
      // The folder also holds segment caches, the titles/tags
      // maps, the index and this status snapshot itself; reading
      // and parsing those (22 segment files, ~0.5 MB in
      // production on 2026-12-15) is pure waste on every
      // recomputation.
      if (!/^[A-Za-z0-9_-]+(\.(en|zh))?\.json$/.test(file.getName())) continue;
      try {
        const data = JSON.parse(file.getBlob().getDataAsString('UTF-8'));
        if (data && typeof data.sourceModified === 'number') {
          const name = file.getName();
          if (!stampsByName.has(name)) stampsByName.set(name, []);
          stampsByName.get(name).push(data.sourceModified);
        }
      } catch (e) { /* an unreadable file proves nothing */ }
    }
  } catch (e) {
    log_(`Snapshot stamp collection failed: ${e.message}`);
  }
  return stampsByName;
};

// The stamp of the current Japanese snapshot of one article:
// the copy the snapshot index points at when duplicates exist
// (the index is written together with every snapshot write),
// otherwise the newest stamp on record. Null when the article
// has no Japanese snapshot at all.
export const canonicalJapaneseStamp_ = (docId, index, stampsByName) => {
  const stamps = stampsByName.get(`${docId}.json`) || [];
  if (!stamps.length) return null;
  const indexed = index && index[docId] ? index[docId].sourceModified : null;
  if (indexed != null && stamps.includes(indexed)) return indexed;
  return Math.max(...stamps);
};

// 'fresh' when a language snapshot made from the current
// Japanese snapshot exists, 'stale' when a language snapshot
// exists but was made from an older Japanese snapshot, and
// 'missing' when there is none.
export const langSnapshotStatus_ = (docId, lang, japaneseStamp, stampsByName) => {
  const stamps = stampsByName.get(langSnapshotFileName_(docId, lang)) || [];
  if (!stamps.length) return 'missing';
  return japaneseStamp != null && stamps.includes(japaneseStamp) ? 'fresh' : 'stale';
};

export const translationStatus_ = () => {
  const docs = listDocsSortedByTitle_(getConfig_().folderId);
  const index = readSnapshotIndex_();
  const stampsByName = collectSnapshotStamps_();
  const languages = {};
  ARTICLE_LANGS.forEach((lang) => { languages[lang] = { fresh: 0, stale: 0, missing: 0 }; });
  const articles = docs.map((d) => {
    const japaneseStamp = canonicalJapaneseStamp_(d.id, index, stampsByName);
    const entry = { id: d.id, title: d.title };
    for (const lang of ARTICLE_LANGS) {
      const status = langSnapshotStatus_(d.id, lang, japaneseStamp, stampsByName);
      entry[lang] = status;
      languages[lang][status] += 1;
    }
    return entry;
  });
  return {
    generatedAt: new Date().toISOString(),
    total: docs.length,
    languages,
    articles,
  };
};

export const TRANSLATION_STATUS_FILE_NAME = 'translation-status.json';
// CacheService copy of the served snapshot. Serving the Drive
// copy costs a getFilesByName search plus a blob read on every
// request (measured 4.0-7.5 s end to end on 2026-12-15, against
// ~3.2 s for the CacheService-backed titles endpoint); the
// payload is ~14 KB, well inside the cache size limit.
export const TRANSLATION_STATUS_CACHE_KEY = 'translation-status';
// The endpoint recomputes synchronously once the persisted
// snapshot is older than this, bounding its staleness even
// when no trigger refreshes it.
export const TRANSLATION_STATUS_SERVE_MS = 6 * 60 * 60 * 1000;

// The persisted status snapshot, or null when it is missing,
// unreadable, or not shaped like one.
export const readTranslationStatusSnapshot_ = () => {
  const data = readJsonFile_(TRANSLATION_STATUS_FILE_NAME, null, 'Translation status');
  if (!data || !Array.isArray(data.articles)) return null;
  if (Number.isNaN(Date.parse(data.generatedAt))) return null;
  return data;
};

const translationStatusAgeMs_ = (snapshot) => Date.now() - Date.parse(snapshot.generatedAt);

// Computes the status and persists it as the served snapshot.
// The persist is best-effort: a write failure is logged and the
// computed status is still returned.
const cacheTranslationStatus_ = (status) => {
  try {
    const payload = JSON.stringify(status);
    if (payload.length < CACHE_SIZE_LIMIT) {
      CacheService.getScriptCache().put(TRANSLATION_STATUS_CACHE_KEY, payload, CACHE_TTL);
    }
  } catch (e) { /* the Drive copy below is the durable one */ }
};

export const computeAndStoreTranslationStatus_ = () => {
  const status = translationStatus_();
  try {
    writeJsonFile_(TRANSLATION_STATUS_FILE_NAME, JSON.stringify(status));
  } catch (e) {
    log_(`Translation status write failed: ${e.message}`);
  }
  cacheTranslationStatus_(status);
  return status;
};

// The sourceModified stamps of one named snapshot file (every
// copy under that name), or [] when it does not exist.
const snapshotStampsByName_ = (fileName) => {
  const stamps = [];
  try {
    const files = getArticleCacheFolder_().getFilesByName(fileName);
    const seen = new Set();
    while (files.hasNext()) {
      const file = files.next();
      const key = typeof file.getId === 'function' ? file.getId() : file;
      if (seen.has(key)) break;
      seen.add(key);
      try {
        const data = JSON.parse(file.getBlob().getDataAsString('UTF-8'));
        if (data && typeof data.sourceModified === 'number') stamps.push(data.sourceModified);
      } catch (e) { /* an unreadable copy proves nothing */ }
    }
  } catch (e) { /* treated as absent */ }
  return stamps;
};

// Incremental refresh of the persisted status snapshot after a
// translation batch: only the articles translated in that run
// are touched. `translatedLangsById` maps article id -> the
// languages whose translation just landed (fresh by
// construction); every other article's entry is carried over
// as-is, and no other article's snapshot files are read. The
// one exception is a translated article with no entry yet
// (published since the snapshot was computed): its remaining
// language is resolved from its own snapshot files, still
// touching that article only.
//
// A missing snapshot, or one already older than the serve
// window, is left alone: the endpoint recomputes it in full
// on the next request, and stamping a partial update as
// current would only extend the staleness of every other
// entry by another serve window.
export const refreshTranslationStatusForArticles_ = (translatedLangsById, titlesById = {}) => {
  if (!translatedLangsById || !translatedLangsById.size) return null;
  const snapshot = readTranslationStatusSnapshot_();
  if (!snapshot || translationStatusAgeMs_(snapshot) > TRANSLATION_STATUS_SERVE_MS) return null;
  const articles = snapshot.articles.map((a) => ({ ...a }));
  const byId = new Map(articles.map((a) => [a.id, a]));
  for (const [id, langs] of translatedLangsById) {
    let entry = byId.get(id);
    if (!entry) {
      entry = { id, title: titlesById[id] || id };
      const japaneseStamps = snapshotStampsByName_(`${id}.json`);
      const japaneseStamp = japaneseStamps.length ? Math.max(...japaneseStamps) : null;
      for (const lang of ARTICLE_LANGS) {
        entry[lang] = langs.has(lang)
          ? 'fresh'
          : langSnapshotStatus_(id, lang, japaneseStamp,
            new Map([[langSnapshotFileName_(id, lang), snapshotStampsByName_(langSnapshotFileName_(id, lang))]]));
      }
      articles.unshift(entry);
      byId.set(id, entry);
      continue;
    }
    if (titlesById[id]) entry.title = titlesById[id];
    for (const lang of langs) entry[lang] = 'fresh';
  }
  const languages = {};
  ARTICLE_LANGS.forEach((lang) => { languages[lang] = { fresh: 0, stale: 0, missing: 0 }; });
  for (const article of articles) {
    for (const lang of ARTICLE_LANGS) {
      if (article[lang] in languages[lang]) languages[lang][article[lang]] += 1;
    }
  }
  const status = {
    generatedAt: new Date().toISOString(),
    total: articles.length,
    languages,
    articles,
  };
  try {
    writeJsonFile_(TRANSLATION_STATUS_FILE_NAME, JSON.stringify(status));
  } catch (e) {
    log_(`Translation status write failed: ${e.message}`);
  }
  cacheTranslationStatus_(status);
  console.log(`Translation status refreshed for ${translatedLangsById.size} article(s)`);
  return status;
};

// What the endpoint serves: the persisted snapshot while it is
// inside the serve window, a fresh computation otherwise.
export const translationStatusResponse_ = () => {
  try {
    const cached = CacheService.getScriptCache().get(TRANSLATION_STATUS_CACHE_KEY);
    if (cached) {
      const snapshot = JSON.parse(cached);
      if (snapshot && Array.isArray(snapshot.articles)
        && !Number.isNaN(Date.parse(snapshot.generatedAt))
        && translationStatusAgeMs_(snapshot) <= TRANSLATION_STATUS_SERVE_MS) return snapshot;
    }
  } catch (e) { /* fall through to the Drive copy */ }
  const snapshot = readTranslationStatusSnapshot_();
  if (snapshot && translationStatusAgeMs_(snapshot) <= TRANSLATION_STATUS_SERVE_MS) {
    cacheTranslationStatus_(snapshot);
    return snapshot;
  }
  return computeAndStoreTranslationStatus_();
};

/**
 * Persist a freshly converted article: always to the Drive
 * snapshot (any size), and to CacheService too when it fits.
 * Called by every request-time conversion, so the next read is
 * served from a store instead of converting again. Failures are
 * logged and swallowed — serving the article matters more.
 */
export const storeConvertedArticle_ = (article, cache) => {
  // Read the outgoing Japanese snapshot before the write below
  // replaces it: when this conversion changed only spliceable
  // lines, the existing translations are carried over and
  // re-stamped (see carryTranslationsOver_), exactly as
  // preCacheAll does for its own reconversions. Without this, a
  // read that lands between a Doc edit and the next preCacheAll
  // run advances the Japanese snapshot alone — preCacheAll then
  // sees the article as fresh and never splices — and the
  // translations stay stale until the backfill retranslates
  // them. A carry-over failure is logged and swallowed, like
  // the cache store below: serving the article matters more.
  const previous = readDriveArticleCacheRaw_(article.id);
  writeDriveArticleCache_(article);
  if (previous) {
    try {
      carryTranslationsOver_(article.id, previous, article,
        DriveApp.getFileById(article.id).getLastUpdated().getTime());
    } catch (e) {
      log_(`Translation carry-over failed (${article.id}): ${e.message}`);
    }
  }
  try {
    const payload = JSON.stringify(article);
    if (payload.length < CACHE_SIZE_LIMIT) {
      (cache || CacheService.getScriptCache()).put(article.id, payload, CACHE_TTL);
    }
  } catch (e) {
    log_(`Cache store failed (${article.id}): ${e.message}`);
  }
};

// Convert only after the caller has resolved an article in the folder
// and exhausted its caches. Authorization and lookup stay with the caller.
const convertAndStoreArticle_ = (id, title, cache) => {
  const article = convertArticle_(id, title);
  if (article.staleSnapshot) {
    // Serve the previous snapshot without storing it back:
    // storing would stamp stale text with the Doc's current
    // modified time and shadow every later edit.
    const { staleSnapshot, ...served } = article;
    return served;
  }
  storeConvertedArticle_(article, cache);
  return article;
};

/**
 * Remove snapshot files whose source Doc is no longer in the
 * article folder (deleted or moved away), so the cache folder
 * only ever holds live articles. tags.json, the snapshot index,
 * the OGP dispatch record, the translated-title maps and the
 * translation-status snapshot live in the same folder but are
 * not article snapshots and are always kept; translated
 * snapshots belong to their article.
 */
export const pruneOrphanSnapshots_ = (liveIds, deadline = 0) => {
  try {
    const folder = getArticleCacheFolder_();
    if (typeof folder.getFiles !== 'function') return;
    const live = new Set(liveIds);
    const keep = new Set([
      TAGS_FILE_NAME, SNAPSHOT_INDEX_FILE_NAME, OGP_DISPATCH_FILE_NAME,
      TITLES_LANG_FILE_NAMES.en, TITLES_LANG_FILE_NAMES.zh,
      TRANSLATION_STATUS_FILE_NAME,
    ]);
    const files = folder.getFiles();
    while (files.hasNext()) {
      if (deadline && Date.now() > deadline) {
        log_('Snapshot prune deferred to next run (overall deadline)');
        return;
      }
      const file = files.next();
      const name = file.getName();
      if (keep.has(name) || !name.endsWith('.json')) continue;
      // A translated snapshot (<id>.en.json / <id>.zh.json) and
      // its fragment cache (<id>.en.segments.json) belong to
      // their article just like the Japanese snapshot does.
      let base = name.slice(0, -'.json'.length);
      if (base.endsWith('.segments')) base = base.slice(0, -'.segments'.length);
      for (const lang of ARTICLE_LANGS) {
        if (base.endsWith(`.${lang}`)) {
          base = base.slice(0, -lang.length - 1);
          break;
        }
      }
      if (!live.has(base)) file.setTrashed(true);
    }
  } catch (e) {
    log_(`Snapshot prune failed: ${e.message}`);
  }
};

/**
 * Orphan images: every conversion exports inline images into the
 * images folder under a content-hash name, so an edited or
 * removed image leaves its previous export behind, anyone-with-
 * link forever. Trash exports no snapshot references, once they
 * are a day old (the grace covers a conversion whose snapshot
 * has not landed yet). Runs from preCacheAll, throttled to once
 * per ORPHAN_IMAGE_PRUNE_INTERVAL_MS so an orphan is gone well
 * within 24 hours without scanning every snapshot each run.
 * Aborts without trashing anything when the reference scan
 * finds no snapshots or no references — that means the scan
 * broke, not that every image is an orphan.
 */
export const ORPHAN_IMAGE_MIN_AGE_MS = 24 * 60 * 60 * 1000;
export const ORPHAN_IMAGE_PRUNE_INTERVAL_MS = 6 * 60 * 60 * 1000;
export const ORPHAN_IMAGE_PRUNE_LIMIT = 100;

export const referencedImageIds_ = (deadline = 0) => {
  const ids = new Set();
  let snapshots = 0;
  const files = getArticleCacheFolder_().getFiles();
  while (files.hasNext()) {
    // An incomplete scan must trash nothing: report it as such
    // and let the caller retry on a later run.
    if (deadline && Date.now() > deadline) return { ids, snapshots, complete: false };
    const file = files.next();
    if (!file.getName().endsWith('.json')) continue;
    let data;
    try {
      data = JSON.parse(file.getBlob().getDataAsString('UTF-8'));
    } catch (e) {
      continue;
    }
    if (!data || typeof data.markdown !== 'string') continue;
    snapshots++;
    for (const match of data.markdown.matchAll(/lh3\.googleusercontent\.com\/d\/([\w-]+)/g)) {
      ids.add(match[1]);
    }
  }
  return { ids, snapshots, complete: true };
};

export const pruneOrphanImages_ = (now = Date.now(), deadline = 0) => {
  try {
    const props = PropertiesService.getScriptProperties();
    const lastAt = Number(props.getProperty('ORPHAN_IMAGE_PRUNE_LAST_AT') || 0);
    if (now - lastAt < ORPHAN_IMAGE_PRUNE_INTERVAL_MS) return 0;
    const { ids, snapshots, complete } = referencedImageIds_(deadline);
    if (!complete) {
      // Do not stamp ORPHAN_IMAGE_PRUNE_LAST_AT: the next run
      // retries instead of waiting out the throttle interval.
      log_('Orphan image prune deferred to next run (overall deadline)');
      return 0;
    }
    if (!snapshots || !ids.size) {
      log_(`Orphan image prune skipped: ${snapshots} snapshots, ${ids.size} references`);
      return 0;
    }
    let trashed = 0;
    const files = getImageFolder_().getFiles();
    while (files.hasNext() && trashed < ORPHAN_IMAGE_PRUNE_LIMIT) {
      if (deadline && Date.now() > deadline) {
        log_('Orphan image prune deferred to next run (overall deadline)');
        return trashed;
      }
      const file = files.next();
      if (ids.has(file.getId())) continue;
      if (now - file.getDateCreated().getTime() < ORPHAN_IMAGE_MIN_AGE_MS) continue;
      file.setTrashed(true);
      trashed++;
    }
    props.setProperty('ORPHAN_IMAGE_PRUNE_LAST_AT', String(now));
    if (trashed) log_(`Orphan images trashed: ${trashed}`);
    return trashed;
  } catch (e) {
    log_(`Orphan image prune failed: ${e.message}`);
    return 0;
  }
};

/** -----------------------------
 *  Drive-backed copy of the complete tags map. The map normally
 *  lives only in CacheService (TTL CACHE_TTL), and while it is gone
 *  a titles request resolves most ids to no tags — tag pages then
 *  lose articles until the next preCacheAll. Keeping the last
 *  complete map in the article-cache folder lets getTagsMap_ serve
 *  (and re-warm the cache from) the persistent copy instead. The
 *  map is small (one entry per article), so a single JSON file in
 *  the same folder as the article cache is enough; preCacheAll
 *  rewrites it whenever it rebuilds the map.
 *  ----------------------------- */
export const TAGS_FILE_NAME = 'tags.json';

export const readDriveTagsMap_ = () => readJsonFile_(TAGS_FILE_NAME, null, 'Drive tags map');

export const writeDriveTagsMap_ = (tags) => {
  try {
    writeJsonFile_(TAGS_FILE_NAME, JSON.stringify(tags));
  } catch (e) {
    log_(`Drive tags map write failed: ${e.message}`);
  }
};

/** -----------------------------
 *  Article translation (en / zh): articles are served in English
 *  or Simplified Chinese through the same endpoints, selected
 *  with a `lang` request parameter (`en` / `zh`; anything else —
 *  including `ja` and a missing parameter — is the Japanese
 *  behaviour, unchanged). Translation uses the built-in
 *  LanguageApp, so there are no external services, keys or
 *  properties to configure.
 *
 *  Translated articles are stored as snapshots beside the
 *  Japanese ones (see readDriveArticleLangCache_) and follow the
 *  same freshness rule, so a translation is only ever produced
 *  from a current Japanese article: when an article is
 *  (re)converted, preCacheAll refreshes its translations too, and
 *  a language read that finds no fresh translation makes one on
 *  demand from the fresh Japanese article. A failed translation
 *  never overwrites an existing snapshot — the previous one is
 *  kept and the next cycle retries.
 *
 *  The titles endpoint cannot translate per request, so the
 *  translated titles live in small per-language maps in the
 *  article-cache folder (titles-en.json / titles-zh.json), each
 *  entry stamped with the source Doc's modified time:
 *  { [docId]: { title, sourceModified } }. The stamps double as
 *  the freshness record preCacheAll checks before re-translating
 *  an article it did not convert itself.
 *  ----------------------------- */
export const TITLES_LANG_FILE_NAMES = { en: 'titles-en.json', zh: 'titles-zh.json' };
// Per-call character budget for LanguageApp: calls are batched
// across prose fragments, and longer articles are chunked, so no
// single call carries a whole article.
export const TRANSLATE_CHUNK_CHARS = 4000;

// Per-article limit on extra calls after a batch loses its boundaries.
// Exhaustion aborts the translation, so a partly translated body cannot be
// written to the language snapshot or stamped as up to date.
export const TRANSLATE_RETRY_BUDGET = 50;

// The `lang` request parameter: only the exact values 'en' and
// 'zh' select a translation; everything else is Japanese.
export const articleLangOf_ = (value) => (value === 'en' || value === 'zh' ? value : null);

export const readLangTitles_ = (lang) => readJsonFile_(TITLES_LANG_FILE_NAMES[lang], {}, 'Translated titles');

export const writeLangTitles_ = (lang, entries) => {
  try {
    writeJsonFile_(TITLES_LANG_FILE_NAMES[lang], JSON.stringify(entries));
  } catch (e) {
    log_(`Translated titles write failed (${lang}): ${e.message}`);
  }
};

// A title fixed by hand for one article and language, from the
// PINNED_TITLES_JSON script property:
// { [docId]: { en: '...', zh: '...' } }. Machine translation of
// a short title is not stable across runs — the belongings list
// came back as both "Packing List" and "Belongings List" — and
// every full retranslation would roll the dice again, so a
// pinned title wins over whatever the translator returns at
// every place a language title is written (the snapshot's title
// and the titles-map stamp alike). Absent or malformed JSON
// simply means no pins. Japanese titles are never pinned: the
// helper is only consulted for the en/zh writes.
export const PINNED_TITLES_PROPERTY = 'PINNED_TITLES_JSON';

export const pinnedTitle_ = (id, lang) => {
  try {
    const pins = JSON.parse(scriptProperty_(PINNED_TITLES_PROPERTY) || '{}');
    const title = pins && pins[id] ? pins[id][lang] : null;
    return typeof title === 'string' && title ? title : null;
  } catch (e) {
    return null;
  }
};

// Record one translated title in its language's map, reading the
// map fresh and writing it straight back. A completed translation
// is durable the moment it exists, and entries recorded by
// another writer since the caller's own copy was read survive.
// A pinned title replaces the recorded one (the stamp is kept).
export const recordLangTitle_ = (lang, id, entry) => {
  const pinned = pinnedTitle_(id, lang);
  const entries = readLangTitles_(lang);
  entries[id] = pinned ? { ...entry, title: pinned } : entry;
  writeLangTitles_(lang, entries);
};

// The { docId: translatedTitle } view of a language's titles map,
// for the titles response.
export const langTitlesMap_ = (lang) => {
  const entries = readLangTitles_(lang);
  const map = {};
  Object.keys(entries).forEach((id) => {
    const entry = entries[id];
    if (entry && typeof entry.title === 'string' && entry.title) map[id] = entry.title;
  });
  return map;
};

// Titles for a `?o=titles&lang=` response: the translated title
// where one is on record, the Japanese title everywhere else.
export const translatedTitlesFor_ = (ids, titles, lang) => {
  const translated = langTitlesMap_(lang);
  const merged = {};
  ids.forEach((id) => { merged[id] = translated[id] || titles[id]; });
  return merged;
};

/** -----------------------------
 *  Translation quota guard
 *  -----------------------------
 *  The LanguageApp daily quota is account-wide and resets at
 *  midnight Pacific Time. Once a call reports it exhausted,
 *  every further call that day is wasted work — and bursts of
 *  retries are how the quota gets burned in the first place —
 *  so the Pacific date of the first exhaustion report is kept
 *  in a script property and translation stops until the date
 *  rolls over. The gate sits in translateArticle_, the one
 *  entry every translation (batch or on-demand) goes through;
 *  the marking sits in translateCall_, the one place that
 *  talks to LanguageApp.
 */
export const TRANSLATE_QUOTA_DATE_PROPERTY = 'TRANSLATE_QUOTA_EXHAUSTED_DATE';

export const translateQuotaDay_ = () => Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM-dd');

// Only the daily-quota wording counts. The short-term rate
// limit ("...too many times in a short time...") must not trip
// the day-long guard: on 2026-12-08 a huge article's
// retranslation hit that limit and blocked every translation
// until the Pacific date rolled over.
export const isTranslateQuotaError_ = (e) => /too many times for one day/i.test(String((e && e.message) || e || ''));

export const translateQuotaBlocked_ = () => scriptProperty_(TRANSLATE_QUOTA_DATE_PROPERTY) === translateQuotaDay_();

export const markTranslateQuotaExhausted_ = () => {
  try {
    PropertiesService.getScriptProperties()
      .setProperty(TRANSLATE_QUOTA_DATE_PROPERTY, translateQuotaDay_());
  } catch (e) { /* best-effort: the in-run guards still stop this run */ }
};

const QUOTA_BLOCKED_MESSAGE = 'LanguageApp daily quota already exhausted today; translation skipped';

// A failure that means "stop translating", whether it is the
// quota error itself or the gate's refusal after it tripped.
export const isTranslateQuotaStop_ = (e) => isTranslateQuotaError_(e)
  || String((e && e.message) || e || '') === QUOTA_BLOCKED_MESSAGE;

// A failed article translation cools down for six hours before
// the batch retries it. Without this, one huge article that
// keeps failing (short-term rate limit, retry budget) is
// retried every ten minutes and burns the daily quota that
// new articles need (2026-12-09: the belongings list failed
// 56 times in one Pacific day). The map is keyed by
// article id and language, valued by the failure epoch ms.
export const TRANSLATE_FAIL_COOLDOWN_PROPERTY = 'TRANSLATE_FAIL_COOLDOWN';
export const TRANSLATE_FAIL_COOLDOWN_MS = 6 * 60 * 60 * 1000;

export const translateCooldowns_ = () => {
  try {
    return JSON.parse(scriptProperty_(TRANSLATE_FAIL_COOLDOWN_PROPERTY) || '{}');
  } catch (e) {
    return {};
  }
};

export const translateCoolingDown_ = (id, lang, now = Date.now()) => {
  const at = translateCooldowns_()[`${id}:${lang}`];
  return typeof at === 'number' && now - at < TRANSLATE_FAIL_COOLDOWN_MS;
};

export const markTranslateFailed_ = (id, lang, now = Date.now()) => {
  try {
    const map = translateCooldowns_();
    map[`${id}:${lang}`] = now;
    PropertiesService.getScriptProperties()
      .setProperty(TRANSLATE_FAIL_COOLDOWN_PROPERTY, JSON.stringify(map));
  } catch (e) { /* best-effort */ }
};

const translateCall_ = (text, target) => {
  let result;
  try {
    result = LanguageApp.translate(text, 'ja', target);
  } catch (e) {
    if (isTranslateQuotaError_(e)) markTranslateQuotaExhausted_();
    throw e;
  }
  if (typeof result !== 'string' || (text.trim() && !result.trim())) {
    throw new Error('LanguageApp returned an empty translation');
  }
  return result;
};

// The optional deadline (epoch ms) bounds a whole article
// translation: once it passes, the next call refuses with
// 'Translation deadline exceeded' and the caller keeps the
// previous snapshot, so a batch job translating many articles
// can stop one huge article from consuming its entire budget.
// Callers without a budget (on-demand reads) pass none.
export const translateText_ = (text, target, deadline) => {
  if (!text) return text;
  if (deadline && Date.now() > deadline) throw new Error('Translation deadline exceeded');
  return translateCall_(String(text), target);
};

/** -----------------------------
 *  Differential translation: a per-article, per-language
 *  fragment cache (<id>.<lang>.segments.json in the
 *  article-cache folder) maps fragmentKey_(japanese fragment)
 *  to its translation. Regeneration-heavy articles (the
 *  belongings list is rebuilt daily at ~280k characters, the
 *  reel map is ~55k) change only a few fragments per cycle;
 *  retranslating the whole body each time burned the daily
 *  LanguageApp quota and looped through failure cooldowns
 *  (2026-12-11/12). With the cache, only changed fragments
 *  reach LanguageApp, and a failed attempt still keeps the
 *  fragments it finished, so retries converge instead of
 *  starting over.
 *  ----------------------------- */
export const segmentCacheFileName_ = (docId, lang) => `${docId}.${lang}.segments.json`;

export const readSegmentCache_ = (docId, lang) => {
  const data = readJsonFile_(segmentCacheFileName_(docId, lang), {}, 'Segment cache');
  const cache = {};
  Object.keys(data).forEach((key) => {
    if (typeof data[key] === 'string' && data[key]) cache[key] = data[key];
  });
  return cache;
};

export const writeSegmentCache_ = (docId, lang, cache) => {
  try {
    writeJsonFile_(segmentCacheFileName_(docId, lang), JSON.stringify(cache));
  } catch (e) {
    log_(`Segment cache write failed (${docId}, ${lang}): ${e.message}`);
  }
};

// Seed the fragment cache from an existing translation: when
// the old Japanese markdown and its translation segment into
// the same shape (same count, same prose/protected pattern,
// identical protected text), each prose fragment pairs with
// its translation positionally. Any mismatch seeds nothing —
// a wrong pairing would serve stale text as fresh. Fragments
// longer than one LanguageApp call are skipped: they were
// translated in pieces that cannot be re-split. Returns how
// many entries were added or changed.
export const seedSegmentCache_ = (docId, lang, japaneseMarkdown, translatedMarkdown) => {
  const ja = splitMarkdownSegments_(japaneseMarkdown);
  const tr = splitMarkdownSegments_(translatedMarkdown);
  if (ja.length !== tr.length) return 0;
  const seeded = {};
  for (let i = 0; i < ja.length; i += 1) {
    if (ja[i].prose !== tr[i].prose) return 0;
    if (!ja[i].prose) {
      if (ja[i].text !== tr[i].text) return 0;
      continue;
    }
    if (ja[i].text.length > TRANSLATE_CHUNK_CHARS) continue;
    if (!/[\p{L}]/u.test(ja[i].text) || !tr[i].text) continue;
    seeded[fragmentKey_(ja[i].text)] = tr[i].text;
  }
  if (!Object.keys(seeded).length) return 0;
  const cache = readSegmentCache_(docId, lang);
  let changed = 0;
  Object.keys(seeded).forEach((key) => {
    if (cache[key] !== seeded[key]) {
      cache[key] = seeded[key];
      changed += 1;
    }
  });
  if (changed) writeSegmentCache_(docId, lang, cache);
  return changed;
};

/**
 * Translate a markdown document from Japanese to `target` (a
 * LanguageApp target code). Prose fragments are batched into
 * LanguageApp calls of at most TRANSLATE_CHUNK_CHARS, joined by
 * numbered private-use delimiters and split back on them; only a
 * batch whose delimiters do not survive the round trip falls
 * back to fragment-by-fragment calls, which share
 * TRANSLATE_RETRY_BUDGET per article. (The delimiters used to be
 * the retry path behind a newline join, but the provider
 * collapses newlines so often that ordinary articles exhausted
 * the retry budget on 2026-12-11 and discarded all progress.)
 * Throws on any translation failure — callers keep
 * the previous snapshot in that case. An optional deadline
 * (epoch ms) aborts the translation between batches the same
 * way, so a batch caller stays inside its time budget.
 */
export const translateMarkdown_ = (markdown, target, deadline, cacheCtx) => {
  const segments = splitMarkdownSegments_(markdown);
  const units = [];
  segments.forEach((seg, i) => {
    if (!seg.prose) return;
    splitLongText_(seg.text, TRANSLATE_CHUNK_CHARS).forEach((piece) => units.push({ seg: i, text: piece }));
  });
  const results = new Array(units.length);
  // Differential translation: cacheCtx.cache maps a fragment key
  // (see fragmentKey_) to its existing translation. Hits never
  // reach LanguageApp; misses are recorded into the cache as
  // they land and cacheCtx.onProgress persists it after every
  // batch, so a failure (quota, rate limit, deadline) keeps the
  // fragments already translated and the next attempt only pays
  // for the rest. Identical fragments in one article share one
  // translation. cacheCtx.stats, when given, collects
  // { reused, translated } unique-fragment counts, and
  // cacheCtx.usedKeys every key the current article needs (the
  // caller prunes the cache to those after a full success).
  const cache = cacheCtx && cacheCtx.cache ? cacheCtx.cache : null;
  const stats = cacheCtx && cacheCtx.stats ? cacheCtx.stats : null;
  const record = (k, text) => {
    results[k] = text;
    if (cache && /[\p{L}]/u.test(units[k].text)) cache[fragmentKey_(units[k].text)] = text;
  };
  let batch = [];
  let batchLen = 0;
  let retriesLeft = TRANSLATE_RETRY_BUDGET;
  const call = (text, retry = false) => {
    if (deadline && Date.now() > deadline) throw new Error('Translation deadline exceeded');
    if (retry) {
      if (retriesLeft === 0) throw new Error('Translation retry budget exceeded');
      retriesLeft -= 1;
    }
    return translateCall_(text, target);
  };

  // Number-checked delimiters are the primary batch format: only
  // accept the response when every boundary comes back intact
  // and in order. When they do not survive (or a fragment already
  // contains the delimiter characters), fall back to one call
  // per fragment, charged against the retry budget.
  const flush = () => {
    if (!batch.length) return;
    const group = batch;
    batch = [];
    batchLen = 0;
    try {
      if (group.length === 1) {
        record(group[0], call(units[group[0]].text));
        return;
      }
      if (group.every(k => !/[\uE000\uE001]/u.test(units[k].text))) {
        const marked = group.map((k, j) => (j ? `\uE000${j}\uE001` : '') + units[k].text).join('');
        const parts = call(marked).split(/\uE000(\d+)\uE001/u);
        const intact = parts.length === group.length * 2 - 1
          && parts.every((part, j) => (j % 2
            ? part === String((j + 1) / 2)
            : Boolean(part.trim()) && !/[\uE000\uE001]/u.test(part)));
        if (intact) {
          group.forEach((k, j) => record(k, parts[j * 2]));
          return;
        }
      }
      group.forEach(k => record(k, call(units[k].text, true)));
    } finally {
      // Persist whatever landed, even when the batch failed
      // part-way: the retry resumes from the cache instead of
      // retranslating (and re-burning quota on) these fragments.
      if (cacheCtx && cacheCtx.onProgress) cacheCtx.onProgress();
    }
  };
  const seenKeys = new Map();
  units.forEach((u, k) => {
    // Fragments without letters (numbers, punctuation) need no
    // translation and pass through as they are.
    if (!/[\p{L}]/u.test(u.text)) {
      results[k] = u.text;
      return;
    }
    const key = fragmentKey_(u.text);
    if (cacheCtx && cacheCtx.usedKeys) cacheCtx.usedKeys.add(key);
    if (cache && seenKeys.has(key)) {
      // Same fragment again: filled from the first occurrence
      // once the batches land (see below).
      u.duplicateOf = seenKeys.get(key);
      return;
    }
    seenKeys.set(key, k);
    if (cache && typeof cache[key] === 'string' && cache[key]) {
      results[k] = cache[key];
      if (stats) stats.reused += 1;
      return;
    }
    if (stats) stats.translated += 1;
    const need = u.text.length + (batch.length ? String(batch.length).length + 2 : 0);
    if (batch.length && batchLen + need > TRANSLATE_CHUNK_CHARS) flush();
    batch.push(k);
    batchLen += need;
  });
  flush();
  units.forEach((u, k) => {
    if (u.duplicateOf !== undefined) results[k] = results[u.duplicateOf];
  });
  const translatedBySeg = new Map();
  units.forEach((u, k) => {
    translatedBySeg.set(u.seg, (translatedBySeg.get(u.seg) || '') + results[k]);
  });
  return segments.map((seg, i) => (seg.prose ? (translatedBySeg.get(i) ?? seg.text) : seg.text)).join('');
};

export const translateArticle_ = (article, lang, deadline) => {
  if (translateQuotaBlocked_()) throw new Error(QUOTA_BLOCKED_MESSAGE);
  const target = LANG_TARGETS[lang];
  const cache = readSegmentCache_(article.id, lang);
  const stats = { reused: 0, translated: 0 };
  const usedKeys = new Set();
  const cacheCtx = {
    cache,
    stats,
    usedKeys,
    onProgress: () => writeSegmentCache_(article.id, lang, cache),
  };
  // A pinned title is used verbatim and never reaches
  // LanguageApp at all. An unpinned title rides the fragment
  // cache like any other fragment, so an unchanged title is
  // not retranslated (and cannot drift) on every cycle.
  let title = pinnedTitle_(article.id, lang);
  if (!title) {
    const titleKey = fragmentKey_(article.title);
    usedKeys.add(titleKey);
    if (typeof cache[titleKey] === 'string' && cache[titleKey]) {
      title = cache[titleKey];
      stats.reused += 1;
    } else {
      title = translateText_(article.title, target, deadline);
      cache[titleKey] = title;
      stats.translated += 1;
      cacheCtx.onProgress();
    }
  }
  const markdown = translateMarkdown_(article.markdown, target, deadline, cacheCtx);
  // Full success: prune the cache to the fragments the current
  // article uses, so it stays bounded by the article's size
  // instead of accumulating every past wording.
  const pruned = {};
  usedKeys.forEach((key) => {
    if (typeof cache[key] === 'string' && cache[key]) pruned[key] = cache[key];
  });
  writeSegmentCache_(article.id, lang, pruned);
  console.log(`Translation fragments reused ${stats.reused}, translated ${stats.translated} (${lang})`);
  return { id: article.id, title, markdown, tags: article.tags };
};

/**
 * Translate a Japanese article into `lang`, store the language
 * snapshot, and record the translated title in the language's
 * titles map. Throws when translation fails (nothing is stored
 * then, so a previous snapshot survives).
 */
export const storeTranslatedArticle_ = (article, lang) => {
  const translated = translateArticle_(article, lang);
  writeDriveArticleLangCache_(translated, lang);
  recordLangTitle_(lang, article.id, {
    title: translated.title,
    sourceModified: DriveApp.getFileById(article.id).getLastUpdated().getTime(),
  });
  return translated;
};

// Carry the existing translations of one article over a
// reconversion: when every line the reconversion changed is
// spliceable (see spliceableDiffIndices_), each stale language
// snapshot gets the changed lines from the new Japanese
// markdown and is re-stamped with `modifiedTime` (the source
// Doc's current modified time), through the same bookkeeping
// as a landed translation. A changed article title, or any
// prose change, carries nothing: the translations stay stale
// and are retranslated as before. Returns the languages that
// were carried over, as { lang, title } entries. Shared by
// preCacheAll's reconversion and by every request-time
// conversion (storeConvertedArticle_): whichever path replaces
// the Japanese snapshot first, the translations follow it, so
// they can never be stranded by the ordering of reads against
// the periodic run.
export const carryTranslationsOver_ = (id, previous, article, modifiedTime) => {
  if (!previous) return [];
  const indices = previous.title === article.title
    ? spliceableDiffIndices_(previous.markdown, article.markdown)
    : null;
  const carried = [];
  for (const lang of ARTICLE_LANGS) {
    const recorded = readLangTitles_(lang)[id];
    if (recorded && modifiedTime != null && recorded.sourceModified === modifiedTime) continue;
    const old = readDriveArticleLangCacheRaw_(id, lang);
    if (!old) continue;
    // Even when the change is not spliceable, the outgoing
    // Japanese/translation pair seeds the fragment cache, so
    // the retranslation that follows only pays for the
    // fragments that actually changed (differential
    // translation). Seeding is alignment-checked and writes
    // only when it adds entries.
    seedSegmentCache_(id, lang, previous.markdown, old.markdown);
    if (!indices) continue;
    const title = pinnedTitle_(id, lang)
      || (typeof old.title === 'string' && old.title)
      || (recorded && recorded.title);
    if (!title) continue;
    const markdown = applyLineSplice_(old.markdown, article.markdown, indices);
    if (markdown == null) continue;
    writeDriveArticleLangCache_({ id, title, markdown, tags: article.tags }, lang, old.translationComplete === true);
    recordLangTitle_(lang, id, { title, sourceModified: modifiedTime });
    carried.push({ lang, title });
  }
  return carried;
};

// The current Japanese article for the language read path: the
// CacheService payload when usable, then the Drive snapshot,
// then a fresh conversion (stored like any request-time
// conversion). The Japanese doGet path keeps its own flow; this
// helper only serves translations, so the Japanese responses are
// untouched.
const getJapaneseArticle_ = (docId, info, cache) => {
  const cachedDoc = cache.get(docId);
  if (cachedDoc) {
    try {
      const parsed = JSON.parse(cachedDoc);
      if (parsed && Array.isArray(parsed.tags)) return parsed;
    } catch (e) { /* convert below */ }
  }
  const driveCached = readDriveArticleCache_(docId);
  if (driveCached) {
    warmArticleCache_(cache, docId, driveCached);
    return driveCached;
  }
  return convertAndStoreArticle_(docId, info.title, cache);
};

/**
 * An article in language `lang`: the fresh language snapshot
 * when one exists, otherwise a translation of the current
 * Japanese article, made and stored on the spot. A translation
 * failure shows a confirmed complete previous translation, or marks
 * the Japanese fallback as pending. Neither fallback is cached here.
 */
export const getArticleForLang_ = (docId, info, lang, cache) => {
  // Language payloads live under their own cache key: the
  // Japanese entries are keyed by document id alone and must
  // never serve a language request (see doGet).
  const langKey = `${docId}:${lang}`;
  const cachedLang = cache.get(langKey);
  if (cachedLang) {
    try {
      const parsed = JSON.parse(cachedLang);
      if (parsed && Array.isArray(parsed.tags)) {
        log_(`Document (ID:${docId}) retrieved from cache (${lang})`);
        return parsed;
      }
    } catch (e) { /* regenerate below */ }
  }
  const langCached = readDriveArticleLangCache_(docId, lang);
  if (langCached) {
    log_(`Document (ID:${docId}) retrieved from Drive cache (${lang})`);
    warmArticleCache_(cache, langKey, langCached);
    return langCached;
  }
  const article = getJapaneseArticle_(docId, info, cache);
  try {
    const translated = storeTranslatedArticle_(article, lang);
    warmArticleCache_(cache, langKey, translated);
    return translated;
  } catch (e) {
    log_(`Document (ID:${docId}) translation failed (${lang}): ${e.message}`);
    const previous = readDriveArticleLangCacheRaw_(docId, lang);
    // Old snapshots without a completeness marker may have been made
    // before partial translations were rejected. They are not eligible
    // for the stale fallback (fresh snapshots are unchanged).
    if (previous?.id === docId && previous.title && previous.translationComplete) {
      const { translationComplete, ...content } = previous;
      return { ...content, translationStatus: 'stale' };
    }
    return { ...article, translationStatus: 'pending' };
  }
};

/** -----------------------------
 *  OGP generation dispatch: per-article shells and OGP images
 *  are generated by the blog repository's Node CI workflow, so a
 *  newly published article has neither until that workflow runs.
 *  preCacheAll already sees the folder's article set on every
 *  run, so it also watches for newcomers: the ids it has seen
 *  are kept in a small record file in the article-cache folder,
 *  and when new ids appear it dispatches the workflow once.
 *
 *  The record is the safety: the first run only seeds it (the
 *  articles that already exist never trigger a dispatch), and
 *  every run advances it to the current set before any dispatch
 *  is attempted, so a failed dispatch — or enabling the token
 *  later — never fires for articles that are already known.
 *
 *  Dispatching needs the GITHUB_DISPATCH_TOKEN script property
 *  (a token that can start workflows on the blog repository).
 *  Without it nothing is dispatched and only the record is kept;
 *  that is the intended state for the staging project, which
 *  watches the drafts folder and must never trigger generation.
 *  ----------------------------- */
export const OGP_DISPATCH_FILE_NAME = 'ogp-dispatch.json';
export const OGP_DISPATCH_URL = 'https://api.github.com/repos/freddiefujiwara/blog/actions/workflows/node.js.yml/dispatches';

export const readOgpDispatchRecord_ = () => readJsonFile_(OGP_DISPATCH_FILE_NAME, null, 'OGP dispatch record');

export const writeOgpDispatchRecord_ = (ids) => {
  try {
    writeJsonFile_(OGP_DISPATCH_FILE_NAME, JSON.stringify({ ids }));
  } catch (e) {
    log_(`OGP dispatch record write failed: ${e.message}`);
  }
};

export const dispatchOgpGenerationForNewArticles_ = (currentIds, updatedIds = []) => {
  const record = readOgpDispatchRecord_();
  const knownIds = record && Array.isArray(record.ids) ? record.ids : null;
  if (knownIds === null) {
    // First run (or an unreadable record): seed the record with
    // the articles that already exist and dispatch nothing.
    writeOgpDispatchRecord_(currentIds);
    return;
  }
  const known = new Set(knownIds);
  const newIds = currentIds.filter((id) => !known.has(id));
  writeOgpDispatchRecord_(currentIds);
  // Updated articles ride the same dispatch: their shells embed
  // the body, so a reconversion means the static page is stale
  // until regenerated. Pinned machine-regenerated articles are
  // filtered out by the caller.
  const changedIds = [...new Set([...newIds, ...updatedIds])];
  if (!changedIds.length) return;
  const token = scriptProperty_('GITHUB_DISPATCH_TOKEN');
  if (!token) {
    console.log(`OGP dispatch skipped (GITHUB_DISPATCH_TOKEN unset): ${changedIds.length} changed article(s)`);
    return;
  }
  const res = meteredFetch_(OGP_DISPATCH_URL, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: 'application/vnd.github+json',
    },
    payload: JSON.stringify({ ref: 'main' }),
    muteHttpExceptions: true,
  });
  console.log(`OGP generation dispatched for ${changedIds.length} changed article(s): HTTP ${res.getResponseCode()}`);
};

/** -----------------------------
 *  Article tags: an article Doc carries a marker paragraph such as
 *  [[タグ：運営、技術]] (usually the first paragraph). Conversion
 *  extracts the tags into the article payload and drops the marker
 *  paragraph from the markdown, and the list/titles responses expose
 *  a complete { articleId: [tags] } map. The map is warmed by
 *  preCacheAll into CacheService under TAGS_CACHE_KEY, alongside the
 *  '0' list and 'titles' entries; request handlers only rebuild it
 *  (without writing it back, like the list itself) when it is cold.
 *  ----------------------------- */
export const TAGS_CACHE_KEY = 'tags';
export const TAGS_RESOLVE_BUDGET_MS = 20000;

/**
 * Parse a tag marker paragraph's text. Returns the tag array for a
 * marker (possibly empty), or null when the text is not a marker.
 * Accepts a full- or half-width colon and 、 ， , ／ / separators.
 */
export const parseTagMarker_ = (text) => {
  if (typeof text !== 'string') return null;
  const m = text.trim().match(/^\[\[タグ\s*[:：]\s*([^\]]+?)\s*\]\]$/);
  if (!m) return null;
  const tags = m[1].split(/[、，,／/]/).map((s) => s.trim()).filter(Boolean);
  return [...new Set(tags)];
};

/**
 * Plain text of a paragraph built from its TEXT children only, or
 * null when it holds anything else (an inline image, say) — a tag
 * marker is pure text, so this doubles as a shape check and works
 * without relying on Paragraph.getText().
 */
export const paragraphPlainText_ = (p) => {
  let text = '';
  for (let i = 0; i < p.getNumChildren(); i++) {
    const child = p.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.TEXT) return null;
    text += child.asText().getText() || '';
  }
  return text;
};

// Shared shape of the marker-paragraph checks below (tag, music,
// grayout): a marker is a paragraph whose plain text parses with
// the given parser; anything else — or any error — is not a marker.
const markerFromElement_ = (el, parse) => {
  try {
    if (el.getType() !== DocumentApp.ElementType.PARAGRAPH) return null;
    return parse(paragraphPlainText_(el.asParagraph()));
  } catch (e) {
    return null;
  }
};

export const isTagMarkerElement_ = (el) => markerFromElement_(el, parseTagMarker_) !== null;

/**
 * Tags of a Doc: the first tag marker paragraph anywhere in the
 * body wins; no marker means no tags.
 */
export const extractDocTags_ = (doc) => {
  const body = doc.getBody();
  for (let i = 0; i < body.getNumChildren(); i++) {
    const el = body.getChild(i);
    if (el.getType() !== DocumentApp.ElementType.PARAGRAPH) continue;
    const tags = parseTagMarker_(paragraphPlainText_(el.asParagraph()));
    if (tags) return tags;
  }
  return [];
};

/**
 * Build the { id: [tags] } map for the given ids without ever
 * converting an article: cached article payloads first, then the
 * Drive article cache, then (when scanDocs) a tags-only scan that
 * reads paragraph text but runs no markdown conversion, OG
 * resolution or image export. The scan shares one time budget
 * (the same pattern as OG resolution); ids it cannot reach are
 * mapped to [] and reported via `complete: false` plus the
 * `unresolved` id list, so callers can carry those ids over from
 * an older map instead of treating the [] as authoritative.
 */
export const buildTagsMap_ = (ids, cache, { scanDocs = true, deadline: cap = 0 } = {}) => {
  const tags = {};
  const deadline = cap
    ? Math.min(Date.now() + TAGS_RESOLVE_BUDGET_MS, cap)
    : Date.now() + TAGS_RESOLVE_BUDGET_MS;
  const cachedArticles = cache.getAll(ids) || {};
  const missing = [];
  ids.forEach((id) => {
    const raw = cachedArticles[id];
    if (raw) {
      try {
        const article = JSON.parse(raw);
        if (article && Array.isArray(article.tags)) {
          tags[id] = article.tags;
          return;
        }
      } catch (e) { /* fall through to the next tier */ }
    }
    missing.push(id);
  });
  const unscanned = [];
  missing.forEach((id) => {
    if (Date.now() > deadline) { unscanned.push(id); return; }
    const driveCached = readDriveArticleCache_(id);
    if (driveCached && Array.isArray(driveCached.tags)) tags[id] = driveCached.tags;
    else unscanned.push(id);
  });
  let complete = true;
  const unresolved = [];
  unscanned.forEach((id) => {
    if (!scanDocs || Date.now() > deadline) {
      complete = false;
      unresolved.push(id);
      tags[id] = [];
      return;
    }
    try {
      tags[id] = extractDocTags_(DocumentApp.openById(id));
    } catch (e) {
      // A Doc DocumentApp cannot open still has its tags in the
      // previous snapshot; only a Doc with neither is unresolved.
      const stale = readDriveArticleCacheRaw_(id);
      if (stale && Array.isArray(stale.tags)) {
        tags[id] = stale.tags;
      } else {
        log_(`Tags scan failed (${id}): ${e.message}`);
        complete = false;
        unresolved.push(id);
        tags[id] = [];
      }
    }
  });
  return { tags, complete, unresolved };
};

/**
 * Music player tracks: a paragraph of the exact form
 * [[音楽|タイトル|音源ファイル名.mp3]] declares one track of the
 * article's embedded player. (The marker was [[music|...]] until
 * 2026-11; the articles were migrated and the English form is no
 * longer accepted.)
 * Conversion turns each marker into a
 * placeholder <div class="music-track"> that the front-end collects
 * (in document order) into a single playlist. Fields are
 * pipe-separated because titles may contain colons. The third field
 * is a plain file name restricted to [A-Za-z0-9_-] plus the .mp3
 * suffix — no directories. The front-end resolves the file name to
 * a playable stream through the podcast feed music-gas publishes
 * from the same track sheet. (Drive direct-download links are not
 * usable for playback: they answer with Content-Disposition:
 * attachment, which browsers refuse to play in an <audio> element.)
 */
export const parseMusicMarker_ = (text) => {
  if (typeof text !== 'string') return null;
  const m = text.trim().match(/^\[\[音楽\|([^|]+)\|([A-Za-z0-9_-]+\.mp3)\]\]$/);
  if (!m) return null;
  const title = m[1].trim();
  if (!title) return null;
  return { title, file: m[2] };
};

export const musicMarkerFromElement_ = (el) => markerFromElement_(el, parseMusicMarker_);

export const musicTrackMarkdown_ = (track) =>
  `<div class="music-track" data-title="${escapeXml_(track.title)}" data-file="${track.file}"></div>`;

/**
 * The tags map for responses: the preCacheAll-warmed CacheService
 * entry when present, otherwise the persistent Drive copy
 * preCacheAll saved alongside it (which also re-warms the cache),
 * otherwise a request-time build. scanDocs=false keeps the
 * lightweight titles variant from opening any Doc; ids no source
 * can resolve then map to [] until the warmer runs.
 */
export const getTagsMap_ = (ids, cache, options) => {
  const cached = cache.get(TAGS_CACHE_KEY);
  if (cached) {
    try {
      const parsed = JSON.parse(cached);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        ids.forEach((id) => { if (!Array.isArray(parsed[id])) parsed[id] = []; });
        return parsed;
      }
    } catch (e) { /* rebuild below */ }
  }
  // The CacheService copy expires after CACHE_TTL. Before falling
  // back to a request-time build — which, with scanDocs=false, can
  // only see cached payloads and resolves most ids to no tags —
  // serve the persistent copy preCacheAll saved to Drive and
  // re-warm the cache from it.
  const persisted = readDriveTagsMap_();
  if (persisted) {
    ids.forEach((id) => { if (!Array.isArray(persisted[id])) persisted[id] = []; });
    try {
      const payload = JSON.stringify(persisted);
      if (payload.length < CACHE_SIZE_LIMIT) cache.put(TAGS_CACHE_KEY, payload, CACHE_TTL);
    } catch (e) { /* serving the map matters more than re-warming */ }
    return persisted;
  }
  return buildTagsMap_(ids, cache, options).tags;
};

/**
 * The id list and titles map rebuilt from the snapshot index
 * alone — the same { id, title } pairs the folder scan returns,
 * in the same order (title descending, the list's "newest
 * first"). The index is the persistent record preCacheAll keeps
 * of every live article, so serving from it costs one small
 * file read instead of a folder scan. Returns null when the
 * index cannot be trusted as a whole — missing, unreadable,
 * empty, or holding an entry without a usable title — so the
 * caller falls back to the scan for that request. An article
 * the index does not know yet (published since the last
 * preCacheAll run) is simply absent until the next run, the
 * same staleness the CacheService entries themselves carry.
 */
export const listFromSnapshotIndex_ = () => {
  const index = readSnapshotIndex_();
  const docs = [];
  for (const id of Object.keys(index)) {
    const entry = index[id];
    if (!entry || typeof entry.title !== 'string' || !entry.title) return null;
    docs.push({ id, title: entry.title });
  }
  if (!docs.length) return null;
  docs.sort((a, b) => b.title.localeCompare(a.title, 'ja'));
  return { ids: docs.map((d) => d.id), titles: titlesById_(docs) };
};

/**
 * The article id list and titles map for the list/titles
 * responses: the preCacheAll-warmed cache entries when both are
 * present; on a cache miss, the snapshot index preCacheAll
 * maintains in Drive (which also re-warms the cache, like
 * getTagsMap_ does for tags); and only when the index is
 * unusable, a live folder listing. Titles travel with the id
 * list so clients can offer title search over every article,
 * not just the pre-cached few. `listCached` reports whether
 * the id list itself was cached (the list handler logs on a
 * miss).
 */
export const listIdsAndTitles_ = (cache) => {
  const cachedList = cache.get('0');
  const cachedTitles = cache.get('titles');
  let listCached = Boolean(cachedList);
  if (cachedList && cachedTitles) {
    try {
      const ids = JSON.parse(cachedList);
      const titles = JSON.parse(cachedTitles);
      // These entries describe one catalog. Do not mix a usable half
      // with the other half if it is malformed or out of sync.
      if (Array.isArray(ids) && titles && typeof titles === 'object' && !Array.isArray(titles)
        && Object.keys(titles).length === ids.length && new Set(ids).size === ids.length
        && ids.every((id) => typeof id === 'string' && id.length > 0
          && Object.prototype.hasOwnProperty.call(titles, id) && typeof titles[id] === 'string')) {
        return { ids, titles, listCached: true };
      }
    } catch (e) { /* read the catalog from Drive instead */ }
    listCached = false;
  }
  const fromIndex = listFromSnapshotIndex_();
  if (fromIndex) {
    try {
      const listPayload = JSON.stringify(fromIndex.ids);
      const titlesPayload = JSON.stringify(fromIndex.titles);
      if (listPayload.length < CACHE_SIZE_LIMIT && titlesPayload.length < CACHE_SIZE_LIMIT) {
        cache.put('0', listPayload, CACHE_TTL);
        cache.put('titles', titlesPayload, CACHE_TTL);
      }
    } catch (e) { /* serving the list matters more than re-warming */ }
    return { ...fromIndex, listCached };
  }
  const docs = listDocsSortedByTitle_(getConfig_().folderId);
  return { ids: docs.map((d) => d.id), titles: titlesById_(docs), listCached };
};

/** -----------------------------
 *  Authentication (only where enabled)
 *  -----------------------------
 *  Same scheme as the other apps: the frontend signs in with
 *  Google, sends the ID token here, and exchanges it for a 30-day
 *  session token; later reads carry that token. Verification is
 *  local: the ID token's RS256 signature is checked against
 *  Google's published keys (no tokeninfo call, so a normal
 *  sign-in spends no UrlFetch quota), plus script properties:
 *    AVAILABLE_GMAILS: comma-separated emails allowed to read
 *    GOOGLE_OAUTH_CLIENT_ID: OAuth client ID the token must target
 *    GOOGLE_JWKS_JSON (optional): cached Google signing keys
 *      (JWKS); an embedded snapshot covers a fresh deploy, and
 *      only an unknown kid fetches and caches fresh keys
 *  The gate is active only when AVAILABLE_GMAILS is set. The
 *  staging project sets it; production leaves it unset and every
 *  read stays public, exactly as before.
 *
 *  A project may also carry a share token (the magic-link route,
 *  same as the other apps' share links): a read carrying the
 *  SHARE_TOKEN property's value as its share_token parameter is
 *  authorized without a sign-in, until the SHARE_TOKEN_EXPIRES_AT
 *  property (ms epoch) passes — 30 days from issue. Whoever holds
 *  the link can read, so the token is a long random string. A
 *  signed-in reader issues a fresh one from the staging page
 *  (action=issue_share), which replaces the stored token and so
 *  revokes every link issued before. Unset means no share access.
 */
export const AUTH_SESSIONS_PROPERTY = 'OWNER_SESSIONS_JSON';
export const AUTH_SESSION_TTL_MS = 30 * 24 * 60 * 60 * 1000;
export const SHARE_TOKEN_TTL_MS = 30 * 24 * 60 * 60 * 1000;

export const authRequired_ = () => scriptProperty_('AVAILABLE_GMAILS').trim() !== '';

export const allowedEmails_ = () => scriptProperty_('AVAILABLE_GMAILS')
  .split(',')
  .map((value) => value.trim().toLowerCase())
  .filter(Boolean);

// Verifies a Google ID token locally and returns its email.
// Throws on any failed check; callers turn that into a plain
// "unauthorized".

// --- Google ID token (JWT) local verification ---
// Google recommends verifying ID tokens locally with its published
// keys instead of calling tokeninfo on every sign-in (tokeninfo is
// a debugging aid). Doing so also keeps sign-in working while the
// account-wide UrlFetch quota is exhausted: the keys come from the
// GOOGLE_JWKS_JSON script property (about 1 KB), then from the
// embedded snapshot below, and UrlFetch is spent only when a token
// arrives with an unknown kid (key rotation), in which case the
// fresh JWKS is fetched once and saved back to the property. If
// that fetch fails, verification fails closed; there is no
// tokeninfo fallback.
const GOOGLE_JWKS_URL_ = 'https://www.googleapis.com/oauth2/v3/certs';
const GOOGLE_ISSUERS_ = ['accounts.google.com', 'https://accounts.google.com'];
// Public keys only (fetched 2026-12-28 JST), so a fresh deploy can
// verify sign-ins before GOOGLE_JWKS_JSON is seeded and even while
// UrlFetch is exhausted. Rotation is handled by the fetch above.
const EMBEDDED_GOOGLE_JWKS_ = {
  keys: [
    {
      kid: '943a3a5d7d919625a454e489b75c29adab57acba',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: 'pIpnzA2ezyEERJSxiqpLBmMeIqATH-V6iuBtKIibXEyYovujrx8niqTeO6RIyXT6uDUUv0V2kJ8V_iWYFxzXY1BqK9IfcAmjg0XUDoyTVkoyLsF0gj299LH-zw5vCvy8jmamFIZKAbKcQ5hpHvSittM1vl-6vVL-i2GxyGbMA9aY6Hq15NylS1t7ELTYfQimlnvxcb7_DM0cuS5U1SfbCZMCpKhh0nrSlYds240oxpCJOV2rBahs_Ea5c7tezS1nwVC9W_E-bR9TF6BHkC_fv-E8DcWfkI_6geaJzBhINNxBfjx-w1-WUp2Jz3YYFWEfeQjxMqu-Fg6cGxwk7V16uQ',
    },
    {
      kid: '9e7b714e8bfb4ef03bac2570eb322bfb7d686ee9',
      kty: 'RSA',
      alg: 'RS256',
      use: 'sig',
      e: 'AQAB',
      n: '7O_xgke58DhpSDJRmIMm-u4fcgxyybcqhkKLHesjVvRuhcxYWFUDkb4elTCgEZGH35JXHK0BDZzA1IDuNdum6wnHFC9emCtE0j781ZPVdpK40qBB_tCk05iJrBaeL92Ep4AznwgCUI0ETQkZHnRcHDn2u-XDlABu1a9nfi3ZNL-JYZEBioielRWvIST64Q7EADp8VglvLQTTNcIYXYSoySBlI4YLipMwJYlw49Skac2IunodvJB6z8Z8VcZKvM87uC00CZMfi6ZuIN7Qjval66BIgamM4sJ6W6aUHDFfCiDOuEQtsXo5ItWg70fItLeTpss1_pJdxkM0nzfx6ccmQQ',
    },
  ],
};

function base64UrlDecode_(text) {
  if (typeof text !== 'string' || !/^[A-Za-z0-9_-]*$/.test(text)) return null;
  if (text.length % 4 === 1) return null;
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
  const bytes = [];
  let buffer = 0;
  let bits = 0;
  for (let i = 0; i < text.length; i++) {
    buffer = (buffer << 6) | alphabet.indexOf(text[i]);
    bits += 6;
    if (bits >= 8) {
      bits -= 8;
      bytes.push((buffer >> bits) & 0xff);
    }
  }
  return bytes;
}

function decodeJwtJson_(part) {
  const bytes = base64UrlDecode_(part);
  if (!bytes) return null;
  try {
    const escaped = bytes
      .map((byte) => '%' + ('0' + byte.toString(16)).slice(-2))
      .join('');
    const parsed = JSON.parse(decodeURIComponent(escaped));
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch (err) {
    return null;
  }
}

function parseJwks_(raw) {
  let parsed = raw;
  if (typeof raw === 'string') {
    try {
      parsed = JSON.parse(raw);
    } catch (err) {
      return [];
    }
  }
  const keys = parsed && Array.isArray(parsed.keys) ? parsed.keys : [];
  return keys.filter((key) => key
    && key.kty === 'RSA'
    && (key.use === undefined || key.use === 'sig')
    && (key.alg === undefined || key.alg === 'RS256')
    && typeof key.kid === 'string' && key.kid
    && typeof key.n === 'string' && key.n
    && typeof key.e === 'string' && key.e);
}

function findJwk_(keys, kid) {
  return keys.find((key) => key.kid === kid) || null;
}

function googleSigningKey_(kid) {
  const props = PropertiesService.getScriptProperties();
  const stored = findJwk_(parseJwks_(props.getProperty('GOOGLE_JWKS_JSON')), kid);
  if (stored) return stored;
  const embedded = findJwk_(parseJwks_(EMBEDDED_GOOGLE_JWKS_), kid);
  if (embedded) return embedded;
  // Unknown kid: the keys have rotated. Fetch the current JWKS
  // once (the only UrlFetch this verification ever spends) and
  // cache it in the script property for later sign-ins.
  try {
    const res = meteredFetch_(GOOGLE_JWKS_URL_, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return null;
    const text = res.getContentText();
    const keys = parseJwks_(text);
    if (!keys.length) return null;
    props.setProperty('GOOGLE_JWKS_JSON', text);
    return findJwk_(keys, kid);
  } catch (err) {
    return null;
  }
}

function bytesToBigInt_(bytes) {
  let value = BigInt(0);
  for (const byte of bytes) value = value * BigInt(256) + BigInt(byte);
  return value;
}

function bigIntToBytes_(value, length) {
  const bytes = new Array(length).fill(0);
  let rest = value;
  for (let i = length - 1; i >= 0 && rest > BigInt(0); i--) {
    bytes[i] = Number(rest % BigInt(256));
    rest /= BigInt(256);
  }
  return rest === BigInt(0) ? bytes : null;
}

function modPow_(base, exponent, modulus) {
  let result = BigInt(1);
  let factor = base % modulus;
  let exp = exponent;
  while (exp > BigInt(0)) {
    if (exp % BigInt(2) === BigInt(1)) result = (result * factor) % modulus;
    exp /= BigInt(2);
    if (exp > BigInt(0)) factor = (factor * factor) % modulus;
  }
  return result;
}

// RS256 = RSASSA-PKCS1-v1_5 with SHA-256. The expected encoded
// message is built in full and compared byte for byte, so padding
// tricks have nowhere to hide.
const SHA256_DIGEST_INFO_PREFIX_ = [
  0x30, 0x31, 0x30, 0x0d, 0x06, 0x09, 0x60, 0x86, 0x48, 0x01,
  0x65, 0x03, 0x04, 0x02, 0x01, 0x05, 0x00, 0x04, 0x20,
];

function verifyRs256_(signingInput, signature, key) {
  const modulusBytes = base64UrlDecode_(key.n);
  const exponentBytes = base64UrlDecode_(key.e);
  if (!modulusBytes || !exponentBytes) return false;
  if (signature.length !== modulusBytes.length) return false;
  const modulus = bytesToBigInt_(modulusBytes);
  const exponent = bytesToBigInt_(exponentBytes);
  const signatureValue = bytesToBigInt_(signature);
  if (modulus <= BigInt(0) || exponent <= BigInt(0) || signatureValue >= modulus) {
    return false;
  }
  const encoded = bigIntToBytes_(
    modPow_(signatureValue, exponent, modulus),
    modulusBytes.length,
  );
  if (!encoded) return false;
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    signingInput,
    Utilities.Charset.UTF_8,
  ).map((byte) => byte & 0xff);
  const tail = SHA256_DIGEST_INFO_PREFIX_.concat(digest);
  const paddingLength = modulusBytes.length - tail.length - 3;
  if (paddingLength < 8) return false;
  const expected = [0x00, 0x01]
    .concat(new Array(paddingLength).fill(0xff))
    .concat([0x00], tail);
  let diff = 0;
  for (let i = 0; i < expected.length; i++) diff |= encoded[i] ^ expected[i];
  return diff === 0;
}

export const verifyGoogleIdToken_ = (idToken) => {
  if (!idToken) throw new Error('missing id token');
  const clientId = scriptProperty_('GOOGLE_OAUTH_CLIENT_ID');
  if (!clientId) throw new Error('missing GOOGLE_OAUTH_CLIENT_ID');
  const parts = typeof idToken === 'string' ? idToken.split('.') : [];
  const header = parts.length === 3 ? decodeJwtJson_(parts[0]) : null;
  const payload = parts.length === 3 ? decodeJwtJson_(parts[1]) : null;
  const signature = parts.length === 3 ? base64UrlDecode_(parts[2]) : null;
  if (!header || !payload || !signature || !signature.length) {
    throw new Error('token verification failed');
  }
  if (header.alg !== 'RS256' || typeof header.kid !== 'string' || !header.kid) {
    throw new Error('token verification failed');
  }
  if (!GOOGLE_ISSUERS_.includes(payload.iss)) throw new Error('invalid iss');
  if (payload.aud !== clientId) throw new Error('invalid aud');
  const nowSeconds = Math.floor(Date.now() / 1000);
  if (typeof payload.exp !== 'number' || payload.exp <= nowSeconds - 60) {
    throw new Error('token expired');
  }
  if (payload.nbf !== undefined
    && (typeof payload.nbf !== 'number' || payload.nbf > nowSeconds + 60)) {
    throw new Error('token verification failed');
  }
  if (payload.iat !== undefined
    && (typeof payload.iat !== 'number' || payload.iat > nowSeconds + 300)) {
    throw new Error('token verification failed');
  }
  if (payload.email_verified !== true && payload.email_verified !== 'true') {
    throw new Error('email not verified');
  }
  const email = typeof payload.email === 'string' ? payload.email.toLowerCase() : '';
  if (!email) throw new Error('missing email');
  if (!allowedEmails_().includes(email)) throw new Error('forbidden email');
  const key = googleSigningKey_(header.kid);
  if (!key || !verifyRs256_(parts[0] + '.' + parts[1], signature, key)) {
    throw new Error('token verification failed');
  }
  return email;
};

// Sessions live in one script property as { token: {email, exp} }.
// A handful of devices for a single reader stays far below the
// per-property size limit; expired entries are pruned on issue.
export const readSessions_ = () => {
  try {
    const parsed = JSON.parse(scriptProperty_(AUTH_SESSIONS_PROPERTY) || '{}');
    return parsed && typeof parsed === 'object' && !Array.isArray(parsed) ? parsed : {};
  } catch (e) {
    return {};
  }
};

const writeSessions_ = (sessions) => {
  PropertiesService.getScriptProperties()
    .setProperty(AUTH_SESSIONS_PROPERTY, JSON.stringify(sessions));
};

export const issueSession_ = (email) => {
  const now = Date.now();
  const sessions = readSessions_();
  Object.keys(sessions).forEach((token) => {
    if (!sessions[token] || sessions[token].exp <= now) delete sessions[token];
  });
  const token = md5Hex_(`${email}:${now}:${Math.random()}`)
    + md5Hex_(`${Math.random()}:${email}:${now}`);
  sessions[token] = { email, exp: now + AUTH_SESSION_TTL_MS };
  writeSessions_(sessions);
  return token;
};

export const validateSession_ = (token) => {
  if (!token) return null;
  const entry = readSessions_()[token];
  if (!entry || typeof entry.exp !== 'number' || entry.exp <= Date.now()) return null;
  return entry.email || null;
};

export const revokeSession_ = (token) => {
  if (!token) return;
  const sessions = readSessions_();
  if (sessions[token]) {
    delete sessions[token];
    writeSessions_(sessions);
  }
};

export const validateShareToken_ = (token) => {
  if (!token) return false;
  const expected = scriptProperty_('SHARE_TOKEN');
  if (expected === '' || token !== expected) return false;
  const expiresAt = Number(scriptProperty_('SHARE_TOKEN_EXPIRES_AT'));
  return Number.isFinite(expiresAt) && expiresAt > Date.now();
};

// Issues the (single) share token: a fresh random value replaces
// the stored one, so links issued before stop working, and the
// new one lives for SHARE_TOKEN_TTL_MS. Only a live owner session
// may issue — a share token cannot mint its own successor.
export const issueShareResponse_ = (params) => {
  if (!validateSession_(params.session_token)) return { error: 'unauthorized' };
  const token = md5Hex_(`share:${Date.now()}:${Math.random()}`)
    + md5Hex_(`${Math.random()}:share:${Date.now()}`);
  const expiresAt = Date.now() + SHARE_TOKEN_TTL_MS;
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHARE_TOKEN', token);
  props.setProperty('SHARE_TOKEN_EXPIRES_AT', String(expiresAt));
  return { share_token: token, expires_at: expiresAt };
};

// A read is authorized when the gate is off (production), when it
// carries a live session token, when it carries the project's
// share token, or when it carries a verifiable Google ID token
// (the frontend's first call after sign-in).
export const isAuthorizedRead_ = (params) => {
  if (!authRequired_()) return true;
  if (validateSession_(params.session_token)) return true;
  if (validateShareToken_(params.share_token)) return true;
  if (params.id_token) {
    try {
      verifyGoogleIdToken_(params.id_token);
      return true;
    } catch (e) {
      return false;
    }
  }
  return false;
};

// Owner authentication only, for urlfetch_stats: a live owner
// session or a verifiable Google ID token. Unlike isAuthorizedRead_
// this never opens when AVAILABLE_GMAILS is unset (the production
// read gate is off, so the counts would otherwise be readable by
// anyone), and a share token does not qualify.
export const isOwnerAuthorized_ = (params) => {
  if (validateSession_(params.session_token)) return true;
  if (params.id_token) {
    try {
      verifyGoogleIdToken_(params.id_token);
      return true;
    } catch (e) {
      return false;
    }
  }
  return false;
};

// The UrlFetch counts also have a dedicated stats-only token
// (URLFETCH_STATS_TOKEN script property, same pattern as
// statusboard-gas and publish_now's PUBLISH_NOW_TOKEN): a
// collector holding only that token can read
// action=urlfetch_stats without a live owner session / ID token,
// and the token opens nothing else. It fails closed while the
// property is unset; owner authentication keeps working.
export const isUrlFetchStatsAuthorized_ = (params) => {
  const expected = scriptProperty_('URLFETCH_STATS_TOKEN');
  if (expected && params.token === expected) return true;
  return isOwnerAuthorized_(params);
};

export const exchangeSessionResponse_ = (params) => {
  try {
    const email = verifyGoogleIdToken_(params.id_token);
    const token = issueSession_(email);
    return { session_token: token, email, expires_at: Date.now() + AUTH_SESSION_TTL_MS };
  } catch (e) {
    return { error: 'unauthorized' };
  }
};

export const revokeSessionResponse_ = (params) => {
  revokeSession_(params.session_token);
  return { revoked: true };
};

/**
 * [Web API]
 * Return cache if exists, otherwise generate on the fly
 */
// Article shares are deliberately separate from site sessions and SHARE_TOKEN.
// The index never contains a bearer token. Snapshot files are created in the
// deployer's My Drive, not the published image folder.
const ARTICLE_SHARES_PROPERTY = 'ARTICLE_SHARES_V1';
const ARTICLE_SHARE_TTL = 7 * 24 * 60 * 60 * 1000;
const ARTICLE_SHARE_MAX = 20;
const ARTICLE_SHARE_MAX_BYTES = 8 * 1024 * 1024;
const articleShareDenied_ = () => ({ error: 'unavailable' });
const validSharedDocId_ = (id) => typeof id === 'string' && /^[\w-]{10,100}$/.test(id);
const validArticleShareToken_ = (token) => typeof token === 'string' && /^a1\.[a-f0-9]{64}$/.test(token);
const articleShareHash_ = (token) => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)
  .map((b) => (b & 255).toString(16).padStart(2, '0')).join('');

const readArticleShares_ = () => JSON.parse(scriptProperty_(ARTICLE_SHARES_PROPERTY) || '[]');
const trashArticleShare_ = ({ fileId }) => {
  try { DriveApp.getFileById(fileId).setTrashed(true); }
  catch (_) { console.warn('Could not trash private article share snapshot'); }
};

export const makeArticleShareSnapshot_ = (doc, title) => {
  const images = [];
  let byteCount = 0;
  const shareImage = (image) => {
    const blob = image.getBlob();
    const type = blob.getContentType();
    if (!/^image\/(png|jpeg|gif|webp)$/.test(type)) throw new Error('unsupported image');
    const bytes = blob.getBytes();
    byteCount += bytes.length;
    if (byteCount > ARTICLE_SHARE_MAX_BYTES) throw new Error('snapshot too large');
    images.push({ type, data: Utilities.base64Encode(bytes) });
    const alt = escapeMdInline_((image.getAltDescription() || '').replace(/[\r\n]/g, ' '));
    return `![${alt}](https://article-share.invalid/image/${images.length - 1})`;
  };
  const markdown = docBodyToMarkdown_(doc, { shareImage });
  return { title, markdown, images };
};

export const articleShareResponse_ = (params) => {
  // An explicit opt-in is required on the staging script only. A
  // misconfigured or ungated script must never serve a private snapshot.
  if (scriptProperty_('ARTICLE_SHARE_ENABLED') !== '1' || !authRequired_()) {
    return articleShareDenied_();
  }
  if (params.action === 'read_article_share') {
    if (Object.keys(params).length !== 2 || !validArticleShareToken_(params.token)) {
      return articleShareDenied_();
    }
    const digest = articleShareHash_(params.token);
    const entry = readArticleShares_().find((item) => item.digest === digest && item.exp > Date.now());
    if (!entry || !getDocInfoInFolder_(getConfig_().folderId, entry.docId).exists) return articleShareDenied_();
    const file = DriveApp.getFileById(entry.fileId);
    if (file.isTrashed() || file.getSharingAccess() !== DriveApp.Access.PRIVATE) return articleShareDenied_();
    return JSON.parse(file.getBlob().getDataAsString());
  }
  const email = validateSession_(params.session_token);
  if (!email || !allowedEmails_().includes(email) || !validSharedDocId_(params.id)) {
    return articleShareDenied_();
  }
  const docId = params.id;
  if (params.action === 'article_share_status') {
    const entry = readArticleShares_().find((item) => item.docId === docId && item.exp > Date.now());
    return { expires_at: entry?.exp || null };
  }
  if (!['issue_article_share', 'revoke_article_share'].includes(params.action)) return articleShareDenied_();

  let payload;
  let digest;
  if (params.action === 'issue_article_share') {
    if (!validArticleShareToken_(params.token)) return articleShareDenied_();
    const info = getDocInfoInFolder_(getConfig_().folderId, docId);
    if (!info.exists) return articleShareDenied_();
    // The owner browser generates 32 random bytes with Web Crypto.
    digest = articleShareHash_(params.token);
    try {
      payload = Utilities.newBlob(JSON.stringify(makeArticleShareSnapshot_(DocumentApp.openById(docId), info.title)),
        'application/json', 'blog-article-share.json');
      if (payload.getBytes().length > ARTICLE_SHARE_MAX_BYTES * 2) return { error: 'snapshot_image' };
    } catch (_) {
      return { error: 'snapshot_image' };
    }
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    const now = Date.now();
    const shares = readArticleShares_();
    const kept = shares.filter((item) => item.docId !== docId && item.exp > now);
    let expiresAt = null;
    if (payload) {
      if (shares.some((item) => item.digest === digest) || kept.length >= ARTICLE_SHARE_MAX) {
        return { error: 'share_limit' };
      }
      const file = DriveApp.createFile(payload);
      let stored = false;
      try {
        if (file.getSharingAccess() !== DriveApp.Access.PRIVATE) return articleShareDenied_();
        expiresAt = now + ARTICLE_SHARE_TTL;
        kept.push({ docId, digest, exp: expiresAt, fileId: file.getId() });
        PropertiesService.getScriptProperties().setProperty(ARTICLE_SHARES_PROPERTY, JSON.stringify(kept));
        stored = true;
      } finally {
        if (!stored) {
          trashArticleShare_({ fileId: file.getId() });
        }
      }
    } else {
      PropertiesService.getScriptProperties().setProperty(ARTICLE_SHARES_PROPERTY, JSON.stringify(kept));
    }
    shares.filter((item) => item.docId === docId || item.exp <= now).forEach(trashArticleShare_);
    return { expires_at: expiresAt };
  } finally {
    lock.releaseLock();
  }
};


// Immediate ingest for publication: runs the same pass as the
// 10-minute trigger right away and forces shell regeneration,
// so a just-published article gets its translation and OGP
// without waiting for the next scheduled run. Guarded by the
// PUBLISH_NOW_TOKEN script property; unset means disabled.
export const publishNowResponse_ = (params) => {
  const token = scriptProperty_('PUBLISH_NOW_TOKEN');
  if (!token || params.token !== token) return { error: 'unauthorized' };
  preCacheAll(true);
  return { ok: true };
};

export const doPost = (e) => {
  try { return doPost_(e); } finally { flushUrlFetchCountOnExit_(); }
};
const doPost_ = (e) => {
  try {
    // text/plain JSON avoids putting either credential in a URL.
    const raw = e?.postData?.contents || '';
    if (!raw || raw.length > 2048) return json_(articleShareDenied_());
    const params = JSON.parse(raw);
    if (params.action === 'publish_now') return json_(publishNowResponse_(params));
    return json_(articleShareResponse_(params));
  } catch (_) {
    return json_(articleShareDenied_());
  }
};

export const doGet = (e) => {
  try { return doGet_(e); } finally { flushUrlFetchCountOnExit_(); }
};
const doGet_ = (e) => {
  const params = (e && e.parameter) || {};
  // Sign-in actions run before the read gate: exchanging a Google
  // ID token is how a session is created in the first place.
  if (params.action === 'exchange_session') return json_(exchangeSessionResponse_(params));
  if (params.action === 'revoke_session') return json_(revokeSessionResponse_(params));
  // Issuing a share link is an owner action, not a read: the
  // handler itself requires a live session before it mints one.
  if (params.action === 'issue_share') return json_(issueShareResponse_(params));
  if (params.action === 'urlfetch_stats') {
    if (!isUrlFetchStatsAuthorized_(params)) return jsonError_('unauthorized');
    return json_(urlFetchStats_());
  }
  if (!isAuthorizedRead_(params)) return jsonError_('unauthorized');
  const { id: docId, o: output, lang: langParam } = params;
  if (output === 'rss') return generateRSSResponse_();
  if (output === 'translation-status') return json_(translationStatusResponse_());
  // Only the exact values en/zh select a translation; no lang,
  // lang=ja and anything else keep the Japanese behaviour below,
  // byte for byte.
  const lang = articleLangOf_(langParam);

  const cache = CacheService.getScriptCache();
  const config = getConfig_();

  // Lightweight variant for title search and the latest-article link:
  // ids and titles only, never any article bodies, so it stays fast
  // even when the article cache is cold.
  if (output === 'titles') {
    const { ids, titles } = listIdsAndTitles_(cache);
    const servedTitles = lang ? translatedTitlesFor_(ids, titles, lang) : titles;
    return json_({ ids, titles: servedTitles, tags: getTagsMap_(ids, cache, { scanDocs: false }) });
  }

  if (!docId) {
    // Same shape as ?o=titles. Article bodies used to ride along
    // (article_cache, persisted as list-payload.json), but the
    // shells embed bodies now, so the list stays lightweight.
    const { ids, titles } = listIdsAndTitles_(cache);
    return json_({ ids, titles, tags: getTagsMap_(ids, cache, { scanDocs: true }) });
  }

  // Membership first: both caches below are keyed by document id alone,
  // so a document moved out of the blog folder would keep being served
  // from its cached copy. Verify the document still lives in the folder
  // before trusting any cache.
  const info = getDocInfoInFolder_(config.folderId, docId);
  if (!info.exists) return jsonError_('Document not found');

  // Translated reads have their own store (the language
  // snapshots); the Japanese caches below are keyed by document
  // id alone and must never serve a language request.
  if (lang) return json_(getArticleForLang_(docId, info, lang, cache));

  const cachedDoc = cache.get(docId);
  if (cachedDoc) {
    // Payloads cached before article tags existed carry no tags
    // array; fall through and regenerate so the response always
    // matches the current shape (the stale entry expires on its
    // own within CACHE_TTL).
    let parsed = null;
    try { parsed = JSON.parse(cachedDoc); } catch (e) { /* regenerate below */ }
    if (parsed && Array.isArray(parsed.tags)) {
      log_(`Document (ID:${docId}) retrieved from cache`);
      return ContentService.createTextOutput(cachedDoc).setMimeType(ContentService.MimeType.JSON);
    }
    log_(`Document (ID:${docId}) cached without tags. Regenerating...`);
  }

  const driveCached = readDriveArticleCache_(docId);
  if (driveCached) {
    log_(`Document (ID:${docId}) retrieved from Drive cache`);
    warmArticleCache_(cache, docId, driveCached);
    return json_(driveCached);
  }

  log_(`Document (ID:${docId}) not in cache. Generating...`);
  return json_(convertAndStoreArticle_(docId, info.title, cache));
};

/** -----------------------------
 *  List: Docs IDs (sorted)
 *  ----------------------------- */
// Builds the { docId: title } map the list and titles responses serve.
export const titlesById_ = (docs) => {
  const titles = {};
  docs.forEach((d) => { titles[d.id] = d.title; });
  return titles;
};

export const listDocsSortedByTitle_ = (folderId) => {
  const files = DriveApp.getFolderById(folderId).getFilesByType(MimeType.GOOGLE_DOCS);
  const docs = [];
  while (files.hasNext()) {
    const f = files.next();
    docs.push({
      id: f.getId(),
      title: f.getName(),
      // The Doc's modified time rides along so preCacheAll can
      // check snapshot freshness against the snapshot index
      // without opening every snapshot (see readSnapshotIndex_).
      modified: typeof f.getLastUpdated === 'function' ? f.getLastUpdated().getTime() : null,
    });
  }
  return docs.sort((a, b) => b.title.localeCompare(a.title, 'ja'));
};

export const listDocIdsSortedByTitle_ = (folderId) =>
  listDocsSortedByTitle_(folderId).map(({ id }) => id);

/**
 * Check if Doc exists in folder and return info.
 * Fast: Check parents (O(Parents)) instead of full scan (O(N)).
 */
export const getDocInfoInFolder_ = (folderId, fileId) => {
  try {
    const file = DriveApp.getFileById(fileId);
    if (file.getMimeType() === MimeType.GOOGLE_DOCS) {
      const parents = file.getParents();
      // A file lives in a handful of folders at most; the cap only
      // guards against a pathological parent iterator.
      for (let depth = 0; depth < 10 && parents.hasNext(); depth++) {
        if (parents.next().getId() === folderId) {
          return { exists: true, title: file.getName() };
        }
      }
    }
  } catch (e) { /* ignore */ }
  return { exists: false };
};

/** -----------------------------
 *  Inline images: export to Drive and embed as Markdown
 *  ----------------------------- */
let imageFolder_ = null;

export const getImageFolder_ = () => {
  if (imageFolder_) return imageFolder_;
  const parent = DriveApp.getFolderById(getConfig_().folderId);
  const folders = parent.getFoldersByName(IMAGE_FOLDER_NAME);
  imageFolder_ = folders.hasNext() ? folders.next() : parent.createFolder(IMAGE_FOLDER_NAME);
  return imageFolder_;
};

export const imageUrl_ = (fileId) => `https://lh3.googleusercontent.com/d/${fileId}`;

// MD5 of a byte array as a lowercase hex string.
const md5Hex_ = (bytes) => Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, bytes)
  .map((b) => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');

export const exportInlineImage_ = (image) => exportImageBlob_(image.getBlob());

export const exportImageBlob_ = (blob) => {
  const digest = md5Hex_(blob.getBytes());
  const ext = ({ 'image/png': 'png', 'image/jpeg': 'jpg', 'image/gif': 'gif', 'image/webp': 'webp' })[blob.getContentType()] || 'png';
  const name = `img-${digest}.${ext}`;
  const folder = getImageFolder_();
  const existing = folder.getFilesByName(name);
  if (existing.hasNext()) return imageUrl_(existing.next().getId());
  const file = folder.createFile(blob.setName(name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return imageUrl_(file.getId());
};

export const inlineImageToMarkdown_ = (image, grayout = false) => {
  try {
    const url = exportInlineImage_(image);
    const alt = (image.getAltDescription() || '').replace(/[\[\]\n]/g, ' ').trim();
    // A grayed-out image is emitted as raw HTML so the front-ends can
    // flag it with the is-grayout class; Markdown image syntax has no
    // way to carry a class.
    if (grayout) return `\n\n<img class="is-grayout" src="${escapeXml_(url)}" alt="${escapeXml_(alt)}">\n\n`;
    return `\n\n![${alt}](${url})\n\n`;
  } catch (e) {
    log_(`Image export failed: ${e.message}`);
    return '';
  }
};

/** -----------------------------
 *  Link cards: a paragraph that is only a link becomes an OGP card.
 *  CacheService is the hot layer. Drive keeps the last usable
 *  metadata for each URL; image files are not copied. A failed
 *  refresh reuses that metadata, or falls back to a plain link.
 *  ----------------------------- */
export const OG_CACHE_TTL = 21600; // 6 hours: the CacheService maximum
export const OG_FAILURE_CACHE_TTL = 600;
export const OG_DRIVE_CACHE_FOLDER_NAME = 'link-card-ogp';
export const OG_DRIVE_CACHE_FILE_NAME = 'entries.json';
export const OG_DRIVE_FRESH_MS = 7 * 24 * 60 * 60 * 1000;
export const OG_DESCRIPTION_LIMIT = 140;
export const OG_SCAN_LIMIT = 200000;
export const OG_FETCH_BATCH_SIZE = 20;
export const OG_RESOLVE_BUDGET_MS = 40000;
export const OGP_API_CHUNK_CHARS = 1600;
// The home server's host name is never written into this public
// repository: both ze URLs live in script properties
// (OGP_ZE_REQUEST_BASE_URL, OGP_ZE_CACHE_URL), the same rule as
// ROOM_DATA_BASE_URL below. Missing properties disable the tier.
export const ZE_OGP_REQUEST_BASE_PROPERTY = 'OGP_ZE_REQUEST_BASE_URL';
export const ZE_OGP_CACHE_URL_PROPERTY = 'OGP_ZE_CACHE_URL';
export const ZE_OGP_MAX_PER_RUN = 3;
export const ZE_OGP_SYNC_TTL = 600;
export const ZE_OGP_SYNC_KEY = 'og:ze:sync:v1';
export const ZE_OGP_MAX_URL_LENGTH = 1024;

// OG data for the document currently being converted (per execution).
let ogDataByUrl_ = {};

// URLs whose link card the author wants grayed out: a
// [[画像グレーアウト]] marker paragraph right before the link
// paragraph flags that card, and front-ends gray it out via CSS.
// The same marker right before an image paragraph flags that image
// instead (handled positionally in docBodyToMarkdown_).
// Any article can use the marker; generators may emit it too.
let grayoutCardUrls_ = {};

export const ogCacheKey_ = (url) => {
  const digest = md5Hex_(Utilities.newBlob(url).getBytes());
  // Generation "v3" (2026-11-07): the OGP API changed the list-card
  // shape (short product name as the title, price + properties as the
  // description), so v2 entries — full-length titles, some with item
  // comments in the description — are abandoned under the old prefix
  // and expire on their own. All reads/writes now go through this
  // key, so the next conversion rebuilds every card via the API tier.
  return `og:v3:${digest}`;
};

// The attribute-run boundaries of a text element, extended to
// cover the whole text so callers can walk [start, end) runs.
const attributeBoundaries_ = (textEl, length) => {
  const indices = textEl.getTextAttributeIndices() || [];
  if (indices.length === 0 || indices[0] !== 0) indices.unshift(0);
  if (indices[indices.length - 1] !== length) indices.push(length);
  return indices;
};

export const standaloneLinkUrl_ = (p) => {
  let text = '';
  let linkUrl = null;
  let hasUnlinkedText = false;
  for (let i = 0; i < p.getNumChildren(); i++) {
    const child = p.getChild(i);
    if (child.getType() !== DocumentApp.ElementType.TEXT) return null;
    const textEl = child.asText();
    const fullText = textEl.getText() || '';
    if (!fullText) continue;
    text += fullText;
    const indices = attributeBoundaries_(textEl, fullText.length);
    for (let k = 0; k < indices.length - 1; k++) {
      const start = indices[k];
      const end = indices[k + 1];
      if (start >= end) continue;
      const chunk = fullText.substring(start, end);
      if (!chunk.trim()) continue;
      const link = (textEl.getAttributes(start) || {})[DocumentApp.Attribute.LINK_URL];
      if (!link) {
        hasUnlinkedText = true;
      } else if (linkUrl && linkUrl !== link) {
        return null;
      } else {
        linkUrl = link;
      }
    }
  }
  const trimmed = text.trim();
  if (!trimmed) return null;
  if (!hasUnlinkedText && linkUrl && trimmed === linkUrl && /^https?:\/\//.test(linkUrl)) return linkUrl;
  if (!linkUrl && /^https?:\/\/\S+$/.test(trimmed)) return trimmed;
  return null;
};

export const decodeHtmlEntities_ = (s) => String(s || '').replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (whole, body) => {
  if (body[0] === '#') {
    const code = (body[1] === 'x' || body[1] === 'X')
      ? parseInt(body.slice(2), 16)
      : parseInt(body.slice(1), 10);
    if (Number.isNaN(code)) return whole;
    // References HTML forbids — NUL, surrogates and anything past
    // U+10FFFF — decode to U+FFFD, as browsers do. fromCodePoint
    // throws a RangeError for the last group, which used to take
    // down the whole OG parse of any page carrying one.
    if (code === 0 || code > 0x10FFFF || (code >= 0xD800 && code <= 0xDFFF)) return '\uFFFD';
    return String.fromCodePoint(code);
  }
  const named = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };
  return Object.prototype.hasOwnProperty.call(named, body) ? named[body] : whole;
});

const metaContent_ = (tag, attrName) => {
  const re = new RegExp(`${attrName}\\s*=\\s*"([^"]*)"|${attrName}\\s*=\\s*'([^']*)'`, 'i');
  const m = String(tag).match(re);
  if (!m) return null;
  return m[1] !== undefined ? m[1] : m[2];
};

export const resolveUrl_ = (maybeRelative, pageUrl) => {
  const url = String(maybeRelative || '').trim();
  if (!url) return '';
  if (/^https?:\/\//i.test(url)) return url;
  const originMatch = String(pageUrl).match(/^(https?:\/\/[^/]+)/i);
  if (!originMatch) return url;
  if (url.startsWith('//')) return `${originMatch[1].split(':')[0]}:${url}`;
  if (url.startsWith('/')) return `${originMatch[1]}${url}`;
  return `${originMatch[1]}/${url}`;
};

export const parseOgData_ = (html, pageUrl) => {
  const head = String(html || '').slice(0, OG_SCAN_LIMIT).split(/<\/head>/i)[0];
  const metas = {};
  const tagRe = /<meta\s+[^>]*>/gi;
  let tagMatch;
  while ((tagMatch = tagRe.exec(head)) !== null) {
    const tag = tagMatch[0];
    const key = (metaContent_(tag, 'property') || metaContent_(tag, 'name') || '').toLowerCase();
    const content = metaContent_(tag, 'content');
    if (key && content && !(key in metas)) metas[key] = decodeHtmlEntities_(content);
  }
  let title = metas['og:title'] || metas['twitter:title'] || '';
  if (!title) {
    const titleMatch = head.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
    if (titleMatch) title = decodeHtmlEntities_(titleMatch[1].replace(/\s+/g, ' ').trim());
  }
  const image = resolveUrl_(metas['og:image'] || metas['twitter:image'] || '', pageUrl);
  const description = (metas['og:description'] || metas.description || '').slice(0, OG_DESCRIPTION_LIMIT);
  return { title, image, description };
};

/** -----------------------------
 *  Charset-aware body decoding (ported from ogp-api-gas): the
 *  direct-fetch tier must decode pages with the charset the page
 *  itself declares (HTTP header first, then the meta tag).
 *  Rakuten item pages are Shift_JIS without a header charset, and
 *  UrlFetch's getContentText() decodes them as UTF-8, which garbles
 *  every Japanese title and description (seen 2026-11-06, and again
 *  2026-11-16 while the OGP API tier was unreachable).
 *  ----------------------------- */
export const normalizeCharset_ = (raw) => {
  const s = String(raw || '').toLowerCase();
  if (!s) return null;
  if (s.includes('shift_jis') || s.includes('shift-jis') || s.includes('sjis') || s.includes('windows-31j') || s.includes('x-sjis')) return 'Shift_JIS';
  if (s.includes('euc-jp') || s.includes('eucjp')) return 'EUC-JP';
  if (s.includes('iso-2022-jp')) return 'ISO-2022-JP';
  if (s.includes('utf-8') || s.includes('utf8')) return 'UTF-8';
  return null;
};

export const sniffCharset_ = (headText) => {
  const m = String(headText || '').match(/charset\s*=\s*["']?\s*([a-zA-Z0-9._-]+)/i);
  return m ? normalizeCharset_(m[1]) : null;
};

export const headerCharset_ = (res) => {
  try {
    const headers = (res && res.getHeaders && res.getHeaders()) || {};
    return normalizeCharset_(headers['Content-Type'] || headers['content-type'] || '');
  } catch (e) {
    return null;
  }
};

export const decodeBody_ = (blob, headerCharset) => {
  try {
    let charset = normalizeCharset_(headerCharset) || null;
    if (!charset) {
      let probe = '';
      try { probe = blob.getDataAsString('UTF-8').slice(0, OG_SCAN_LIMIT); } catch (e) { /* ignore */ }
      charset = sniffCharset_(probe);
    }
    return blob.getDataAsString(charset || 'UTF-8');
  } catch (e) {
    try { return blob.getDataAsString('UTF-8'); } catch (e2) { return ''; }
  }
};

// Keep this JSON out of article-cache's top-level snapshot scan and prune.
const getDriveOgCacheFolder_ = (create = false) => {
  const parent = getArticleCacheFolder_();
  const folders = parent.getFoldersByName(OG_DRIVE_CACHE_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return create ? parent.createFolder(OG_DRIVE_CACHE_FOLDER_NAME) : null;
};

const parseDriveOgCache_ = (file) => {
  const entries = JSON.parse(file.getBlob().getDataAsString('UTF-8'));
  if (!entries || typeof entries !== 'object' || Array.isArray(entries)) throw new Error('Invalid OGP cache JSON');
  return entries;
};

const readDriveOgCache_ = () => {
  try {
    const folder = getDriveOgCacheFolder_();
    if (!folder) return {};
    const files = folder.getFilesByName(OG_DRIVE_CACHE_FILE_NAME);
    return files.hasNext() ? parseDriveOgCache_(files.next()) : {};
  } catch (e) {
    log_(`Link-card OGP cache read failed: ${e.message}`);
    return {};
  }
};

// Merge under a short lock so concurrent conversions do not lose each
// other's URLs. Network fetches stay outside the lock.
const storeDriveOgCache_ = (updates) => {
  if (!Object.keys(updates).length) return;
  try {
    const lock = LockService.getScriptLock();
    if (!lock.tryLock(1000)) return;
    try {
      const folder = getDriveOgCacheFolder_(true);
      const files = folder.getFilesByName(OG_DRIVE_CACHE_FILE_NAME);
      const file = files.hasNext() ? files.next() : null;
      // Do not replace the whole cache if an existing file cannot be read.
      const latest = file ? parseDriveOgCache_(file) : {};
      Object.keys(updates).forEach((key) => {
        if (!(latest[key] && latest[key].fetchedAt > updates[key].fetchedAt)) latest[key] = updates[key];
      });
      const payload = JSON.stringify(latest);
      if (file) file.setContent(payload);
      else folder.createFile(OG_DRIVE_CACHE_FILE_NAME, payload, MimeType.PLAIN_TEXT);
    } finally {
      lock.releaseLock();
    }
  } catch (e) {
    log_(`Link-card OGP cache write failed: ${e.message}`);
  }
};

const hasOgData_ = (data) => data && (data.title || data.image);

export const resolveOgData_ = (urls) => {
  const result = {};
  try {
    if (!urls.length) return result;
    const cache = CacheService.getScriptCache();
    // Reuse the hot-key generation so a card format change invalidates
    // that URL's old Drive entry too.
    const keyByUrl = new Map(urls.map((url) => [url, ogCacheKey_(url)]));
    const putOgCache_ = (url, data, ttl = OG_CACHE_TTL) => {
      try { cache.put(keyByUrl.get(url), JSON.stringify(data), ttl); } catch (e) { /* ignore */ }
    };
    let cached = {};
    try { cached = cache.getAll([...keyByUrl.values()]) || {}; } catch (e) { /* fall through to Drive */ }
    const coldUrls = [];
    const failed = new Set();
    keyByUrl.forEach((key, url) => {
      const raw = cached[key];
      if (raw) {
        try {
          const data = JSON.parse(raw);
          if (hasOgData_(data)) {
            result[url] = data;
            return;
          }
          if (data && typeof data === 'object' && !Array.isArray(data) && Object.keys(data).length === 0) failed.add(url);
        } catch (e) { /* fall through to Drive */ }
      }
      coldUrls.push(url);
    });
    if (!coldUrls.length) return result;

    // Read Drive only if there is no usable hot entry. Seed a fresh entry
    // for at most its time left, and use stale data while retrying or during
    // the short negative-cache window. Never rewrite a failed refresh to Drive.
    const persisted = readDriveOgCache_();
    const now = Date.now();
    const misses = coldUrls.filter((url) => {
      const entry = persisted[keyByUrl.get(url)];
      if (entry && entry.url === url && Number.isFinite(entry.fetchedAt) && entry.fetchedAt <= now && hasOgData_(entry.data)) {
        const freshFor = Math.floor((entry.fetchedAt + OG_DRIVE_FRESH_MS - now) / 1000);
        result[url] = entry.data;
        if (freshFor > 0) {
          putOgCache_(url, entry.data, Math.min(OG_CACHE_TTL, freshFor));
          return false;
        }
      }
      return !failed.has(url);
    });
    if (!misses.length) return result;
    if (preCacheRunDeadline_ && Date.now() > preCacheRunDeadline_) {
      // Inside a preCacheAll run past its overall deadline:
      // keep whatever the caches already gave and fetch nothing.
      // The URLs are not failure-cached, so the next run (or an
      // on-demand conversion) resolves them normally.
      log_(`OG resolve deferred to next run (overall deadline): ${misses.length} URL(s)`);
      return result;
    }

    // Tier 2: the shared OGP API (ogp-api-gas), when its base URL is
    // set in the OGP_API_BASE_URL script property. The API's own
    // cache is kept warm by a 6-hour trigger, so this is normally a
    // few fast batched GETs; whatever it returns is written back to
    // the local cache. If the API call itself fails, fall through to
    // the direct batched fetch below.
    let apiData = null;
    try {
      apiData = fetchOgDataFromApi_(misses);
    } catch (e) {
      log_(`OG API lookup failed: ${e.message}`);
    }
    // URLs no tier has resolved yet. Whatever is left at the end is
    // failure-cached briefly, exactly as before; the ze final
    // tier below gets its chance first.
    const unresolved = new Set(misses);
    if (apiData) {
      misses.forEach((url) => {
        const d = apiData[url];
        if (hasOgData_(d)) {
          result[url] = { title: d.title || '', image: d.image || '', description: d.description || '' };
          unresolved.delete(url);
        }
        // The API answered but has no data for this URL: do not refetch
        // the origin directly (that is what the API tier is for); the
        // URL stays unresolved for the final tier.
      });
    } else {

    // Fetch in batches with an overall time budget. A single fetchAll
    // over every miss makes the whole conversion hostage to the slowest
    // or hanging host, and when the batch throws, the per-URL fallback
    // turns serial (hundreds of links then blow the execution limit —
    // seen 2026-11-06 with a 203-link article that never finished).
    // Batching contains a failure to its batch, and once the budget is
    // spent the remaining URLs are failure-cached without fetching, so
    // the conversion always finishes; later conversions and the
    // pre-cache trigger keep warming the per-URL cache.
    const deadline = preCacheRunDeadline_
      ? Math.min(Date.now() + OG_RESOLVE_BUDGET_MS, preCacheRunDeadline_)
      : Date.now() + OG_RESOLVE_BUDGET_MS;
    const storeResult_ = (url, data) => {
      if (hasOgData_(data)) {
        result[url] = data;
        unresolved.delete(url);
      }
      // No usable OG data (or the fetch failed / was skipped): the URL
      // stays unresolved; the final tier runs next, and whatever is
      // still left afterwards is failure-cached there.
    };
    for (let b = 0; b < misses.length; b += OG_FETCH_BATCH_SIZE) {
      const batch = misses.slice(b, b + OG_FETCH_BATCH_SIZE);
      if (Date.now() > deadline) {
        log_(`OG resolve budget exceeded: skipping ${batch.length} URL(s)`);
        batch.forEach((url) => storeResult_(url, null));
        continue;
      }
      const requests = batch.map((url) => ({
        url,
        headers: {
          Range: 'bytes=0-65535',
          'User-Agent': 'Mozilla/5.0 (compatible; blog-gas link-card)',
        },
        muteHttpExceptions: true,
        followRedirects: true,
      }));
      let responses = [];
      try {
        responses = meteredFetchAll_(requests) || [];
      } catch (e) {
        // One unreachable URL can make the whole batch throw. Fall back
        // to per-URL fetches for this batch only, still under the budget.
        log_(`OG fetchAll failed: ${e.message}`);
        responses = requests.map((req) => {
          if (Date.now() > deadline) return null;
          try {
            return meteredFetch_(req.url, req);
          } catch (fetchError) {
            log_(`OG fetch failed: ${req.url} (${fetchError.message})`);
            return null;
          }
        });
      }
      batch.forEach((url, i) => {
        let data = null;
        try {
          const res = responses[i];
          if (res && res.getResponseCode() >= 200 && res.getResponseCode() < 300) {
            data = parseOgData_(decodeBody_(res.getBlob(), headerCharset_(res)), url);
            if (data && !data.title && !data.image) log_(`OG no data: ${url}`);
          } else if (res) {
            log_(`OG fetch status ${res.getResponseCode()}: ${url}`);
          }
        } catch (e) {
          data = null;
        }
        storeResult_(url, data);
      });
    }
    }

    // Final tier: the home server (ze), for the URLs no other tier
    // could resolve (sites that reject the direct fetch and the shared
    // OGP API, e.g. tabelog). Asynchronous by design: results the ze
    // batch already fetched are imported from its published cache
    // JSON, and URLs it has not fetched yet are only *requested* —
    // this conversion keeps the stale card or plain link. Whatever
    // is still unresolved is failure-cached briefly,
    // so repeated conversions do not re-request right away.
    let stillUnresolved = misses.filter((url) => unresolved.has(url));
    try {
      if (!(preCacheRunDeadline_ && Date.now() > preCacheRunDeadline_)) {
        stillUnresolved = resolveOgViaZe_(stillUnresolved, result, cache);
      }
    } catch (e) {
      log_(`OG ze resolution failed: ${e.message}`);
    }
    const failures = new Set(stillUnresolved);
    const updates = {};
    // Use lookup start time so a slow earlier refresh cannot overwrite a
    // newer concurrent one. The cache TTL is only six hours either way.
    const fetchedAt = now;
    misses.forEach((url) => {
      if (failures.has(url)) {
        putOgCache_(url, {}, OG_FAILURE_CACHE_TTL);
        return;
      }
      const data = result[url];
      putOgCache_(url, data);
      updates[keyByUrl.get(url)] = { url, fetchedAt, data };
    });
    storeDriveOgCache_(updates);
    return result;
  } catch (e) {
    log_(`OG resolve failed: ${e.message}`);
    return result;
  }
};

/**
 * Ask the shared OGP API for many URLs at once. Returns null when the
 * API is not configured (OGP_API_BASE_URL unset); throws when it is
 * configured but unreachable or answers an error, so the caller can
 * fall back to direct fetching. URLs travel in a `urls` query
 * parameter joined by '|' (each URL percent-encoded), chunked so
 * every GET stays well under URL length limits, and all chunks go
 * out in a single parallel fetchAll.
 */
export const fetchOgDataFromApi_ = (urls) => {
  const base = scriptProperty_('OGP_API_BASE_URL').replace(/\/+$/, '');
  if (!base) return null;
  const chunks = [];
  let current = [];
  let currentLen = 0;
  urls.forEach((url) => {
    const len = encodeURIComponent(url).length + 1;
    if (current.length && currentLen + len > OGP_API_CHUNK_CHARS) {
      chunks.push(current);
      current = [];
      currentLen = 0;
    }
    current.push(url);
    currentLen += len;
  });
  if (current.length) chunks.push(current);
  const requests = chunks.map((chunk) => ({
    // The separator must be percent-encoded: UrlFetchApp rejects a raw '|'
    // in the request URL ("Invalid argument"). The API decodes %7C back to
    // '|' when parsing the parameter, so the split still works server-side.
    url: `${base}?urls=${chunk.map((u) => encodeURIComponent(u)).join('%7C')}`,
    muteHttpExceptions: true,
    followRedirects: true,
  }));
  const responses = meteredFetchAll_(requests) || [];
  const result = {};
  responses.forEach((res) => {
    if (!res || res.getResponseCode() !== 200) {
      throw new Error(`OGP API status ${res ? res.getResponseCode() : 'no response'}`);
    }
    const parsed = JSON.parse(res.getContentText());
    Object.assign(result, (parsed && parsed.results) || {});
  });
  return result;
};

/** -----------------------------
 *  Home server (ze) OG tier (final tier): some sites reject both
 *  the direct UrlFetch and the shared OGP API (tabelog is the known
 *  case), but the home server can fetch them from its residential
 *  IP. The flow is asynchronous, built on altd: a GET to
 *  <OGP_ZE_REQUEST_BASE_URL property>/<encodeURIComponent(url)>
 *  (X-Api-Token gate, token in the HOME_API_TOKEN script property)
 *  only *queues* the
 *  URL; a batch on ze fetches it within minutes and publishes all
 *  results as one JSON file (ogp-cache.json, no auth — it holds
 *  only public pages' OG data). This tier therefore (1) imports
 *  whatever ze already knows into the local OG cache, and
 *  (2) queues requests for the rest, capped per run. A URL cards
 *  from the next conversion after ze fetched it; the blog's daily
 *  cycle makes that delay harmless.
 *  ----------------------------- */
// One OG field as text. OG payloads arrive as JSON from other
// services (the OGP API, ze's published cache, the ROOM collects
// data), so a field can be any JSON value: strings pass, scalars
// stringify (the treatment descriptions always had), and anything
// else reads as empty — including a JSON object whose `toString`
// is not callable, which String() throws on.
const ogText_ = (value) => (typeof value === 'string' ? value
  : (typeof value === 'number' || typeof value === 'boolean') && value ? String(value) : '');

export const zeOgEntryToData_ = (entry) => {
  if (!entry || entry.status !== 'ok') return null;
  const title = ogText_(entry.title);
  const image = ogText_(entry.image);
  const description = ogText_(entry.description).slice(0, OG_DESCRIPTION_LIMIT);
  if (!title && !image) return null;
  return { title, image, description };
};

/**
 * Import ze's published OG cache into the local OG cache. Runs at
 * most once per ZE_OGP_SYNC_TTL seconds (throttled through the
 * cache itself) unless `force` is set. Entries already present in
 * the local cache are left alone — a locally fresher value wins.
 * Returns how many entries were imported.
 */
export const syncOgpCache_ = (cache, force) => {
  const cacheUrl = scriptProperty_(ZE_OGP_CACHE_URL_PROPERTY);
  if (!cacheUrl) return 0;
  const now = Date.now();
  if (!force) {
    let last = 0;
    try { last = Number(cache.get(ZE_OGP_SYNC_KEY) || 0); } catch (e) { /* treat as never synced */ }
    if (last && now - last < ZE_OGP_SYNC_TTL * 1000) return 0;
  }
  let parsed = null;
  try {
    const res = meteredFetch_(cacheUrl, { muteHttpExceptions: true });
    if (res && res.getResponseCode() === 200) parsed = JSON.parse(res.getContentText());
  } catch (e) {
    log_(`OG ze sync failed: ${e.message}`);
  }
  try { cache.put(ZE_OGP_SYNC_KEY, String(now), ZE_OGP_SYNC_TTL); } catch (e) { /* ignore */ }
  const entries = (parsed && parsed.entries) || {};
  let imported = 0;
  Object.keys(entries).forEach((url) => {
    const data = zeOgEntryToData_(entries[url]);
    if (!data) return;
    const key = ogCacheKey_(url);
    try {
      if (cache.get(key)) return;
      cache.put(key, JSON.stringify(data), OG_CACHE_TTL);
      imported++;
    } catch (e) { /* ignore */ }
  });
  if (imported) log_(`OG ze sync: imported ${imported} entr${imported === 1 ? 'y' : 'ies'}`);
  return imported;
};

/** Trigger target: import ze's OG cache now, ignoring the throttle. */
export const syncOgpCache = () => {
  syncOgpCache_(CacheService.getScriptCache(), true);
};

/** Queue one URL for fetching on ze. The response carries nothing. */
export const triggerOgpFetch_ = (url, token, requestBase) => {
  meteredFetch_(`${requestBase}/${encodeURIComponent(url)}`, {
    headers: { 'X-Api-Token': token },
    muteHttpExceptions: true,
  });
};

/**
 * Run the ze tier over `urls`: import ze's cache, resolve whatever
 * it already knows into `result`, then queue fetch requests for
 * the rest (only when HOME_API_TOKEN and OGP_ZE_REQUEST_BASE_URL
 * are set — without the token the request gate on ze would reject
 * them anyway). Returns the
 * URLs that are still unresolved; the caller failure-caches them
 * briefly, which also paces the re-requests.
 */
export const resolveOgViaZe_ = (urls, result, cache) => {
  if (!urls.length) return urls;
  syncOgpCache_(cache);
  const keys = urls.map(ogCacheKey_);
  const cached = cache.getAll(keys) || {};
  const remaining = [];
  urls.forEach((url, idx) => {
    const raw = cached[keys[idx]];
    if (raw) {
      try {
        const data = JSON.parse(raw);
        if (data && (data.title || data.image)) {
          result[url] = data;
          return;
        }
      } catch (e) { /* fall through: stays unresolved */ }
    }
    remaining.push(url);
  });
  if (!remaining.length) return remaining;
  const token = scriptProperty_('HOME_API_TOKEN');
  const requestBase = scriptProperty_(ZE_OGP_REQUEST_BASE_PROPERTY);
  if (!token || !requestBase) return remaining;
  let requested = 0;
  remaining.forEach((url) => {
    if (requested >= ZE_OGP_MAX_PER_RUN) return;
    // ze accepts at most 1024 decoded characters per path segment.
    if (url.length > ZE_OGP_MAX_URL_LENGTH) return;
    requested++;
    try {
      triggerOgpFetch_(url, token, requestBase);
    } catch (e) {
      log_(`OG ze request failed: ${url} (${e.message})`);
    }
  });
  if (requested) log_(`OG ze tier: requested ${requested} fetch(es)`);
  return remaining;
};

/** -----------------------------
 *  Rakuten ROOM cards: room.rakuten.co.jp rejects UrlFetch from GAS
 *  (403, blocked by egress IP — verified 2026-11-03), so ROOM post
 *  cards are built from the collects data that the ROOM sync already
 *  publishes (the same source the "List of stuff" sheet is built
 *  from). The data server base URL lives in the ROOM_DATA_BASE_URL
 *  script property, never in source. The collects data refreshes
 *  daily, so a brand-new post can take a day to become cardable.
 *  ----------------------------- */
export const ROOM_MAP_CACHE_KEY = 'og:roommap:v1';

export const roomPostId_ = (url) => {
  const m = String(url || '').match(/^https:\/\/room\.rakuten\.co\.jp\/[^/]+\/(\d+)\/?(?:[?#].*)?$/);
  return m ? m[1] : null;
};

export const roomOgFromCollect_ = (collect) => {
  if (!collect) return null;
  const item = collect.item || {};
  const title = ogText_(collect.name) || ogText_(item.name);
  const image = ogText_(item.picture && item.picture.url) || ogText_(collect.image_top && collect.image_top.url);
  const description = ogText_(collect.content).slice(0, OG_DESCRIPTION_LIMIT);
  if (!title && !image) return null;
  return { title, image, description };
};

export const fetchRoomOgMap_ = (baseUrl) => {
  const base = String(baseUrl || '').replace(/\/+$/, '');
  const collectionsRes = meteredFetch_(`${base}/collections.json`, { muteHttpExceptions: true });
  if (collectionsRes.getResponseCode() !== 200) {
    throw new Error(`collections.json status ${collectionsRes.getResponseCode()}`);
  }
  const collections = (JSON.parse(collectionsRes.getContentText()) || {}).data || [];
  const requests = collections.map((c) => ({ url: `${base}/collects_${c.id}.json`, muteHttpExceptions: true }));
  const responses = requests.length ? (meteredFetchAll_(requests) || []) : [];
  const map = {};
  responses.forEach((res) => {
    if (!res || res.getResponseCode() !== 200) return;
    const collects = (JSON.parse(res.getContentText()) || {}).data || [];
    collects.forEach((collect) => {
      const og = roomOgFromCollect_(collect);
      if (og && collect.id) map[String(collect.id)] = og;
    });
  });
  return map;
};

export const getRoomOgMap_ = () => {
  const base = PropertiesService.getScriptProperties().getProperty('ROOM_DATA_BASE_URL');
  if (!base) return null;
  const cache = CacheService.getScriptCache();
  const raw = cache.get(ROOM_MAP_CACHE_KEY);
  if (raw) {
    try { return JSON.parse(raw); } catch (e) { /* refetch below */ }
  }
  const map = fetchRoomOgMap_(base);
  try { cache.put(ROOM_MAP_CACHE_KEY, JSON.stringify(map), OG_CACHE_TTL); } catch (e) { /* best-effort */ }
  return map;
};

export const resolveRoomOgData_ = (urls) => {
  const result = {};
  try {
    const targets = (urls || []).filter((u) => roomPostId_(u));
    if (!targets.length) return result;
    const map = getRoomOgMap_();
    if (!map) return result;
    targets.forEach((url) => {
      const og = map[roomPostId_(url)];
      if (og) result[url] = og;
    });
    log_(`OG room targets: ${targets.length} (resolved: ${Object.keys(result).length})`);
    return result;
  } catch (e) {
    log_(`OG room resolve failed: ${e.message}`);
    return result;
  }
};

// A [[画像グレーアウト]] marker paragraph flags the link card or
// image that follows it for graying out. Like the tag and music
// markers, the marker itself never reaches the markdown.
export const parseGrayoutMarker_ = (text) => {
  if (typeof text !== 'string') return null;
  return /^\[\[\s*画像グレーアウト\s*\]\]$/.test(text.trim()) ? true : null;
};

export const isGrayoutMarkerElement_ = (el) => markerFromElement_(el, parseGrayoutMarker_) !== null;

export const linkCardMarkdown_ = (url, og) => {
  if (!og || (!og.title && !og.image)) return null;
  // OG text can carry blank lines (SpeakerDeck descriptions end with
  // "\r\n\r\n<event URL>"); left as-is, the markdown renderer splits
  // the card HTML at the blank line and an empty box appears.
  const oneLine = (value) => ogText_(value).replace(/\s+/g, ' ').trim();
  const title = oneLine(og.title) || oneLine(url);
  const img = og.image ? `<img class="link-card-image" src="${escapeXml_(og.image)}" alt="">` : '';
  const description = og.description ? oneLine(og.description) : '';
  const desc = og.description ? `<span class="link-card-description">${escapeXml_(description)}</span>` : '';
  const domainMatch = String(url).match(/^https?:\/\/([^/]+)/);
  const domain = domainMatch ? domainMatch[1] : '';
  const cardClass = grayoutCardUrls_[url] ? 'link-card is-grayout' : 'link-card';
  return `<a class="${cardClass}" href="${escapeXml_(url)}" target="_blank" rel="noopener noreferrer">${img}<span class="link-card-body"><span class="link-card-title">${escapeXml_(title)}</span>${desc}<span class="link-card-domain">${escapeXml_(domain)}</span></span></a>\n`;
};

/** -----------------------------
 *  Docs API fallback conversion: some Docs cannot be opened
 *  through DocumentApp at all. A Doc produced by HTML/Word
 *  conversion carries a Word-style theme (colored headings,
 *  Calibri/Cambria, 90pt margins) and DocumentApp.openById
 *  throws "Unexpected error while getting the method or
 *  property openById on object DocumentApp" for it — observed
 *  2026-12-08, and reproduced with the content deleted and the
 *  margins fixed, so the named styles are the cause and the
 *  Docs API cannot rewrite them. The same Doc reads fine
 *  through the Docs API, so conversion falls back to the API's
 *  structural JSON and mirrors docBodyToMarkdown_ (markers,
 *  code fences, link cards, lists, tables, inline images).
 *  When even that fails, the previous snapshot is served stale
 *  instead of erroring, flagged so callers never store it back
 *  as fresh.
 *  ----------------------------- */
export const DOCS_API_BASE_URL = 'https://docs.googleapis.com/v1/documents/';

export const fetchDocsApiDocument_ = (id) => {
  const res = meteredFetch_(`${DOCS_API_BASE_URL}${encodeURIComponent(id)}`, {
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    throw new Error(`Docs API HTTP ${res.getResponseCode()}`);
  }
  return JSON.parse(res.getContentText());
};

// Plain text of an API paragraph, or null when it holds a
// non-text element (an inline image, say) — the same shape
// check paragraphPlainText_ makes for DocumentApp paragraphs.
export const apiParagraphPlainText_ = (p) => {
  let text = '';
  for (const el of (p && p.elements) || []) {
    if (!el.textRun) return null;
    text += el.textRun.content || '';
  }
  return text.replace(/\r/g, '');
};

export const apiStandaloneLinkUrl_ = (p) => {
  let text = '';
  let linkUrl = null;
  let hasUnlinkedText = false;
  for (const el of (p && p.elements) || []) {
    if (!el.textRun) return null;
    const chunk = el.textRun.content || '';
    if (!chunk) continue;
    text += chunk;
    if (!chunk.trim()) continue;
    const link = el.textRun.textStyle && el.textRun.textStyle.link
      ? el.textRun.textStyle.link.url : null;
    if (!link) hasUnlinkedText = true;
    else if (linkUrl && linkUrl !== link) return null;
    else linkUrl = link;
  }
  const trimmed = text.trim();
  if (!trimmed) return null;
  if (!hasUnlinkedText && linkUrl && trimmed === linkUrl && /^https?:\/\//.test(linkUrl)) return linkUrl;
  if (!linkUrl && /^https?:\/\/\S+$/.test(trimmed)) return trimmed;
  return null;
};

// An inline image from the API JSON: fetch its contentUri and
// export the blob exactly like a DocumentApp inline image, so
// the snapshot references the same Drive-hosted copy either way.
export const apiImageToMarkdown_ = (inlineObjectId, docJson, grayout = false) => {
  try {
    const obj = docJson.inlineObjects
      && docJson.inlineObjects[inlineObjectId]
      && docJson.inlineObjects[inlineObjectId].inlineObjectProperties
      && docJson.inlineObjects[inlineObjectId].inlineObjectProperties.embeddedObject;
    const contentUri = obj && obj.imageProperties && obj.imageProperties.contentUri;
    if (!contentUri) return '';
    const res = meteredFetch_(contentUri, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) {
      log_(`Image fetch failed: HTTP ${res.getResponseCode()}`);
      return '';
    }
    const url = exportImageBlob_(res.getBlob());
    const alt = ((obj.description || obj.title || '')).replace(/[\[\]\n]/g, ' ').trim();
    if (grayout) return `\n\n<img class="is-grayout" src="${escapeXml_(url)}" alt="${escapeXml_(alt)}">\n\n`;
    return `\n\n![${alt}](${url})\n\n`;
  } catch (e) {
    log_(`Image export failed: ${e.message}`);
    return '';
  }
};

// Bold/italic/links of an API paragraph as Markdown, mirroring
// paragraphTextWithInlineStyles_ (adjacent same-style runs stay
// inside one pair of markers; backtick pairs become code spans).
export const apiParagraphInlineToMarkdown_ = (p, docJson, grayoutImage = false) => {
  const out = [];
  let openKey = '';
  let openLink = null;
  const closeInline = () => {
    if (openKey === 'link') out.push(`](${openLink})`);
    else if (openKey === 'bi') out.push('***');
    else if (openKey === 'b') out.push('**');
    else if (openKey === 'i') out.push('*');
    openKey = '';
    openLink = null;
  };
  const openInline = (key, link) => {
    if (key === 'link') out.push('[');
    else if (key === 'bi') out.push('***');
    else if (key === 'b') out.push('**');
    else if (key === 'i') out.push('*');
    openKey = key;
    openLink = link || null;
  };
  for (const el of (p && p.elements) || []) {
    if (el.inlineObjectElement) {
      closeInline();
      out.push(apiImageToMarkdown_(el.inlineObjectElement.inlineObjectId, docJson, grayoutImage));
      continue;
    }
    if (el.horizontalRule) {
      closeInline();
      out.push('\n---\n');
      continue;
    }
    if (!el.textRun) continue;
    const style = el.textRun.textStyle || {};
    const link = style.link ? style.link.url : null;
    const key = link ? 'link' : style.bold && style.italic ? 'bi'
      : style.bold ? 'b' : style.italic ? 'i' : '';
    const chunk = (el.textRun.content || '').replace(/\r/g, '').replace(/\n$/, '');
    if (!chunk) continue;
    for (const seg of splitCodeSpans_(chunk)) {
      if (seg.code) {
        closeInline();
        out.push(`\`${seg.text}\``);
        continue;
      }
      const text = escapeMdInline_(seg.text);
      if (!text) continue;
      if (key !== openKey || (key === 'link' && link !== openLink)) {
        closeInline();
        if (key) openInline(key, link);
      }
      out.push(text);
    }
  }
  closeInline();
  return out.join('');
};

export const apiTableToMarkdown_ = (table) => {
  const rows = (table && table.tableRows) || [];
  if (!rows.length) return '';
  const matrix = rows.map((row) => (row.tableCells || []).map((cell) =>
    escapeMdTable_(((cell.content || [])
      .map((c) => (c.paragraph ? (apiParagraphPlainText_(c.paragraph) || '') : ''))
      .join(' ')).replace(/\n+/g, ' ').trim())));
  const maxCols = Math.max(...matrix.map((row) => row.length));
  const normalized = matrix.map((row) => [...row, ...Array(maxCols - row.length).fill('')]);
  const [header, ...rest] = normalized;
  return [
    `| ${header.join(' | ')} |`,
    `| ${Array(maxCols).fill('---').join(' | ')} |`,
    ...rest.map((row) => `| ${row.join(' | ')} |`),
    '',
    '',
  ].join('\n');
};

export const apiHeadingPrefix_ = (namedStyleType) => ({
  HEADING_1: '#',
  HEADING_2: '##',
  HEADING_3: '###',
  HEADING_4: '####',
  HEADING_5: '#####',
  HEADING_6: '######',
}[namedStyleType] || '');

export const apiListBullet_ = (docJson, bullet) => {
  const levels = docJson.lists && bullet && docJson.lists[bullet.listId]
    && docJson.lists[bullet.listId].listProperties
    && docJson.lists[bullet.listId].listProperties.nestingLevels;
  const level = levels && levels[bullet.nestingLevel || 0];
  const glyphType = (level && level.glyphType) || '';
  return /DECIMAL|ALPHA|ROMAN/.test(glyphType) ? '1.' : '-';
};

// The Docs API counterpart of docBodyToMarkdown_: same marker,
// code-fence, grayout and link-card handling over the API's
// structural JSON instead of DocumentApp elements.
export const docsApiDocToMarkdown_ = (docJson) => {
  const content = (docJson.body && docJson.body.content) || [];
  ogDataByUrl_ = {};
  grayoutCardUrls_ = {};
  try {
    const urls = [];
    content.forEach((c, idx) => {
      if (!c.paragraph) return;
      const url = apiStandaloneLinkUrl_(c.paragraph);
      if (url && !urls.includes(url)) urls.push(url);
      if (parseGrayoutMarker_(apiParagraphPlainText_(c.paragraph)) && idx + 1 < content.length) {
        const next = content[idx + 1];
        if (next.paragraph) {
          const nextUrl = apiStandaloneLinkUrl_(next.paragraph);
          if (nextUrl) grayoutCardUrls_[nextUrl] = true;
        }
      }
    });
    if (urls.length) log_(`OG targets: ${urls.length} (${urls.join(', ')})`);
    const roomUrls = urls.filter((u) => roomPostId_(u));
    const otherUrls = urls.filter((u) => !roomPostId_(u));
    ogDataByUrl_ = { ...resolveOgData_(otherUrls), ...resolveRoomOgData_(roomUrls) };
  } catch (e) {
    log_(`OG pre-resolve failed: ${e.message}`);
    ogDataByUrl_ = {};
    grayoutCardUrls_ = {};
  }
  const out = [];
  let codeLines = null;
  let codeFence = '';
  const closeCodeBlock = () => {
    out.push(`${codeFence}\n${codeLines.join('\n')}\n\`\`\`\n`);
    codeLines = null;
  };
  content.forEach((c, idx) => {
    if (codeLines) {
      const raw = c.paragraph ? apiParagraphPlainText_(c.paragraph) : null;
      if (raw !== null && raw.trim() === '```') {
        closeCodeBlock();
        return;
      }
      codeLines.push(raw === null ? '' : raw.replace(/\n$/, ''));
      return;
    }
    if (!c.paragraph) {
      if (c.table) out.push(apiTableToMarkdown_(c.table));
      return;
    }
    const p = c.paragraph;
    const raw = apiParagraphPlainText_(p);
    if (raw !== null && /^```[^\s`]*$/.test(raw.trim())) {
      codeLines = [];
      codeFence = raw.trim();
      return;
    }
    if (parseTagMarker_(raw) !== null) { out.push(''); return; }
    if (parseGrayoutMarker_(raw)) { out.push(''); return; }
    const music = parseMusicMarker_(raw);
    if (music) { out.push(`${musicTrackMarkdown_(music)}\n`); return; }
    const grayoutImage = idx > 0 && content[idx - 1].paragraph
      && !!parseGrayoutMarker_(apiParagraphPlainText_(content[idx - 1].paragraph));
    const text = apiParagraphInlineToMarkdown_(p, docJson, grayoutImage).trim();
    if (!text) { out.push(''); return; }
    if (p.bullet) {
      const indent = '  '.repeat(p.bullet.nestingLevel || 0);
      out.push(`${indent}${apiListBullet_(docJson, p.bullet)} ${text}\n`);
      return;
    }
    const prefix = apiHeadingPrefix_(p.paragraphStyle && p.paragraphStyle.namedStyleType);
    if (prefix) { out.push(`${prefix} ${text}\n`); return; }
    const linkUrl = apiStandaloneLinkUrl_(p);
    if (linkUrl && ogDataByUrl_[linkUrl]) {
      const card = linkCardMarkdown_(linkUrl, ogDataByUrl_[linkUrl]);
      if (card) { out.push(card); return; }
    }
    out.push(`${text}\n`);
  });
  if (codeLines) closeCodeBlock();
  ogDataByUrl_ = {};
  grayoutCardUrls_ = {};
  return `${out.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`;
};

export const extractApiDocTags_ = (docJson) => {
  for (const c of (docJson.body && docJson.body.content) || []) {
    if (!c.paragraph) continue;
    const tags = parseTagMarker_(apiParagraphPlainText_(c.paragraph));
    if (tags) return tags;
  }
  return [];
};

export const convertArticleViaDocsApi_ = (id, title) => {
  const docJson = fetchDocsApiDocument_(id);
  return {
    id,
    title: title || docJson.title,
    markdown: docsApiDocToMarkdown_(docJson),
    tags: extractApiDocTags_(docJson),
  };
};

// Drive HTML export tier: the Docs API tier above needs the
// Google Docs API enabled in the script's Google Cloud project,
// which the default Apps Script project does not have (403
// SERVICE_DISABLED, observed 2026-12-08 in both blog-gas
// projects). Drive export needs no such enablement — the Drive
// scope is already authorized — so a Doc neither DocumentApp
// nor the Docs API can read is converted from its HTML export.
// The export carries structure in tags (p, h1-h6, ul/ol/li,
// table) and inline style in style attributes (font-weight,
// font-style), links in href, and images as data URIs.
export const htmlAttr_ = (attrs, name) => {
  const m = String(attrs || '').match(new RegExp(`${name}\\s*=\\s*"([^"]*)"|${name}\\s*=\\s*'([^']*)'`, 'i'));
  return m ? decodeHtmlEntities_(m[1] !== undefined ? m[1] : m[2]) : '';
};

export const htmlExportBlocks_ = (html) => {
  const bodyMatch = String(html || '').match(/<body[^>]*>([\s\S]*)<\/body>/i);
  const body = bodyMatch ? bodyMatch[1] : String(html || '');
  const blocks = [];
  const listStack = [];
  let block = null;
  let table = null;
  let row = null;
  const styleStack = [];
  const currentStyle = () => styleStack.reduce((acc, s) => ({ ...acc, ...s }), {});
  const finishBlock = () => {
    if (!block) return;
    block.plain = block.runs.map((r) => r.text || '').join('');
    if (table && block.kind === 'cell') {
      row.push(block.plain.replace(/\s+/g, ' ').trim());
    } else if (block.plain.trim() || block.runs.some((r) => r.image)) {
      blocks.push(block);
    } else {
      blocks.push({ ...block, plain: '', runs: [] });
    }
    block = null;
  };
  const tokenRe = /<(\/?)([a-zA-Z][a-zA-Z0-9]*)((?:[^>"']|"[^"]*"|'[^']*')*)\/?>|([^<]+)/g;
  let m;
  while ((m = tokenRe.exec(body)) !== null) {
    if (m[4] !== undefined) {
      if (block) {
        const text = decodeHtmlEntities_(m[4]);
        if (text) block.runs.push({ text, ...currentStyle() });
      }
      continue;
    }
    const closing = m[1] === '/';
    const tag = m[2].toLowerCase();
    const attrs = m[3] || '';
    if (!closing && (tag === 'p' || /^h[1-6]$/.test(tag))) {
      // A paragraph inside a table cell is the cell's content,
      // not a new block.
      if (block && block.kind === 'cell') continue;
      finishBlock();
      block = { kind: tag === 'p' ? 'p' : 'heading', level: tag === 'p' ? 0 : Number(tag[1]), runs: [] };
    } else if (!closing && (tag === 'ul' || tag === 'ol')) {
      listStack.push(tag);
    } else if (closing && (tag === 'ul' || tag === 'ol')) {
      listStack.pop();
    } else if (!closing && tag === 'li') {
      finishBlock();
      block = {
        kind: 'li',
        bullet: listStack[listStack.length - 1] === 'ol' ? '1.' : '-',
        nestingLevel: Math.max(0, listStack.length - 1),
        runs: [],
      };
    } else if (!closing && tag === 'table') {
      finishBlock();
      table = [];
    } else if (!closing && tag === 'tr' && table) {
      row = [];
    } else if (closing && tag === 'tr' && table && row) {
      table.push(row);
      row = null;
    } else if (!closing && (tag === 'td' || tag === 'th') && table) {
      finishBlock();
      block = { kind: 'cell', runs: [] };
    } else if (closing && tag === 'table' && table) {
      finishBlock();
      blocks.push({ kind: 'table', rows: table, plain: '', runs: [] });
      table = null;
    } else if (closing && (tag === 'p' || tag === 'li' || /^h[1-6]$/.test(tag) || tag === 'td' || tag === 'th')) {
      if (tag === 'p' && block && block.kind === 'cell') continue;
      finishBlock();
    } else if (!closing && tag === 'br') {
      if (block) block.runs.push({ text: '\n', ...currentStyle() });
    } else if (!closing && tag === 'hr') {
      finishBlock();
      blocks.push({ kind: 'hr', plain: '', runs: [] });
    } else if (!closing && tag === 'img') {
      if (!block) block = { kind: 'p', level: 0, runs: [] };
      block.runs.push({ image: { src: htmlAttr_(attrs, 'src'), alt: htmlAttr_(attrs, 'alt') } });
    } else if (!closing && (tag === 'span' || tag === 'a' || tag === 'strong' || tag === 'b' || tag === 'em' || tag === 'i')) {
      const style = htmlAttr_(attrs, 'style');
      const entry = { tag };
      if (tag === 'strong' || tag === 'b' || /font-weight\s*:\s*(bold|[6-9]00)/i.test(style)) entry.bold = true;
      if (tag === 'em' || tag === 'i' || /font-style\s*:\s*italic/i.test(style)) entry.italic = true;
      if (tag === 'a') {
        const href = htmlAttr_(attrs, 'href');
        // Google wraps external links in a redirect; unwrap it.
        const wrapped = href.match(/^https:\/\/www\.google\.com\/url\?q=([^&]+)/);
        entry.link = wrapped ? decodeURIComponent(wrapped[1]) : href;
      }
      styleStack.push(entry);
    } else if (closing && (tag === 'span' || tag === 'a' || tag === 'strong' || tag === 'b' || tag === 'em' || tag === 'i')) {
      for (let i = styleStack.length - 1; i >= 0; i--) {
        if (styleStack[i].tag === tag) {
          styleStack.splice(i, 1);
          break;
        }
      }
    }
  }
  finishBlock();
  return blocks;
};

export const htmlImageToMarkdown_ = (image, grayout = false) => {
  try {
    const dataUri = String(image.src || '').match(/^data:([^;,]+);base64,([\s\S]+)$/);
    let url;
    if (dataUri) {
      const blob = Utilities.newBlob(Utilities.base64Decode(dataUri[2]), dataUri[1]);
      url = exportImageBlob_(blob);
    } else if (/^https?:\/\//.test(image.src || '')) {
      const res = meteredFetch_(image.src, { muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) return '';
      url = exportImageBlob_(res.getBlob());
    } else {
      return '';
    }
    const alt = (image.alt || '').replace(/[\[\]\n]/g, ' ').trim();
    if (grayout) return `\n\n<img class="is-grayout" src="${escapeXml_(url)}" alt="${escapeXml_(alt)}">\n\n`;
    return `\n\n![${alt}](${url})\n\n`;
  } catch (e) {
    log_(`Image export failed: ${e.message}`);
    return '';
  }
};

export const htmlBlockInlineToMarkdown_ = (block, grayoutImage = false) => {
  const out = [];
  let openKey = '';
  let openLink = null;
  const closeInline = () => {
    if (openKey === 'link') out.push(`](${openLink})`);
    else if (openKey === 'bi') out.push('***');
    else if (openKey === 'b') out.push('**');
    else if (openKey === 'i') out.push('*');
    openKey = '';
    openLink = null;
  };
  const openInline = (key, link) => {
    if (key === 'link') out.push('[');
    else if (key === 'bi') out.push('***');
    else if (key === 'b') out.push('**');
    else if (key === 'i') out.push('*');
    openKey = key;
    openLink = link || null;
  };
  for (const run of block.runs) {
    if (run.image) {
      closeInline();
      out.push(htmlImageToMarkdown_(run.image, grayoutImage));
      continue;
    }
    const key = run.link ? 'link' : run.bold && run.italic ? 'bi'
      : run.bold ? 'b' : run.italic ? 'i' : '';
    for (const seg of splitCodeSpans_((run.text || '').replace(/\r/g, ''))) {
      if (seg.code) {
        closeInline();
        out.push(`\`${seg.text}\``);
        continue;
      }
      const text = escapeMdInline_(seg.text);
      if (!text) continue;
      if (key !== openKey || (key === 'link' && run.link !== openLink)) {
        closeInline();
        if (key) openInline(key, run.link);
      }
      out.push(text);
    }
  }
  closeInline();
  return out.join('');
};

export const htmlStandaloneLinkUrl_ = (block) => {
  if (block.runs.some((r) => r.image)) return null;
  const trimmed = block.plain.trim();
  if (!trimmed) return null;
  const links = [...new Set(block.runs.filter((r) => r.text && r.text.trim()).map((r) => r.link || null))];
  if (links.length === 1 && links[0] && trimmed === links[0] && /^https?:\/\//.test(links[0])) return links[0];
  if (links.every((l) => !l) && /^https?:\/\/\S+$/.test(trimmed)) return trimmed;
  return null;
};

export const htmlTableToMarkdown_ = (rows) => {
  if (!rows.length) return '';
  const matrix = rows.map((row) => row.map((cell) => escapeMdTable_(cell)));
  const maxCols = Math.max(...matrix.map((row) => row.length));
  const normalized = matrix.map((row) => [...row, ...Array(maxCols - row.length).fill('')]);
  const [header, ...rest] = normalized;
  return [
    `| ${header.join(' | ')} |`,
    `| ${Array(maxCols).fill('---').join(' | ')} |`,
    ...rest.map((row) => `| ${row.join(' | ')} |`),
    '',
    '',
  ].join('\n');
};

// The HTML-export counterpart of docBodyToMarkdown_: same
// marker, code-fence, grayout and link-card handling.
export const htmlExportToMarkdown_ = (html) => {
  const blocks = htmlExportBlocks_(html);
  ogDataByUrl_ = {};
  grayoutCardUrls_ = {};
  try {
    const urls = [];
    blocks.forEach((block, idx) => {
      const url = htmlStandaloneLinkUrl_(block);
      if (url && !urls.includes(url)) urls.push(url);
      if (parseGrayoutMarker_(block.plain) && idx + 1 < blocks.length) {
        const nextUrl = htmlStandaloneLinkUrl_(blocks[idx + 1]);
        if (nextUrl) grayoutCardUrls_[nextUrl] = true;
      }
    });
    if (urls.length) log_(`OG targets: ${urls.length} (${urls.join(', ')})`);
    const roomUrls = urls.filter((u) => roomPostId_(u));
    const otherUrls = urls.filter((u) => !roomPostId_(u));
    ogDataByUrl_ = { ...resolveOgData_(otherUrls), ...resolveRoomOgData_(roomUrls) };
  } catch (e) {
    log_(`OG pre-resolve failed: ${e.message}`);
    ogDataByUrl_ = {};
    grayoutCardUrls_ = {};
  }
  const out = [];
  let codeLines = null;
  let codeFence = '';
  const closeCodeBlock = () => {
    out.push(`${codeFence}\n${codeLines.join('\n')}\n\`\`\`\n`);
    codeLines = null;
  };
  blocks.forEach((block, idx) => {
    if (codeLines) {
      if (block.plain.trim() === '```') {
        closeCodeBlock();
        return;
      }
      codeLines.push(block.plain.replace(/\n$/, ''));
      return;
    }
    if (block.kind === 'table') { out.push(htmlTableToMarkdown_(block.rows)); return; }
    if (block.kind === 'hr') { out.push('\n---\n'); return; }
    if (/^```[^\s`]*$/.test(block.plain.trim()) && !block.runs.some((r) => r.image)) {
      codeLines = [];
      codeFence = block.plain.trim();
      return;
    }
    if (parseTagMarker_(block.plain) !== null) { out.push(''); return; }
    if (parseGrayoutMarker_(block.plain)) { out.push(''); return; }
    const music = parseMusicMarker_(block.plain);
    if (music) { out.push(`${musicTrackMarkdown_(music)}\n`); return; }
    const grayoutImage = idx > 0 && !!parseGrayoutMarker_(blocks[idx - 1].plain);
    const text = htmlBlockInlineToMarkdown_(block, grayoutImage).trim();
    if (!text) { out.push(''); return; }
    if (block.kind === 'li') {
      out.push(`${'  '.repeat(block.nestingLevel || 0)}${block.bullet} ${text}\n`);
      return;
    }
    if (block.kind === 'heading') {
      // The export carries the theme's heading weight as inline
      // font-weight; the heading markup already says it.
      out.push(`${'#'.repeat(block.level)} ${escapeMdInline_(block.plain.trim())}\n`);
      return;
    }
    const linkUrl = htmlStandaloneLinkUrl_(block);
    if (linkUrl && ogDataByUrl_[linkUrl]) {
      const card = linkCardMarkdown_(linkUrl, ogDataByUrl_[linkUrl]);
      if (card) { out.push(card); return; }
    }
    out.push(`${text}\n`);
  });
  if (codeLines) closeCodeBlock();
  ogDataByUrl_ = {};
  grayoutCardUrls_ = {};
  return `${out.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`;
};

export const extractHtmlExportTags_ = (html) => {
  for (const block of htmlExportBlocks_(html)) {
    const tags = parseTagMarker_(block.plain);
    if (tags) return tags;
  }
  return [];
};

export const convertArticleViaHtmlExport_ = (id, title) => {
  // DriveApp.getAs(MimeType.HTML) is not supported for Google
  // Docs; the Drive API export endpoint is (verified 2026-12-08).
  const res = meteredFetch_(
    `https://www.googleapis.com/drive/v3/files/${id}/export?mimeType=text%2Fhtml`,
    {
      headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` },
      muteHttpExceptions: true,
    },
  );
  if (res.getResponseCode() !== 200) {
    throw new Error(`Drive export HTTP ${res.getResponseCode()}`);
  }
  const html = res.getContentText('UTF-8');
  return {
    id,
    title,
    markdown: htmlExportToMarkdown_(html),
    tags: extractHtmlExportTags_(html),
  };
};

// Convert one article Doc, surviving Docs DocumentApp cannot
// open: DocumentApp first, the Docs API second, and the
// previous snapshot (flagged staleSnapshot) last. Throws the
// DocumentApp error only when no tier produced anything.
export const convertArticle_ = (id, title) => {
  let docError = null;
  try {
    const doc = DocumentApp.openById(id);
    return {
      id,
      title: title || doc.getName(),
      markdown: docBodyToMarkdown_(doc),
      tags: extractDocTags_(doc),
    };
  } catch (e) {
    docError = e;
    log_(`DocumentApp conversion failed (${id}): ${e.message}; trying Docs API`);
  }
  try {
    return convertArticleViaDocsApi_(id, title);
  } catch (e) {
    log_(`Docs API conversion failed (${id}): ${e.message}; trying HTML export`);
  }
  try {
    return convertArticleViaHtmlExport_(id, title || DriveApp.getFileById(id).getName());
  } catch (e) {
    log_(`HTML export conversion failed (${id}): ${e.message}`);
  }
  const stale = readDriveArticleCacheRaw_(id);
  if (stale) return { ...stale, title: title || stale.title, staleSnapshot: true };
  throw docError;
};

/** -----------------------------
 *  Markdown conversion (best-effort)
 *  ----------------------------- */
export const docBodyToMarkdown_ = (doc, { shareImage } = {}) => {
  const body = doc.getBody();
  const children = Array.from({ length: body.getNumChildren() }, (_, i) => body.getChild(i));
  ogDataByUrl_ = {};
  grayoutCardUrls_ = {};
  try {
    const urls = [];
    if (!shareImage) children.forEach((el, idx) => {
      if (el.getType() === DocumentApp.ElementType.PARAGRAPH) {
        const url = standaloneLinkUrl_(el.asParagraph());
        if (url && !urls.includes(url)) urls.push(url);
      }
      if (isGrayoutMarkerElement_(el) && idx + 1 < children.length) {
        const next = children[idx + 1];
        if (next.getType() === DocumentApp.ElementType.PARAGRAPH) {
          const nextUrl = standaloneLinkUrl_(next.asParagraph());
          if (nextUrl) grayoutCardUrls_[nextUrl] = true;
        }
      }
    });
    if (urls.length) log_(`OG targets: ${urls.length} (${urls.join(', ')})`);
    const roomUrls = urls.filter((u) => roomPostId_(u));
    const otherUrls = urls.filter((u) => !roomPostId_(u));
    if (!shareImage) ogDataByUrl_ = { ...resolveOgData_(otherUrls), ...resolveRoomOgData_(roomUrls) };
  } catch (e) {
    log_(`OG pre-resolve failed: ${e.message}`);
    ogDataByUrl_ = {};
    grayoutCardUrls_ = {};
  }
  // Tag marker paragraphs are metadata, not content: they are
  // extracted via extractDocTags_ and never reach the markdown.
  // Music marker paragraphs become player placeholders instead, and
  // grayout markers flag the card or image that follows them.
  // A paragraph that is only ``` (optionally with a language tag)
  // opens a fenced code block; the paragraphs up to the closing
  // ``` paragraph become raw code lines — no inline conversion,
  // no marker interpretation and no link cards inside the block.
  // An unterminated block is closed at the end of the document.
  const out = [];
  let codeLines = null;
  let codeFence = '';
  const closeCodeBlock = () => {
    out.push(`${codeFence}\n${codeLines.join('\n')}\n\`\`\`\n`);
    codeLines = null;
  };
  children.forEach((el, idx) => {
    const type = el.getType();
    if (codeLines) {
      if (type === DocumentApp.ElementType.PARAGRAPH) {
        const raw = paragraphPlainText_(el.asParagraph());
        if (raw !== null && raw.trim() === '```') {
          closeCodeBlock();
          return;
        }
        codeLines.push(raw === null ? '' : raw.replace(/\r/g, ''));
        return;
      }
      if (type === DocumentApp.ElementType.LIST_ITEM) {
        const raw = paragraphPlainText_(el.asListItem());
        codeLines.push(raw === null ? '' : raw.replace(/\r/g, ''));
        return;
      }
      codeLines.push('');
      return;
    }
    if (type === DocumentApp.ElementType.PARAGRAPH) {
      const raw = paragraphPlainText_(el.asParagraph());
      if (raw !== null && /^```[^\s`]*$/.test(raw.trim())) {
        codeLines = [];
        codeFence = raw.trim();
        return;
      }
    }
    if (isTagMarkerElement_(el)) { out.push(''); return; }
    if (isGrayoutMarkerElement_(el)) { out.push(''); return; }
    const music = musicMarkerFromElement_(el);
    if (music) { if (!shareImage) out.push(`${musicTrackMarkdown_(music)}\n`); return; }
    // The card case is keyed by URL in the pre-scan above; an image
    // paragraph right after the marker is flagged positionally here.
    const grayoutImage = idx > 0 && isGrayoutMarkerElement_(children[idx - 1]);
    out.push(elementToMarkdown_(el, { grayoutImage, shareImage }));
  });
  if (codeLines) closeCodeBlock();
  ogDataByUrl_ = {};
  grayoutCardUrls_ = {};
  return `${out.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`;
};

export const elementToMarkdown_ = (el, options = {}) => {
  const t = el.getType();
  const converters = {
    [DocumentApp.ElementType.PARAGRAPH]: (e) => paragraphToMarkdown_(e.asParagraph(), options.grayoutImage === true, options.shareImage),
    [DocumentApp.ElementType.LIST_ITEM]: (e) => listItemToMarkdown_(e.asListItem(), options.shareImage),
    [DocumentApp.ElementType.TABLE]: (e) => tableToMarkdown_(e.asTable()),
    [DocumentApp.ElementType.HORIZONTAL_RULE]: () => '\n---\n',
  };

  const converter = converters[t];
  if (converter) return converter(el);

  if (el.getText) {
    const text = (el.getText() || '').trim();
    return text ? `${text}\n` : '';
  }
  return '';
};

export const paragraphToMarkdown_ = (p, grayoutImage = false, shareImage) => {
  const text = paragraphTextWithInlineStyles_(p, grayoutImage, shareImage).trim();
  if (!text) return '';
  const prefix = headingToPrefix_(p.getHeading());
  if (prefix) return `${prefix} ${text}\n`;
  const linkUrl = standaloneLinkUrl_(p);
  if (linkUrl && ogDataByUrl_[linkUrl]) {
    const card = linkCardMarkdown_(linkUrl, ogDataByUrl_[linkUrl]);
    if (card) return card;
  }
  return `${text}\n`;
};

export const listItemToMarkdown_ = (li, shareImage) => {
  const text = paragraphTextWithInlineStyles_(li, false, shareImage).trim();
  if (!text) return '';
  const indent = '  '.repeat(li.getNestingLevel());
  const bullet = isOrderedGlyph_(li.getGlyphType()) ? '1.' : '-';
  return `${indent}${bullet} ${text}\n`;
};

export const tableToMarkdown_ = (table) => {
  const numRows = table.getNumRows();
  if (numRows === 0) return '';

  const matrix = Array.from({ length: numRows }, (_, r) => {
    const row = table.getRow(r);
    return Array.from({ length: row.getNumCells() }, (_, c) =>
      escapeMdTable_((row.getCell(c).getText() || '').replace(/\n+/g, ' ').trim())
    );
  });

  const maxCols = Math.max(...matrix.map((row) => row.length));
  const normalizedMatrix = matrix.map((row) => [...row, ...Array(maxCols - row.length).fill('')]);

  const [header, ...rows] = normalizedMatrix;
  const sep = Array(maxCols).fill('---');

  return [
    `| ${header.join(' | ')} |`,
    `| ${sep.join(' | ')} |`,
    ...rows.map((row) => `| ${row.join(' | ')} |`),
    '',
    '',
  ].join('\n');
};

export const headingToPrefix_ = (heading) => ({
  [DocumentApp.ParagraphHeading.HEADING1]: '#',
  [DocumentApp.ParagraphHeading.HEADING2]: '##',
  [DocumentApp.ParagraphHeading.HEADING3]: '###',
  [DocumentApp.ParagraphHeading.HEADING4]: '####',
  [DocumentApp.ParagraphHeading.HEADING5]: '#####',
  [DocumentApp.ParagraphHeading.HEADING6]: '######',
}[heading] || '');

export const isOrderedGlyph_ = (glyphType) => /NUMBER|LATIN|ROMAN|ALPHA/i.test(String(glyphType));

/**
 * Convert bold/italic/links in paragraph to Markdown (Fast/Robust version)
 */
export const paragraphTextWithInlineStyles_ = (p, grayoutImage = false, shareImage) => {
  const { BOLD, ITALIC, LINK_URL } = DocumentApp.Attribute;
  const out = [];

  // Adjacent segments that share the same inline style must stay
  // inside a single pair of markers. Attribute indices also split
  // on attributes this converter ignores (font, color, ...), so
  // wrapping every segment on its own emits e.g. **a****b**, which
  // Markdown parsers render with literal asterisks left over.
  let openKey = '';
  let openLink = null;
  const closeInline = () => {
    if (openKey === 'link') out.push(`](${openLink})`);
    else if (openKey === 'bi') out.push('***');
    else if (openKey === 'b') out.push('**');
    else if (openKey === 'i') out.push('*');
    openKey = '';
    openLink = null;
  };
  const openInline = (key, link) => {
    if (key === 'link') out.push('[');
    else if (key === 'bi') out.push('***');
    else if (key === 'b') out.push('**');
    else if (key === 'i') out.push('*');
    openKey = key;
    openLink = link || null;
  };

  for (let i = 0; i < p.getNumChildren(); i++) {
    const child = p.getChild(i);
    if (child.getType() === DocumentApp.ElementType.INLINE_IMAGE) {
      closeInline();
      out.push(shareImage ? shareImage(child.asInlineImage()) : inlineImageToMarkdown_(child.asInlineImage(), grayoutImage));
      continue;
    }
    if (child.getType() !== DocumentApp.ElementType.TEXT) continue;

    const textEl = child.asText();
    const fullText = textEl.getText();
    if (!fullText) continue;

    const indices = attributeBoundaries_(textEl, fullText.length);

    for (let k = 0; k < indices.length - 1; k++) {
      const start = indices[k];
      const end = indices[k + 1];
      if (start >= end) continue;

      const chunk = fullText.substring(start, end);
      if (!chunk) continue;

      const attrs = textEl.getAttributes(start);
      const link = attrs[LINK_URL];
      const bold = !!attrs[BOLD];
      const italic = !!attrs[ITALIC];

      const key = link ? 'link' : bold && italic ? 'bi' : bold ? 'b' : italic ? 'i' : '';
      // Backtick pairs inside the chunk become code spans. A code
      // span never carries bold/italic/link markup, so any open
      // style closes before it and reopens for the prose after it.
      for (const seg of splitCodeSpans_(chunk.replace(/\r/g, ''))) {
        if (seg.code) {
          closeInline();
          out.push(`\`${seg.text}\``);
          continue;
        }
        const text = escapeMdInline_(seg.text);
        if (!text) continue;
        if (key !== openKey || (key === 'link' && link !== openLink)) {
          closeInline();
          if (key) openInline(key, link);
        }
        out.push(text);
      }
    }
  }
  closeInline();
  return out.join('');
};

export const escapeMdInline_ = (s) => s.replace(/\\/g, '\\\\').replace(/`/g, '\\`');

// Split a text chunk into prose and inline-code segments at
// backtick pairs. An unmatched backtick stays in a prose segment
// (and is escaped there), so a stray backtick keeps rendering
// literally, as it did before code spans were supported.
export const splitCodeSpans_ = (s) => {
  const parts = [];
  const re = /`([^`]+)`/g;
  let last = 0;
  let m;
  while ((m = re.exec(s)) !== null) {
    if (m.index > last) parts.push({ code: false, text: s.slice(last, m.index) });
    parts.push({ code: true, text: m[1] });
    last = m.index + m[0].length;
  }
  if (last < s.length) parts.push({ code: false, text: s.slice(last) });
  return parts;
};

export const escapeMdTable_ = (s) => s.replace(/\|/g, '\\|');

/** -----------------------------
 *  RSS helpers
 *  ----------------------------- */
const RSS_MONTH_NAMES_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const RSS_DAY_NAMES_ = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

// Article titles start with their publication date (YYYY-MM-DD).
// RSS readers sort items by <pubDate>, so derive it from the title.
// The time of day is not recorded anywhere, so midnight JST stands
// in for it. Returns null for titles without a valid leading date,
// in which case the item is emitted without a <pubDate>.
export const pubDateFromTitle_ = (title) => {
  // A non-string title (a deformed stored RSS item) has no
  // leading date; String() would throw on a JSON object whose
  // `toString` is not callable.
  const m = (typeof title === 'string' ? title : '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  const date = new Date(Date.UTC(year, month - 1, day));
  // Date.UTC rolls an impossible date over to the next month
  // (Feb 30 becomes Mar 2), which would print a pubDate that
  // does not exist, stamped with the rolled-over date's weekday.
  // Only a date that survives the round trip is a real one.
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null;
  const weekday = RSS_DAY_NAMES_[date.getUTCDay()];
  return `${weekday}, ${m[3]} ${RSS_MONTH_NAMES_[month - 1]} ${m[1]} 00:00:00 +0900`;
};

const generateRSSResponse_ = () => {
  const config = getConfig_();
  const props = PropertiesService.getScriptProperties();
  const indexStr = props.getProperty('RSS_DATA');
  let items = [];
  if (indexStr) {
    try {
      const keys = JSON.parse(indexStr);
      items = keys.reduce((acc, key) => {
        const chunk = props.getProperty(key);
        if (chunk) {
          const parsed = JSON.parse(chunk);
          if (Array.isArray(parsed)) return acc.concat(parsed);
        }
        return acc;
      }, []);
    } catch (e) {
      log_(`RSS Generation Error: ${e.message}`);
    }
  }

  // The stored items are a snapshot taken by the last
  // dailyRSSCache run, while the article list is maintained
  // separately (cache / snapshot index / folder scan). The two
  // can drift apart: an article that left the list — moved out
  // of the folder, or never picked up on a project where the
  // periodic jobs do not run — would stay in the feed, pointing
  // at a page the blog itself does not serve. Serve only items
  // the current list still carries, so the feed and the blog
  // never disagree about which articles exist. A failed list
  // lookup serves the stored items as-is: a possibly stale
  // feed beats no feed at all.
  try {
    const { ids } = listIdsAndTitles_(CacheService.getScriptCache());
    const liveIds = new Set(ids);
    items = items.filter((item) => item && liveIds.has(item.id));
  } catch (e) {
    log_(`RSS list filter failed: ${e.message}`);
  }

  const itemsXml = items.length ? items.map((item) => {
    const pubDate = pubDateFromTitle_(item.title);
    return `    <item>
      <title>${escapeXml_(item.title)}</title>
      <link>${escapeXml_(item.url)}</link>
${pubDate ? `      <pubDate>${pubDate}</pubDate>\n` : ''}      <description>${escapeXml_(item.content)}</description>
      <guid>${escapeXml_(item.url)}</guid>
    </item>`;
  }).join('\n') + '\n' : '';

  const rss = `<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0">
  <channel>
    <title>${escapeXml_(config.siteTitle)}</title>
    <link>${escapeXml_(config.siteUrl)}</link>
    <description>${escapeXml_(config.siteDescription)}</description>
${itemsXml}  </channel>
</rss>`;

  return ContentService.createTextOutput(rss).setMimeType(ContentService.MimeType.XML);
};

// XML escaping. The values are strings in practice, but they can
// arrive from stored JSON or another service's payload with the
// wrong type; a deformed value must not throw here — scalars
// render as their text, anything else (including a JSON object
// whose `toString` is not callable) as empty.
const escapeXml_ = (s) => (typeof s === 'string' ? s
  : (typeof s === 'number' || typeof s === 'boolean') && s ? String(s) : '')
  .replace(/&/g, '&amp;')
  .replace(/</g, '&lt;')
  .replace(/>/g, '&gt;')
  .replace(/"/g, '&quot;')
  .replace(/'/g, '&apos;');

/** -----------------------------
 *  JSON helpers
 *  ----------------------------- */
export const json_ = (obj) => ContentService
  .createTextOutput(JSON.stringify(obj))
  .setMimeType(ContentService.MimeType.JSON);

export const jsonError_ = (error) => json_({ error });

/**
 * Append simple log to script property
 * @param {any} msg log message
 */
export const saveLog_ = (msg) => {
  try {
    const props = PropertiesService.getScriptProperties();
    const now = Utilities.formatDate(new Date(), 'JST', 'MM/dd HH:mm:ss');
    const logMsg = (typeof msg === 'object') ? JSON.stringify(msg) : String(msg);
    const currentLogs = props.getProperty('DEBUG_LOGS') || '';
    props.setProperty('DEBUG_LOGS', `${currentLogs}[${now}] ${logMsg}\n`.slice(-9000));
  } catch (e) {
    console.error(`saveLog_ error: ${e.message}`);
  }
};

/**
 * Wrapper to run console.log and saveLog_ together
 * @param {any} msg log message
 */
export const log_ = (msg) => {
  console.log(msg);
  saveLog_(msg);
};

export { meteredFetch_, meteredFetchAll_, recordUrlFetch_, urlFetchPacificDate_, urlFetchStats_, flushUrlFetchCount_, flushUrlFetchCountOnExit_ };
