#!/usr/bin/env node
/*
 * USPTO Trademark Search (tmsearch.uspto.gov) -> one Excel file per keyword.
 *
 * Setup (once, in this script's folder):
 *   npm install playwright exceljs
 * Normally runs without a browser. Only if USPTO's bot check demands one does it open your installed
 * Microsoft Edge or Google Chrome (no browser download needed).
 *
 * Usage:
 *   node tm_search_scrape.js keywords.xlsx                   (contacts: Name, Email, ... - first 200 per keyword)
 *   node tm_search_scrape.js keywords.xlsx --max 500         (more results per keyword)
 *   node tm_search_scrape.js keywords.xlsx --all-fields      (every field from the search, no contact lookup)
 *   node tm_search_scrape.js keywords.xlsx --skip-existing   (only do keywords that have no file yet)
 *
 * Keyword file: one keyword per row in column A of the first sheet (.xlsx or .csv).
 * Output: results/<keyword>.xlsx for each keyword, plus results/_summary.xlsx.
 * Contacts take one extra request per trademark (about 2-3 s each) to stay under USPTO's rate limit.
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const SEARCH_PAGE = 'https://tmsearch.uspto.gov/search/search-results';
const SENTINEL = 'zqxwplaceholderterm'; // dummy search used to learn how the site sends searches
const PAGE_SIZE = 100;
const ES_LIMIT = 10000;                 // the search backend won't page past this many results
const DEFAULT_CONTACT_MAX = 200;        // default results per keyword when collecting contacts
const HEADER_WORDS = new Set(['keyword', 'keywords', 'search', 'search term', 'search terms',
                              'term', 'terms', 'query']);

const USAGE = `Usage: node tm_search_scrape.js <keywords.xlsx|.csv> [--max 200] [--out results] [--delay 5]
       [--api-key KEY] [--batches-per-minute 4] [--no-api] [--lookup-delay 2]
       [--all-fields] [--skip-existing] [--browser] [--headless]
The USPTO API key is read from --api-key, the USPTO_API_KEY variable, or api-key.txt in the script folder.`;

// ---------- small helpers ----------

const sleep = ms => new Promise(r => setTimeout(r, ms));
const pause = delaySec => sleep((delaySec + Math.random() * delaySec / 2) * 1000);
const log = s => process.stdout.write(s);

function cellText(v) {
  if (v == null) return '';
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join('');
    if ('text' in v) return String(v.text);
    if ('result' in v) return String(v.result ?? '');
    if (v instanceof Date) return v.toISOString().slice(0, 10);
  }
  return String(v);
}

function clean(value) {
  let s;
  if (Array.isArray(value)) s = value.map(clean).join('; ');
  else if (value && typeof value === 'object') s = JSON.stringify(value);
  else s = value == null ? '' : String(value);
  s = s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, ''); // characters Excel files can't hold
  return s.slice(0, 32000);                           // Excel cell limit is 32,767 chars
}

function fileNameFor(keyword, used) {
  let base = keyword.replace(/[\\/:*?"<>|\x00-\x1f]+/g, '_').replace(/^[ .]+|[ .]+$/g, '').slice(0, 100) || 'keyword';
  if (/^(CON|PRN|AUX|NUL|COM\d|LPT\d)$/i.test(base)) base = '_' + base;
  let name = base, n = 2;
  while (used.has(name.toLowerCase())) name = `${base} (${n++})`;
  used.add(name.toLowerCase());
  return name + '.xlsx';
}

// ---------- input / output ----------

async function readKeywords(file) {
  const wb = new ExcelJS.Workbook();
  let ws;
  if (file.toLowerCase().endsWith('.csv')) ws = await wb.csv.readFile(file);
  else { await wb.xlsx.readFile(file); ws = wb.worksheets[0]; }
  if (!ws) return [];

  const seen = new Set(), out = [];
  ws.eachRow({ includeEmpty: false }, row => {
    const kw = cellText(row.getCell(1).value).trim();
    if (!kw || seen.has(kw.toLowerCase())) return;
    seen.add(kw.toLowerCase());
    out.push(kw);
  });
  if (out.length && HEADER_WORDS.has(out[0].toLowerCase())) out.shift();
  return out;
}

async function writeXlsx(file, rows, sheetName = 'Results') {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(sheetName);
  const keys = [];
  const seen = new Set();
  for (const r of rows) for (const k of Object.keys(r)) if (!seen.has(k)) { seen.add(k); keys.push(k); }
  ws.columns = keys.map(k => ({ header: k, key: k, width: Math.min(60, Math.max(12, k.length + 2)) }));
  for (const r of rows) ws.addRow(r);
  ws.getRow(1).font = { bold: true };
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  fs.mkdirSync(path.dirname(file), { recursive: true }); // in case the folder was removed mid-run
  await wb.xlsx.writeFile(file);
}

// ---------- learn the site's own search request ----------

async function captureTemplate(page, waitSeconds, quiet = false) {
  const candidates = [];
  const onResponse = resp => {
    const req = resp.request();
    if (!['xhr', 'fetch'].includes(req.resourceType())) return;
    const blob = (req.url() + ' ' + (req.postData() || '')).toLowerCase();
    if (blob.includes(SENTINEL)) candidates.push(resp);
  };
  page.on('response', onResponse);

  async function findTemplate() {
    while (candidates.length) {
      const resp = candidates.shift();
      let data;
      try { data = await resp.json(); } catch { continue; }
      if (data && data.hits && typeof data.hits === 'object' && !Array.isArray(data.hits)) {
        const req = resp.request();
        const headers = {};
        for (const [k, v] of Object.entries(req.headers())) {
          const lk = k.toLowerCase();
          if (lk === 'content-type' || lk === 'accept' || lk.startsWith('x-')) headers[k] = v;
        }
        return { url: req.url(), method: req.method(), body: req.postData() || '', headers };
      }
    }
    return null;
  }

  async function waitForTemplate(seconds) {
    const end = Date.now() + seconds * 1000;
    while (Date.now() < end) {
      const t = await findTemplate();
      if (t) return t;
      await page.waitForTimeout(500);
    }
    return null;
  }

  if (!quiet) {
    console.log('Opening USPTO trademark search...');
    console.log('(If the page shows a security check, complete it in the browser window.)');
  }
  let pageResp;
  try {
    pageResp = await page.goto(SEARCH_PAGE, { waitUntil: 'domcontentloaded', timeout: 90000 });
  } catch (e) {
    page.off('response', onResponse);
    if (quiet) return null;
    throw e;
  }
  if (pageResp && pageResp.status() === 403) {
    page.off('response', onResponse);
    if (quiet) return null;
    throw new Error('USPTO is temporarily blocking this internet connection (HTTP 403 on the search page). ' +
                    'This lifts by itself, usually within 15-60 minutes. Try again later, ' +
                    'with the browser window visible and the default --delay or bigger.');
  }

  // The site only searches when text is typed into its search box (a term in the URL is ignored).
  let typed = false;
  for (const sel of ['#searchbar', "input[placeholder*='Search' i]", "input[type='search']"]) {
    try {
      const box = page.locator(sel).first();
      await box.waitFor({ state: 'visible', timeout: waitSeconds * 1000 });
      await page.waitForTimeout(2000); // let the page finish its security check
      await box.fill(SENTINEL);
      await box.press('Enter');
      typed = true;
      break;
    } catch { /* try next selector */ }
  }
  const tmpl = typed ? await waitForTemplate(30) : null;

  page.off('response', onResponse);
  return tmpl;
}

// ---------- run searches ----------

// req = { method, headers }. searchTmpl is refreshed if the site blocks us and we reload the page.
async function fetchJson(page, req, url, body, searchTmpl = req) {
  const tmpl = req;
  let serverErrors = 0, blocks = 0;
  while (true) {
    let r;
    try {
      if (page) { // browser mode: send from inside the page so it carries the site's security cookie
        r = await page.evaluate(async ({ url, method, headers, body }) => {
          const res = await fetch(url, { method, headers, credentials: 'include',
                                         body: method === 'GET' ? undefined : body });
          return { status: res.status, text: await res.text() };
        }, { url, method: tmpl.method, headers: tmpl.headers, body });
      } else {    // direct mode: plain HTTP request, no browser
        const res = await fetch(url, { method: tmpl.method, headers: tmpl.headers,
                                       body: tmpl.method === 'GET' ? undefined : body });
        r = { status: res.status, text: await res.text() };
      }
    } catch (e) {
      r = { status: 0, text: e.message }; // page was navigating or the network dropped
    }

    if (r.status === 200) {
      try { return JSON.parse(r.text); } catch { r = { status: 202, text: 'non-JSON reply' }; }
    }
    if (r.status === 404) return null;

    // 403/405/202 = the site's bot protection wants its security check run again.
    if ([0, 202, 403, 405].includes(r.status)) {
      if (++blocks > 3) {
        throw new Error(`blocked by the site's bot protection (HTTP ${r.status}). ` +
                        'Wait 15-30 minutes, then run again with a bigger --delay.');
      }
      const wait = 30 * blocks;
      log(`\n  site blocked the request (HTTP ${r.status}); waiting ${wait}s and retrying...`);
      await sleep(wait * 1000);
      if (page) {
        const fresh = await captureTemplate(page, 90, true);
        if (fresh) Object.assign(searchTmpl, fresh);
      }
      continue;
    }

    if ([429, 500, 502, 503, 504].includes(r.status) && serverErrors < 4) {
      const wait = 10 * 2 ** serverErrors++;
      log(`\n  server said ${r.status}, waiting ${wait}s and retrying...`);
      await sleep(wait * 1000);
      continue;
    }
    const plain = r.text.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim(); // readable even if it's an HTML error page
    throw new Error(`HTTP ${r.status}: ${plain.slice(0, 200)}`);
  }
}

async function searchKeyword(page, tmpl, keyword, maxResults, delay, contactsOnly) {
  const sub = (text, repl) => text.replace(new RegExp(SENTINEL, 'gi'), () => repl);
  const url = sub(tmpl.url, encodeURIComponent(keyword));
  const rawBody = sub(tmpl.body, JSON.stringify(keyword).slice(1, -1));

  let bodyObj = null;
  try { bodyObj = rawBody ? JSON.parse(rawBody) : null; } catch { bodyObj = null; }
  const pageable = bodyObj && typeof bodyObj === 'object' && !Array.isArray(bodyObj)
                   && ('size' in bodyObj || 'from' in bodyObj);
  if (pageable) {
    delete bodyObj.highlight; // only used for on-screen highlighting; makes responses bigger
    if (contactsOnly) { bodyObj._source = ['wordmark']; delete bodyObj.aggs; } // contacts come from the detail lookup
  }

  const rows = [];
  let total = null, offset = 0;
  while (true) {
    let body = rawBody;
    if (pageable) {
      bodyObj.from = offset;
      bodyObj.size = Math.min(PAGE_SIZE, maxResults - offset);
      body = JSON.stringify(bodyObj);
    }

    const data = await fetchJson(page, tmpl, url, body);
    const block = data && data.hits;
    if (!block || typeof block !== 'object' || Array.isArray(block)) {
      throw new Error('unexpected response format from the site');
    }

    // tmsearch uses totalValue / id / source; plain Elasticsearch uses total / _id / _source
    const t = block.totalValue ?? block.total;
    total = t && typeof t === 'object' ? t.value : (t ?? null);
    const hits = block.hits || [];
    for (const h of hits) {
      const row = { serialNumber: clean(h.id ?? h._id) };
      for (const [k, v] of Object.entries(h.source || h._source || {})) {
        if (k !== 'id') row[k] = clean(v);
      }
      rows.push(row);
    }

    offset += hits.length;
    if (!pageable || !hits.length || offset >= maxResults || (total != null && offset >= total)) break;
    await pause(delay);
  }
  return { rows, total };
}

// ---------- contact details (one lookup per trademark) ----------

const DETAILS_URL = 'https://tmsearch.uspto.gov/tsdr-api-v1-0-0/tsdr-api?serialNumber=';
const DETAILS_REQ = { method: 'GET', headers: { accept: 'application/json' } };
const detailCache = new Map(); // serial -> contact, so a trademark found by two keywords is looked up once

function addEmails(value, emails) {
  const list = Array.isArray(value) ? value : String(value || '').split(/[;,\s]+/);
  for (let e of list) {
    e = String(e || '').trim();
    if (e.includes('@') && !emails.has(e.toLowerCase())) emails.set(e.toLowerCase(), e);
  }
}

function findPhones(obj, phones) {
  if (Array.isArray(obj)) obj.forEach(v => findPhones(v, phones));
  else if (obj && typeof obj === 'object') {
    for (const [k, v] of Object.entries(obj)) {
      if (/phone|telephone/i.test(k) && v != null && typeof v !== 'object') {
        if (String(v).trim()) phones.add(String(v).trim());
      } else findPhones(v, phones);
    }
  }
}

function contactFrom(detail) {
  const md = (detail && detail.metadata) || {};
  const owners = (md.owners || []).map(o => o && o.ipInfo && o.ipInfo.name).filter(Boolean);
  const corr = (md.correspondent && md.correspondent.ipInfo) || {};
  const att = (md.attorney && md.attorney.ipInfo) || {};
  const emails = new Map();
  addEmails(corr.contactAddress && corr.contactAddress.electronicAddresses, emails);
  addEmails(att.contactAddress && att.contactAddress.electronicAddresses, emails);
  const phones = new Set();
  findPhones([md.owners, md.correspondent, md.attorney], phones);
  return {
    name: owners.join('; '),
    email: [...emails.values()].join('; '),
    phone: [...phones].join('; '),
    contact: corr.name || att.name || '',
  };
}

async function lookupContacts(page, searchTmpl, rows, delay) {
  const out = [];
  let looked = 0;
  for (const r of rows) {
    const serial = r.serialNumber;
    let c = detailCache.get(serial);
    if (!c) {
      if (looked++ > 0) await pause(delay);
      try {
        const detail = await fetchJson(page, DETAILS_REQ, DETAILS_URL + encodeURIComponent(serial), null, searchTmpl);
        c = detail ? contactFrom(detail) : { name: '', email: '', phone: '', contact: '(no details found)' };
      } catch (e) {
        e.partial = out; // keep what we have so it can still be saved
        throw e;
      }
      detailCache.set(serial, c);
    }
    out.push(contactRow(c, r));
    if (out.length % 25 === 0 && out.length < rows.length) log(`${out.length}/${rows.length}... `);
  }
  return out;
}

// Drop the Phone / Law firm columns when no row has a value (the website lookup has neither).
function dropEmptyPhone(rows) {
  let out = rows;
  for (const col of ['Phone', 'Law firm']) {
    if (!out.some(r => r[col])) out = out.map(({ [col]: _drop, ...rest }) => rest);
  }
  return out;
}

// ---------- official USPTO TSDR API (needs a free API key; much faster) ----------

const TSDR = 'https://tsdrapi.uspto.gov/ts/cd';
const NO_DETAILS = { name: '', email: '', phone: '', contact: '(no details found)', firm: '' };

function readApiKey(fromCli) {
  if (fromCli) return fromCli.trim();
  if (process.env.USPTO_API_KEY) return process.env.USPTO_API_KEY.trim();
  for (const p of [path.join(__dirname, 'api-key.txt'), path.resolve('api-key.txt')]) {
    try { const k = fs.readFileSync(p, 'utf8').trim(); if (k) return k; } catch { /* no file */ }
  }
  return null;
}

function contactFromTsdr(tm) {
  const st = tm.status || {};
  const c = st.correspondence || {};
  const groups = (tm.parties && tm.parties.ownerGroups) || {};
  // Owner group codes go up over time (10 applicant ... 30 registrant, 31+ later owners): highest = current owner.
  const latest = Object.keys(groups).sort((a, b) => Number(b) - Number(a))[0];
  const owners = latest ? groups[latest] || [] : [];
  const emails = new Map();
  addEmails(c.correspondantEmail && c.correspondantEmail.addresses, emails);
  addEmails(c.attorneyEmail && c.attorneyEmail.addresses, emails);
  for (const o of owners) addEmails(o.emailList && o.emailList.addresses, emails);
  return {
    name: owners.map(o => o.name).filter(Boolean).join('; '),
    email: [...emails.values()].join('; '),
    phone: c.correspondantPhone || '',
    contact: c.individualFullName || c.attorneyName || '',
    firm: c.firmName || '',
    trademark: st.markElement || '',
  };
}

// Looks up every serial not already in detailCache. Two lanes run side by side, each within USPTO's
// published limits: batches of 25 (multiPerMin per minute) and single lookups (~55 per minute).
async function lookupContactsApi(serials, key, multiPerMin, onProgress) {
  const queue = [...new Set(serials)].filter(s => !detailCache.has(s));
  const singlesOnly = [];        // serials from a batch the API rejected; retried one by one
  const inflight = new Set();
  let done = 0, failures = 0, pausedUntil = 0, fatal = null;
  const total = queue.length;

  for (let i = queue.length - 1; i >= 0; i--) {
    if (!/^\d{8}$/.test(queue[i])) { detailCache.set(queue[i], NO_DETAILS); queue.splice(i, 1); done++; }
  }

  async function run(batch, multi) {
    const url = multi ? `${TSDR}/caseMultiStatus/sn?ids=${batch.join(',')}` : `${TSDR}/casestatus/sn${batch[0]}/info.json`;
    let status, text;
    try {
      const r = await fetch(url, { headers: { 'USPTO-API-KEY': key, accept: 'application/json' } });
      status = r.status; text = await r.text();
    } catch (e) { status = 0; text = e.message; }

    if (status === 200) {
      try {
        const j = JSON.parse(text);
        const tms = j.trademarks || (j.transactionList || []).flatMap(t => t.trademarks || []);
        for (const tm of tms) {
          const sn = String((tm.status && tm.status.serialNumber) || '').padStart(8, '0');
          detailCache.set(sn, contactFromTsdr(tm));
        }
        for (const s of batch) if (!detailCache.has(s)) detailCache.set(s, NO_DETAILS);
        failures = 0; done += batch.length; onProgress(done, total);
        return;
      } catch { status = -1; }
    }
    if (status === 401 || status === 403) {
      throw new Error(`the USPTO API key was rejected (HTTP ${status}). Check api-key.txt.`);
    }
    if ((status === 400 || status === 404) && !multi) {
      detailCache.set(batch[0], NO_DETAILS); done++; onProgress(done, total);
      return;
    }
    if (status === 400 && multi) { singlesOnly.push(...batch); return; } // one bad serial; go one by one
    // 429 (too many requests), server error or network problem: put back, pause, retry.
    if (++failures > 10) throw new Error(`the USPTO API keeps failing (HTTP ${status}). Try again later.`);
    pausedUntil = Date.now() + (status === 429 ? 60000 : 15000);
    if (multi) queue.unshift(...batch); else singlesOnly.unshift(...batch);
  }

  const track = p => { inflight.add(p); p.catch(e => { fatal = fatal || e; }).finally(() => inflight.delete(p)); };
  let nextMulti = 0, nextSingle = 0;
  while ((queue.length || singlesOnly.length || inflight.size) && !fatal) {
    const now = Date.now();
    if (now >= pausedUntil) {
      if (now >= nextMulti && queue.length >= 2 && multiPerMin > 0) {
        track(run(queue.splice(0, 25), true));
        nextMulti = now + 60000 / multiPerMin;
      } else if (now >= nextSingle && (singlesOnly.length || queue.length)) {
        track(run([singlesOnly.length ? singlesOnly.shift() : queue.pop()], false));
        nextSingle = now + 1100;
      }
    }
    await sleep(100);
  }
  if (fatal) { await Promise.allSettled([...inflight]); throw fatal; }
}

function contactRow(c, r) {
  return { 'Name': clean(c.name), 'Email': clean(c.email), 'Phone': clean(c.phone),
           'Contact name': clean(c.contact), 'Law firm': clean(c.firm || ''),
           'Trademark': clean(r.wordmark || c.trademark || ''), 'Serial number': r.serialNumber };
}

// ---------- direct search (no browser) ----------

const SEARCH_API = 'https://tmsearch.uspto.gov/prod-stage-v1-0-0/tmsearch';
const SEARCH_FIELDS = ['abandonDate', 'alive', 'attorney', 'cancelDate', 'coordinatedClass', 'currentBasis',
  'designCodeDescription', 'disclaimer', 'drawingCode', 'filedDate', 'goodsAndServices', 'id',
  'internationalClass', 'markDescription', 'markType', 'originalBasis', 'ownerFullText', 'ownerName',
  'ownerType', 'priorityDate', 'publishForOppositionDate', 'registrationDate', 'registrationId',
  'registrationType', 'supplementalRegistrationDate', 'translation', 'usClass', 'wordmark', 'wordmarkPseudoText'];

// The same search request the USPTO website sends for a wordmark search.
function directTemplate() {
  const body = {
    query: { bool: { must: [{ bool: { should: [
      { match_phrase: { WM: { query: SENTINEL, boost: 5 } } },
      { match: { WM: { query: SENTINEL, boost: 2 } } },
      { match_phrase: { PM: { query: SENTINEL, boost: 2 } } },
    ] } }] } },
    size: PAGE_SIZE, from: 0, track_total_hits: true, _source: SEARCH_FIELDS,
  };
  return { url: SEARCH_API, method: 'POST', body: JSON.stringify(body),
           headers: { 'content-type': 'application/json', accept: 'application/json' } };
}

// One test search; true if the site answers plain requests (so no browser is needed).
async function directSearchWorks(tmpl) {
  try {
    const res = await fetch(tmpl.url, { method: 'POST', headers: tmpl.headers, body: tmpl.body });
    if (res.status !== 200) return false;
    const j = JSON.parse(await res.text());
    return !!(j && j.hits && typeof j.hits === 'object');
  } catch { return false; }
}

// ---------- browser (fallback only) ----------

// Uses the Edge or Chrome already installed on this computer, so no browser download is needed.
// Falls back to Playwright's own Chromium only if neither is found.
async function launchBrowser(headless) {
  const { chromium } = require('playwright'); // loaded only when a browser is actually needed
  for (const channel of ['msedge', 'chrome']) {
    try {
      const browser = await chromium.launch({ channel, headless });
      console.log(`Using installed ${channel === 'msedge' ? 'Microsoft Edge' : 'Google Chrome'}.`);
      return browser;
    } catch { /* not installed, try the next one */ }
  }
  try {
    return await chromium.launch({ headless });
  } catch (e) {
    throw new Error('No browser found. Install Microsoft Edge or Google Chrome, ' +
                    'or run "npx playwright install chromium".\n' + e.message);
  }
}

// ---------- main ----------

function parseArgs(argv) {
  const opts = { out: 'results', max: null, delay: 5, lookupDelay: 2, headless: false, input: null,
                 allFields: false };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === '--out') opts.out = argv[++i];
    else if (a === '--max') opts.max = Number(argv[++i]);
    else if (a === '--delay') opts.delay = Number(argv[++i]);
    else if (a === '--lookup-delay') opts.lookupDelay = Number(argv[++i]);
    else if (a === '--api-key') opts.apiKeyArg = argv[++i];
    else if (a === '--no-api') opts.noApi = true;
    else if (a === '--batches-per-minute') opts.batchesPerMin = Number(argv[++i]);
    else if (a === '--all-fields') opts.allFields = true;
    else if (a === '--headless') opts.headless = true;
    else if (a === '--browser') opts.useBrowser = true;
    else if (a === '--skip-existing') opts.skipExisting = true;
    else if (a === '-h' || a === '--help') { console.log(USAGE); process.exit(0); }
    else if (!opts.input) opts.input = a;
    else { console.error(`Unknown argument: ${a}\n${USAGE}`); process.exit(1); }
  }
  if (!opts.input) { console.error(USAGE); process.exit(1); }
  // Contacts need one lookup per trademark, so they default to fewer results.
  if (!Number.isFinite(opts.max) || opts.max < 1) opts.max = opts.allFields ? ES_LIMIT : DEFAULT_CONTACT_MAX;
  if (!Number.isFinite(opts.delay) || opts.delay < 0) opts.delay = 5;
  if (!Number.isFinite(opts.lookupDelay) || opts.lookupDelay < 0) opts.lookupDelay = 2;
  if (!Number.isFinite(opts.batchesPerMin) || opts.batchesPerMin < 0) opts.batchesPerMin = 4; // USPTO's published limit
  opts.apiKey = opts.noApi ? null : readApiKey(opts.apiKeyArg);
  opts.max = Math.min(Math.floor(opts.max), ES_LIMIT);
  return opts;
}

async function main() {
  const opts = parseArgs(process.argv.slice(2));
  const keywords = await readKeywords(opts.input);
  if (!keywords.length) { console.error(`No keywords found in column A of ${opts.input}`); process.exit(1); }

  const outDir = path.resolve(opts.out);
  fs.mkdirSync(outDir, { recursive: true });
  console.log(`${keywords.length} keywords loaded. Output folder: ${outDir}`);
  if (!opts.allFields) {
    console.log(opts.apiKey
      ? 'Contacts: official USPTO API (key found) - fast, includes phone numbers.'
      : 'Contacts: website lookups (no API key found) - slow. See README to add a free API key.');
  }

  const summary = [];
  const used = new Set();
  let browser = null, page = null;
  try {
    // Search with plain requests when the site allows it; open a browser only if it insists.
    let tmpl = directTemplate();
    if (!opts.useBrowser && await directSearchWorks(tmpl)) {
      console.log('Searching USPTO directly (no browser needed).\n');
    } else {
      if (!opts.useBrowser) console.log('The site wants a browser right now; opening one...');
      browser = await launchBrowser(opts.headless);
      page = await browser.newPage();
      tmpl = await captureTemplate(page, opts.headless ? 30 : 90);
      if (!tmpl) {
        const shot = path.join(outDir, '_debug_screenshot.png');
        await page.screenshot({ path: shot, fullPage: true });
        console.error(`Could not detect the site's search request. A screenshot of what the browser saw is in ${shot}`);
        process.exitCode = 1;
        return;
      }
      console.log('Search request detected. Starting keywords.\n');
    }

    for (let i = 0; i < keywords.length; i++) {
      const kw = keywords[i];
      log(`[${i + 1}/${keywords.length}] ${kw} ... `);
      const fname = fileNameFor(kw, used);
      if (opts.skipExisting && fs.existsSync(path.join(outDir, fname))) {
        console.log(`skipped, ${fname} already exists`);
        summary.push({ keyword: clean(kw), total_found: null, rows_saved: null, file: fname,
                       error: 'skipped (file from an earlier run)' });
        continue;
      }
      try {
        let { rows, total } = await searchKeyword(page, tmpl, kw, opts.max, opts.delay, !opts.allFields);
        if (!opts.allFields && rows.length) {
          const perMin = opts.apiKey ? opts.batchesPerMin * 25 + 55 : 60 / (opts.lookupDelay * 1.25);
          const mins = Math.max(1, Math.ceil(rows.length / perMin));
          log(`${rows.length} trademarks, looking up contacts (about ${mins} min)... `);
          try {
            if (opts.apiKey) {
              const searchRows = rows;
              let shown = 0;
              try {
                await lookupContactsApi(searchRows.map(r => r.serialNumber), opts.apiKey, opts.batchesPerMin,
                  (done, total) => { if (done - shown >= 100 && done < total) { shown = done; log(`${done}/${total}... `); } });
              } catch (e) {
                e.partial = searchRows.filter(r => detailCache.has(r.serialNumber))
                                      .map(r => contactRow(detailCache.get(r.serialNumber), r));
                throw e;
              }
              rows = dropEmptyPhone(searchRows.map(r => contactRow(detailCache.get(r.serialNumber) || NO_DETAILS, r)));
            } else {
              rows = dropEmptyPhone(await lookupContacts(page, tmpl, rows, opts.lookupDelay));
            }
          } catch (e) {
            // Blocked for good: save what we got as a partial file, then stop the run.
            const partial = e.partial || [];
            const pname = fname.replace(/\.xlsx$/, ' (partial).xlsx');
            if (partial.length) await writeXlsx(path.join(outDir, pname), dropEmptyPhone(partial));
            console.log(`\nSTOPPED: ${e.message}`);
            summary.push({ keyword: clean(kw), total_found: total, rows_saved: partial.length,
                           file: partial.length ? pname : '', error: clean(e.message) });
            break;
          }
        }
        await writeXlsx(path.join(outDir, fname), rows.length ? rows : [{ result: 'No results' }]);
        const note = total == null || rows.length >= total ? '' : ` (site reports ${total} total)`;
        console.log(`${rows.length} rows -> ${fname}${note}`);
        summary.push({ keyword: clean(kw), total_found: total, rows_saved: rows.length, file: fname, error: '' });
      } catch (e) {
        console.log(`FAILED: ${e.message}`);
        summary.push({ keyword: clean(kw), total_found: null, rows_saved: 0, file: '', error: clean(e.message) });
      }
      if (i < keywords.length - 1) await pause(opts.delay);
    }
  } finally {
    if (browser) await browser.close();
    if (summary.length) {
      await writeXlsx(path.join(outDir, '_summary.xlsx'), summary, 'Summary');
      console.log(`\nDone. Files are in ${outDir} (see _summary.xlsx).`);
    }
  }
}

main().catch(e => { console.error(e); process.exit(1); });
