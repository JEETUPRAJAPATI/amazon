import express from 'express';
import multer from 'multer';
import XLSX from 'xlsx';
import puppeteer from 'puppeteer-core';
import notifier from 'node-notifier';
import fs from 'node:fs';
import path from 'node:path';
import { exec } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT) || 4300;

// ---------- Chrome ----------
const CHROME_CANDIDATES = [
  process.env.CHROME_PATH,
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
  'C:\\Program Files (x86)\\Google\\Chrome\\Application\\chrome.exe',
  path.join(process.env.LOCALAPPDATA || '', 'Google\\Chrome\\Application\\chrome.exe'),
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
].filter(Boolean);
const CHROME_PATH = CHROME_CANDIDATES.find((p) => fs.existsSync(p));

// ---------- State ----------
// The product list is saved to data/items.json so it survives a server restart.
const DATA_FILE = process.env.DATA_FILE || path.join(__dirname, 'data', 'items.json');
/** @type {Array<any>} */
let items = [];
try {
  items = JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  for (const i of items) {
    if (i.status === 'running') i.status = 'stopped';
    if (i.previewStatus === 'loading') i.previewStatus = 'pending';
  }
} catch { items = []; }
let nextId = items.reduce((m, i) => Math.max(m, i.id), 0) + 1;
let saveTimer = null;
function saveItems() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try {
      fs.mkdirSync(path.dirname(DATA_FILE), { recursive: true });
      fs.writeFileSync(DATA_FILE, JSON.stringify(items, null, 2));
    } catch (e) { console.error('Could not save list:', e.message); }
  }, 1000);
}
const run = { running: false, stopRequested: false, currentId: null, browser: null, page: null, startedAt: null, loop: true, round: 0 };
const preview = { running: false, browser: null };
const clients = new Set();

function broadcast(type, data) {
  if (type === 'items' || type === 'item') saveItems();
  const msg = `event: ${type}\ndata: ${JSON.stringify(data)}\n\n`;
  for (const res of clients) res.write(msg);
}
const pushItem = (item) => broadcast('item', item);
const pushRun = () =>
  broadcast('run', { running: run.running, currentId: run.currentId, startedAt: run.startedAt, loop: run.loop, round: run.round });
const log = (text, level = 'info') => {
  const entry = { time: new Date().toLocaleTimeString(), text, level };
  console.log(`[${entry.time}] ${text}`);
  broadcast('log', entry);
};

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const rand = (min, max) => Math.floor(min + Math.random() * (max - min + 1));

// ---------- Excel parsing ----------
function extractAsin(url) {
  const m = String(url).match(/(?:\/dp\/|\/gp\/product\/|\/ASIN\/|\/gp\/aw\/d\/)([A-Z0-9]{10})/i);
  return m ? m[1].toUpperCase() : '';
}

/** "90", "90s", "2m", "2 min", "1:30", 2 (+unit) -> seconds */
function parseDuration(value, unitHint) {
  if (value === '' || value === null || value === undefined) return null;
  const unit = String(unitHint || '').toLowerCase();
  if (typeof value === 'number') return Math.round(unit.startsWith('m') ? value * 60 : value);
  const s = String(value).trim().toLowerCase();
  const colon = s.match(/^(\d+):(\d{1,2})$/);
  if (colon) return Number(colon[1]) * 60 + Number(colon[2]);
  const num = parseFloat(s);
  if (Number.isNaN(num)) return null;
  if (/m(in)?/.test(s.replace(/[\d.\s]/g, '')) || (!/s/.test(s) && unit.startsWith('m'))) return Math.round(num * 60);
  return Math.round(num);
}

function parseSheet(buffer, defaultSeconds) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  if (!ws || !ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const cellAt = (r, c) => ws[XLSX.utils.encode_cell({ r, c })];
  const textAt = (r, c) => {
    const cell = cellAt(r, c);
    if (!cell) return '';
    if (cell.l && cell.l.Target) return cell.l.Target; // hyperlink cell
    return cell.v ?? '';
  };

  // detect header row
  const first = [];
  for (let c = range.s.c; c <= range.e.c; c++) first.push(String(textAt(range.s.r, c)).toLowerCase());
  const hasHeader = !first.some((v) => v.includes('http'));
  let urlCol = -1, timeCol = -1, unitCol = -1, timeIsMinutes = false;
  if (hasHeader) {
    first.forEach((h, i) => {
      const c = range.s.c + i;
      if (urlCol < 0 && /(url|link|product)/.test(h)) urlCol = c;
      else if (timeCol < 0 && /(time|duration|sec|min)/.test(h)) {
        timeCol = c;
        timeIsMinutes = /min/.test(h);
      } else if (unitCol < 0 && /unit/.test(h)) unitCol = c;
    });
  }
  const startRow = hasHeader ? range.s.r + 1 : range.s.r;

  const out = [];
  for (let r = startRow; r <= range.e.r; r++) {
    let url = '';
    if (urlCol >= 0) url = String(textAt(r, urlCol)).trim();
    if (!url.startsWith('http')) {
      // fallback: first cell in the row that looks like a URL
      for (let c = range.s.c; c <= range.e.c; c++) {
        const v = String(textAt(r, c)).trim();
        if (/^https?:\/\//i.test(v)) { url = v; break; }
      }
    }
    if (!/^https?:\/\//i.test(url)) continue;

    let seconds = null;
    if (timeCol >= 0) {
      const unit = unitCol >= 0 ? textAt(r, unitCol) : timeIsMinutes ? 'min' : 'sec';
      seconds = parseDuration(cellAt(r, timeCol)?.v ?? '', unit);
    } else {
      // fallback: a number in the column right after the URL
      for (let c = range.s.c; c <= range.e.c; c++) {
        const v = cellAt(r, c)?.v;
        if (typeof v === 'number') { seconds = parseDuration(v, 'sec'); break; }
      }
    }
    out.push(makeItem(url, seconds && seconds > 0 ? seconds : defaultSeconds));
  }
  return out;
}

function makeItem(url, seconds) {
  return {
    id: nextId++,
    url,
    asin: extractAsin(url),
    seconds,
    title: '',
    image: '',
    price: '',
    rating: '',
    reviews: '',
    previewStatus: 'pending', // pending | loading | ok | failed
    status: 'pending', // pending | running | done | stopped | error
    elapsed: 0,
    note: '',
  };
}

// ---------- Browser helpers ----------
async function launchBrowser({ headless }) {
  if (!CHROME_PATH) throw new Error('Chrome / Edge not found. Set CHROME_PATH env variable.');
  return puppeteer.launch({
    executablePath: CHROME_PATH,
    headless,
    defaultViewport: null,
    args: [
      '--incognito',
      '--start-maximized',
      '--no-first-run',
      '--no-default-browser-check',
      '--disable-notifications',
      '--lang=en-IN',
    ],
  });
}

async function isCaptcha(page) {
  return page
    .evaluate(() => !!document.querySelector('form[action*="validateCaptcha"], #captchacharacters'))
    .catch(() => false);
}

// ---------- Preview (headless) ----------
async function runPreview() {
  if (preview.running) return; // the running loop picks up new pending items itself
  preview.running = true;
  let browser;
  try {
    browser = await launchBrowser({ headless: true });
    preview.browser = browser;
    const ctx = await browser.createBrowserContext();
    const page = await ctx.newPage();
    await page.setRequestInterception(true);
    page.on('request', (req) => {
      const t = req.resourceType();
      if (t === 'image' || t === 'font' || t === 'media') req.abort().catch(() => {});
      else req.continue().catch(() => {});
    });

    while (true) {
      const item = items.find((i) => i.previewStatus === 'pending');
      if (!item) break;
      item.previewStatus = 'loading';
      pushItem(item);
      try {
        await page.goto(item.url, { waitUntil: 'domcontentloaded', timeout: 45000 });
        if (await isCaptcha(page)) throw new Error('Amazon showed a captcha');
        const info = await page.evaluate(() => {
          const txt = (sel) => document.querySelector(sel)?.textContent?.trim() || '';
          const img = document.querySelector('#landingImage, #imgBlkFront, #main-image');
          let image = img?.getAttribute('data-old-hires') || '';
          if (!image) {
            const dyn = img?.getAttribute('data-a-dynamic-image');
            if (dyn) try { image = Object.keys(JSON.parse(dyn))[0]; } catch {}
          }
          if (!image) image = img?.getAttribute('src') || '';
          const price =
            txt('#corePriceDisplay_desktop_feature_div .a-price .a-offscreen') ||
            txt('#corePrice_feature_div .a-price .a-offscreen') ||
            txt('.a-price .a-offscreen');
          return {
            title: txt('#productTitle'),
            image,
            price,
            rating: document.querySelector('#acrPopover')?.getAttribute('title') || txt('#acrPopover .a-icon-alt'),
            reviews: txt('#acrCustomerReviewText'),
          };
        });
        Object.assign(item, info, { previewStatus: info.title ? 'ok' : 'failed' });
        if (!info.title) item.note = 'Title not found on page';
      } catch (e) {
        item.previewStatus = 'failed';
        item.note = `Preview: ${e.message.split('\n')[0]}`;
      }
      pushItem(item);
    }
  } catch (e) {
    log(`Preview failed: ${e.message}`, 'error');
    for (const i of items) if (i.previewStatus === 'loading') { i.previewStatus = 'failed'; pushItem(i); }
  } finally {
    preview.running = false;
    preview.browser = null;
    await browser?.close().catch(() => {});
  }
}

// ---------- Browse one product ----------
async function interruptibleSleep(ms, deadline) {
  const end = Math.min(Date.now() + ms, deadline);
  while (Date.now() < end) {
    if (run.stopRequested) return;
    await sleep(Math.min(250, end - Date.now()));
  }
}

/** Hover the image thumbnails quickly (main image changes on hover). Max ~maxMs. */
async function hoverImages(page, deadline, maxMs = 5000) {
  const thumbs = await page.$$('#altImages li.imageThumbnail, #altImages .a-button-thumbnail');
  const until = Math.min(deadline, Date.now() + maxMs);
  for (const t of thumbs) {
    if (run.stopRequested || Date.now() >= until) break;
    try { await t.hover(); } catch {}
    await interruptibleSleep(rand(600, 1000), until);
  }
}

const scrollInfo = (page) =>
  page
    .evaluate(() => ({
      y: window.scrollY,
      view: window.innerHeight,
      height: document.documentElement.scrollHeight,
    }))
    .catch(() => null);

/**
 * Continuously & smoothly scroll to the bottom (dir=1) or top (dir=-1) in `ms` milliseconds.
 * The target is re-read every frame, so lazy-loaded content that makes the page longer is still covered.
 */
async function scrollTo(page, dir, ms) {
  if (run.stopRequested || ms <= 0) return;
  await page
    .evaluate(
      (dir, ms) =>
        new Promise((resolve) => {
          window.__stopScroll = false;
          const startY = window.scrollY;
          const t0 = performance.now();
          const ease = (t) => (t < 0.5 ? 2 * t * t : 1 - Math.pow(-2 * t + 2, 2) / 2);
          const frame = (now) => {
            const t = Math.min(1, (now - t0) / ms);
            const bottom = document.documentElement.scrollHeight - window.innerHeight;
            const target = dir > 0 ? bottom : 0;
            window.scrollTo(0, startY + (target - startY) * ease(t));
            if (t < 1 && !window.__stopScroll) requestAnimationFrame(frame);
            else {
              window.scrollTo(0, dir > 0 ? document.documentElement.scrollHeight : 0);
              resolve();
            }
          };
          requestAnimationFrame(frame);
        }),
      dir,
      ms,
    )
    .catch(() => {});
}

async function browseProduct(browser, item) {
  const ctx = await browser.createBrowserContext(); // fresh incognito session per product
  const page = await ctx.newPage();
  // Close the previous product's window only now: if Chrome is left with no window at all it quits.
  await run.prevCtx?.close().catch(() => {});
  run.prevCtx = ctx;
  run.page = page;
  try {
    await page.bringToFront();
    log(`Opening #${item.id} ${item.asin || item.url}`);
    await page.goto(item.url, { waitUntil: 'domcontentloaded', timeout: 60000 });

    const start = Date.now();
    const deadline = start + item.seconds * 1000;
    const ticker = setInterval(() => {
      item.elapsed = Math.min(item.seconds, Math.round((Date.now() - start) / 1000));
      pushItem(item);
    }, 1000);

    try {
      if (await isCaptcha(page)) {
        item.note = 'Captcha shown — solve it in the browser window, timer is running';
        log(item.note, 'warn');
        pushItem(item);
      }
      // Time plan (T = total seconds), e.g. T=20 -> ~3s images, ~7s full scroll down, rest up/down ~4s each
      const T = item.seconds * 1000;
      const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
      const imagesMs = clamp(T * 0.15, 1500, 6000);
      const fullDownMs = clamp(T * 0.35, 4000, 40000);
      const passMs = clamp(T * 0.2, 3000, 15000);

      await interruptibleSleep(800, deadline);

      // 1) look at the product images for a few seconds
      await hoverImages(page, deadline, imagesMs);

      // 2) scroll the WHOLE page down to the bottom (always completes)
      await scrollTo(page, 1, fullDownMs);
      const s = await scrollInfo(page);
      if (s && !run.stopRequested) {
        log(`#${item.id} full page scrolled to bottom (${s.height}px) at ${Math.round((Date.now() - start) / 1000)}s`);
      }
      await interruptibleSleep(rand(500, 900), deadline);

      // 3) keep scrolling up and down until the time is over
      let dir = -1;
      let passes = 0;
      while (!run.stopRequested && deadline - Date.now() > 1200) {
        await scrollTo(page, dir, Math.min(passMs, deadline - Date.now() - 300));
        passes++;
        dir = -dir;
        await interruptibleSleep(rand(400, 800), deadline);
      }
      await interruptibleSleep(deadline - Date.now(), deadline);
      if (passes) log(`#${item.id} scrolled up/down ${passes} time(s)`);
    } finally {
      clearInterval(ticker);
    }
    item.elapsed = Math.min(item.seconds, Math.round((Date.now() - start) / 1000));
  } finally {
    run.page = null;
    // ctx is closed when the next product opens (or when the run ends)
  }
}

// ---------- Run all ----------
async function runAll({ gapSeconds }) {
  run.running = true;
  run.stopRequested = false;
  run.startedAt = Date.now();
  run.round = 0;
  pushRun();
  let done = 0, failed = 0, total = 0;
  try {
    run.browser = await launchBrowser({ headless: false });
    run.browser.on('disconnected', () => {
      if (run.running) { run.stopRequested = true; log('Browser window was closed — stopping', 'warn'); }
    });

    // One round = every product once, start to end. With loop on, rounds repeat until Stop.
    do {
      run.round++;
      if (run.round > 1) {
        for (const i of items) { i.status = 'pending'; i.elapsed = 0; i.note = ''; }
        broadcast('items', items);
      }
      pushRun();
      const queue = items.filter((i) => i.status !== 'done');
      let roundDone = 0;
      log(`Round ${run.round} started — ${queue.length} product(s)${run.loop ? ' (loop on)' : ''}`);

      for (let idx = 0; idx < queue.length; idx++) {
        const item = queue[idx];
        if (run.stopRequested) break;
        if (!items.includes(item)) continue; // removed meanwhile
        run.currentId = item.id;
        item.status = 'running';
        item.elapsed = 0;
        item.note = '';
        total++;
        pushItem(item);
        pushRun();
        try {
          await browseProduct(run.browser, item);
          item.status = run.stopRequested ? 'stopped' : 'done';
          if (item.status === 'done') { done++; roundDone++; log(`Done #${item.id} (${item.seconds}s)`, 'success'); }
        } catch (e) {
          if (run.stopRequested) {
            item.status = 'stopped'; // browser closed / Stop pressed — not a real error
          } else {
            item.status = 'error';
            item.note = e.message.split('\n')[0];
            failed++;
            log(`Error #${item.id}: ${item.note}`, 'error');
          }
        }
        pushItem(item);
        if (gapSeconds > 0 && !run.stopRequested && (idx < queue.length - 1 || run.loop)) {
          await interruptibleSleep(gapSeconds * 1000, Infinity);
        }
      }

      if (!run.stopRequested && run.loop) {
        log(`Round ${run.round} completed — starting again from the first product`, 'success');
        // nothing worked this round (no internet / blocked)? wait a bit instead of spinning
        if (!roundDone) await interruptibleSleep(30000, Infinity);
      }
    } while (run.loop && !run.stopRequested && items.length);
  } catch (e) {
    log(`Run failed: ${e.message}`, 'error');
  } finally {
    const stopped = run.stopRequested;
    run.running = false; // set before close so 'disconnected' isn't treated as a manual close
    run.prevCtx = null;
    await run.browser?.close().catch(() => {});
    run.browser = null;
    run.currentId = null;
    for (const i of items) if (i.status === 'running') { i.status = 'stopped'; pushItem(i); }
    pushRun();

    const title = stopped ? 'Amazon viewer stopped' : 'Amazon viewer completed';
    const rounds = run.round > 1 ? ` in ${run.round} round(s)` : '';
    const message = `${done} product view(s) done${failed ? `, ${failed} failed` : ''}${rounds}`;
    log(`${title}: ${message}`, stopped ? 'warn' : 'success');
    broadcast('finished', { title, message, done, failed, total, stopped, rounds: run.round });
    notifier.notify({ title, message, sound: true, appID: 'Amazon Product Viewer' });
  }
}

// ---------- HTTP ----------
const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });
// Allow the CRM frontend (Vite on another port) to call this local server.
app.use((req, res, next) => {
  const origin = req.headers.origin || '';
  if (/^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(origin)) {
    res.set({
      'Access-Control-Allow-Origin': origin,
      'Access-Control-Allow-Methods': 'GET,POST,PATCH,DELETE,OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
    });
  }
  if (req.method === 'OPTIONS') return res.sendStatus(204);
  next();
});
app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

app.get('/api/health', (req, res) => res.json({ ok: true, chrome: CHROME_PATH || null, running: run.running }));

app.get('/api/events', (req, res) => {
  res.set({ 'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache', Connection: 'keep-alive' });
  res.flushHeaders();
  clients.add(res);
  res.write(`event: init\ndata: ${JSON.stringify({ items, chrome: CHROME_PATH || null, run: { running: run.running, currentId: run.currentId, loop: run.loop, round: run.round } })}\n\n`);
  const ping = setInterval(() => res.write(': ping\n\n'), 25000);
  req.on('close', () => { clearInterval(ping); clients.delete(res); });
});

app.post('/api/upload', upload.single('file'), (req, res) => {
  if (run.running) return res.status(409).json({ error: 'Stop the current run first' });
  if (!req.file) return res.status(400).json({ error: 'No file uploaded' });
  const defaultSeconds = Math.max(5, Number(req.body.defaultSeconds) || 60);
  let parsed;
  try {
    parsed = parseSheet(req.file.buffer, defaultSeconds);
  } catch (e) {
    return res.status(400).json({ error: `Could not read sheet: ${e.message}` });
  }
  if (!parsed.length) return res.status(400).json({ error: 'No product URLs found in the sheet' });
  items = req.body.append === 'true' ? items.concat(parsed) : parsed;
  broadcast('items', items);
  log(`Loaded ${parsed.length} product(s) from ${req.file.originalname}`);
  runPreview();
  res.json({ count: parsed.length });
});

app.post('/api/items', (req, res) => {
  const url = String(req.body.url || '').trim();
  if (!/^https?:\/\//i.test(url)) return res.status(400).json({ error: 'Enter a valid URL' });
  const item = makeItem(url, Math.max(5, Number(req.body.seconds) || 60));
  items.push(item);
  broadcast('items', items);
  runPreview();
  res.json(item);
});

app.patch('/api/items/:id', (req, res) => {
  const item = items.find((i) => i.id === Number(req.params.id));
  if (!item) return res.status(404).json({ error: 'Not found' });
  if (req.body.seconds !== undefined) item.seconds = Math.max(5, Math.round(Number(req.body.seconds)) || item.seconds);
  if (req.body.reset) { item.status = 'pending'; item.elapsed = 0; item.note = ''; }
  pushItem(item);
  res.json(item);
});

app.delete('/api/items/:id', (req, res) => {
  if (run.running && run.currentId === Number(req.params.id))
    return res.status(409).json({ error: 'This product is running now' });
  items = items.filter((i) => i.id !== Number(req.params.id));
  broadcast('items', items);
  res.json({ ok: true });
});

app.delete('/api/items', (req, res) => {
  if (run.running) return res.status(409).json({ error: 'Stop the current run first' });
  items = [];
  broadcast('items', items);
  res.json({ ok: true });
});

app.post('/api/items/all-seconds', (req, res) => {
  const s = Math.max(5, Math.round(Number(req.body.seconds)) || 60);
  for (const i of items) if (i.status !== 'running') i.seconds = s;
  broadcast('items', items);
  res.json({ ok: true });
});

app.post('/api/preview/retry', (req, res) => {
  for (const i of items) if (i.previewStatus === 'failed') { i.previewStatus = 'pending'; i.note = ''; }
  broadcast('items', items);
  runPreview();
  res.json({ ok: true });
});

app.post('/api/start', (req, res) => {
  if (run.running) return res.status(409).json({ error: 'Already running' });
  if (!items.length) return res.status(400).json({ error: 'Upload a sheet first' });
  if (typeof req.body.loop === 'boolean') run.loop = req.body.loop;
  const allDone = items.every((i) => i.status === 'done');
  if (req.body.restart || (run.loop && allDone)) for (const i of items) { i.status = 'pending'; i.elapsed = 0; i.note = ''; }
  if (!items.some((i) => i.status !== 'done')) return res.status(400).json({ error: 'All products are already done — use "Run all again"' });
  broadcast('items', items);
  runAll({ gapSeconds: Math.max(0, Number(req.body.gapSeconds) || 0) });
  res.json({ ok: true });
});

// Loop on/off — can be changed while running (off = finish the current round, then stop).
app.post('/api/loop', (req, res) => {
  run.loop = !!req.body.loop;
  log(run.loop ? 'Loop on — will keep running until Stop' : 'Loop off — will stop after this round', 'info');
  pushRun();
  res.json({ loop: run.loop });
});

app.post('/api/stop', (req, res) => {
  if (!run.running) return res.json({ ok: true });
  run.stopRequested = true;
  run.page?.evaluate(() => { window.__stopScroll = true; }).catch(() => {});
  log('Stop requested', 'warn');
  res.json({ ok: true });
});

app.get('/api/template', (req, res) => {
  const ws = XLSX.utils.aoa_to_sheet([
    ['Product URL', 'Time', 'Unit'],
    ['https://www.amazon.in/dp/B0FPRNQ21M', 2, 'min'],
    ['https://www.amazon.in/dp/B0FPRNQ21M', 90, 'sec'],
  ]);
  ws['!cols'] = [{ wch: 60 }, { wch: 8 }, { wch: 8 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Products');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.set({
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': 'attachment; filename="amazon-products-template.xlsx"',
  });
  res.send(buf);
});

// Download the current list with results (same columns as the template, so it can be uploaded again).
app.get('/api/export', (req, res) => {
  const fmtUnit = (s) => (s % 60 === 0 && s >= 60 ? [s / 60, 'min'] : [s, 'sec']);
  const rows = items.map((i) => {
    const [time, unit] = fmtUnit(i.seconds);
    return [i.url, time, unit, i.asin, i.title, i.price, i.rating, i.status, i.elapsed, i.note];
  });
  const ws = XLSX.utils.aoa_to_sheet([
    ['Product URL', 'Time', 'Unit', 'ASIN', 'Title', 'Price', 'Rating', 'Status', 'Viewed (sec)', 'Note'],
    ...rows,
  ]);
  ws['!cols'] = [{ wch: 60 }, { wch: 8 }, { wch: 8 }, { wch: 12 }, { wch: 50 }, { wch: 12 }, { wch: 22 }, { wch: 10 }, { wch: 12 }, { wch: 40 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Products');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  const stamp = new Date().toISOString().slice(0, 10);
  res.set({
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="amazon-products-${stamp}.xlsx"`,
  });
  res.send(buf);
});

app.listen(PORT, () => {
  const url = `http://localhost:${PORT}`;
  console.log(`\n  Amazon Product Viewer running at ${url}`);
  console.log(`  Browser: ${CHROME_PATH || 'NOT FOUND — set CHROME_PATH'}\n`);
  if (items.length) console.log(`  Loaded ${items.length} saved product(s) from data/items.json\n`);
  if (items.some((i) => i.previewStatus === 'pending')) runPreview();
  if (process.platform === 'win32' && !process.env.NO_OPEN) exec(`start "" "${url}"`);
});

const shutdown = async () => {
  await run.browser?.close().catch(() => {});
  await preview.browser?.close().catch(() => {});
  process.exit(0);
};
process.on('SIGINT', shutdown);
process.on('SIGTERM', shutdown);
