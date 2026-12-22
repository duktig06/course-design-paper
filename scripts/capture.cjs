// Local web projects only. Install Playwright beside a working copy or expose it via NODE_PATH.
// Features: plan.json schema validation, waitForUrl readiness polling, step retries,
// sensitive-text auto-masking, and auto-emitted figures.json blocks ready for draft.json.
const fs = require('node:fs');
const http = require('node:http');
const https = require('node:https');
const path = require('node:path');

const ALLOWED_ACTIONS = new Set(['click', 'fill', 'select', 'wait', 'expect', 'shot']);
const LOCAL_HOSTS = new Set(['127.0.0.1', 'localhost', '[::1]']);

function validatePlan(plan) {
  if (!plan || typeof plan !== 'object' || Array.isArray(plan)) {
    throw new Error('plan.json 须为 JSON 对象');
  }
  if (typeof plan.url !== 'string' || !plan.url.trim()) {
    throw new Error('plan.json 缺少有效的 url 字段');
  }
  const url = new URL(plan.url);
  if (!['http:', 'https:'].includes(url.protocol) || !LOCAL_HOSTS.has(url.hostname) || url.username || url.password) {
    throw new Error('Only local loopback test URLs (127.0.0.1 / localhost / [::1]) are supported');
  }
  if (!Array.isArray(plan.steps) || plan.steps.length === 0) {
    throw new Error('plan.json 须包含非空 steps 数组');
  }
  plan.steps.forEach((s, idx) => {
    if (!s || typeof s !== 'object' || !ALLOWED_ACTIONS.has(s.action)) {
      throw new Error(`steps[${idx}] 缺少合法 action（允许: ${[...ALLOWED_ACTIONS].join(', ')}）`);
    }
    if (['click', 'fill', 'select', 'wait', 'expect'].includes(s.action) && !s.selector) {
      throw new Error(`steps[${idx}] (${s.action}) 缺少 selector`);
    }
    if (s.action === 'shot') {
      if (!s.name || !/^[a-z0-9_-]+\.png$/i.test(s.name)) {
        throw new Error(`steps[${idx}] (shot) 的 name 须为简单 PNG 文件名 (如 result.png)`);
      }
    }
  });
  return url;
}

function probeUrl(targetUrl, timeoutMs = 2000) {
  return new Promise(resolve => {
    const client = targetUrl.protocol === 'https:' ? https : http;
    const req = client.get(targetUrl, { timeout: timeoutMs }, res => {
      res.resume();
      resolve(res.statusCode >= 200 && res.statusCode < 500);
    });
    req.on('error', () => resolve(false));
    req.on('timeout', () => { req.destroy(); resolve(false); });
  });
}

async function waitForUrl(targetUrl, maxWaitMs = 15000, intervalMs = 500) {
  const deadline = Date.now() + maxWaitMs;
  while (Date.now() < deadline) {
    if (await probeUrl(targetUrl)) return true;
    await new Promise(r => setTimeout(r, intervalMs));
  }
  return false;
}

async function runWithRetry(fn, retries = 1) {
  let lastErr;
  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      return await fn();
    } catch (err) {
      lastErr = err;
      if (attempt < retries) {
        await new Promise(r => setTimeout(r, 400));
      }
    }
  }
  throw lastErr;
}

async function maskSensitiveText(page, extraPatterns = []) {
  const defaults = [
    '[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\\.[A-Za-z]{2,}',
    '(?:sk-|ghp_|gho_)[A-Za-z0-9_]{12,}',
    '/Users/[A-Za-z0-9._-]+',
    '[A-Za-z]:\\\\Users\\\\[A-Za-z0-9._-]+',
  ];
  const patterns = [...defaults, ...extraPatterns];
  await page.evaluate(rawPatterns => {
    const regexes = rawPatterns.map(p => new RegExp(p, 'g'));
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);
    for (const node of nodes) {
      let txt = node.nodeValue || '';
      let changed = false;
      for (const re of regexes) {
        if (re.test(txt)) {
          txt = txt.replace(re, '[REDACTED]');
          changed = true;
        }
      }
      if (changed) node.nodeValue = txt;
    }
  }, patterns);
}

async function main() {
  if (process.argv.includes('--validate-only')) {
    const planPath = process.argv[2];
    const plan = JSON.parse(fs.readFileSync(planPath, 'utf8'));
    validatePlan(plan);
    console.log(JSON.stringify({ ok: true, validated: true, steps: plan.steps.length }));
    return;
  }
  const { chromium } = require('playwright');
  const plan = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
  const out = path.resolve(process.argv[3]);
  const url = validatePlan(plan);

  if (plan.waitForUrl !== false) {
    const waitMs = Number(plan.waitForUrlMs || 15000);
    const ready = await waitForUrl(url, waitMs);
    if (!ready) throw new Error(`Local service did not become ready within ${waitMs}ms: ${url.href}`);
  }

  fs.mkdirSync(out, { recursive: true });
  const browser = await chromium.launch({
    headless: true,
    ...(process.env.USE_LOCAL_CHROME === '1' ? { channel: 'chrome' } : {}),
  });
  const figures = [];
  try {
    const ctx = await browser.newContext({
      viewport: plan.viewport || { width: 1440, height: 960 },
      deviceScaleFactor: 1.5,
      acceptDownloads: false,
      serviceWorkers: 'block',
      locale: 'zh-CN',
    });
    await ctx.route('**/*', route => {
      const raw = route.request().url();
      if (raw.startsWith('data:') || /^blob:https?:\/\/(127\.0\.0\.1|localhost|\[::1\])(?::|\/)/i.test(raw)) {
        return route.continue();
      }
      const u = new URL(raw);
      return ['http:', 'https:'].includes(u.protocol) && LOCAL_HOSTS.has(u.hostname)
        ? route.continue() : route.abort();
    });
    const page = await ctx.newPage();
    page.setDefaultTimeout(Number(plan.timeoutMs || 12000));
    const res = await runWithRetry(() => page.goto(url.href, { waitUntil: 'domcontentloaded' }), Number(plan.retries || 1));
    if (!res || !res.ok()) throw new Error('Local page failed');

    for (const s of plan.steps) {
      const retries = Number(s.retries ?? plan.stepRetries ?? 1);
      const el = s.selector && page.locator(s.selector);
      await runWithRetry(async () => {
        switch (s.action) {
          case 'click': await el.click(); break;
          case 'fill': await el.fill(String(s.value ?? '')); break;
          case 'select': await el.selectOption(String(s.value ?? '')); break;
          case 'wait': await el.waitFor({ state: 'visible' }); break;
          case 'expect':
            await el.waitFor({ state: 'visible' });
            if (!(await el.innerText()).includes(String(s.text ?? ''))) {
              throw new Error(`Unexpected test result for selector ${s.selector}`);
            }
            break;
          case 'shot': {
            const dest = path.join(out, s.name);
            if (fs.existsSync(dest)) throw new Error(`Refusing to overwrite screenshot: ${s.name}`);
            await page.evaluate(() => document.fonts.ready);
            if (plan.redactSensitiveText !== false) {
              await maskSensitiveText(page, Array.isArray(plan.redactPatterns) ? plan.redactPatterns : []);
            }
            const mask = (s.mask || []).map(sel => page.locator(sel));
            const data = await (el || page).screenshot({ animations: 'disabled', mask, maskColor: '#424242' });
            fs.writeFileSync(dest, data, { flag: 'wx' });
            const caption = s.caption || `界面实测截图（${path.basename(s.name, '.png')}）`;
            figures.push({
              figure: caption,
              file: path.join(path.basename(out), s.name).replace(/\\/g, '/'),
              width: Number(s.width || 13),
              lead: s.lead || `系统运行结果如{ref}所示。`,
              note: s.note || `本机回环测试环境（${url.host}）自动采集并脱敏。`,
              analysis: s.analysis || `由{ref}可见目标界面按预期呈现，关键输出与测试用例一致。`,
            });
            console.log('Saved', s.name);
            break;
          }
          default:
            throw new Error(`Unknown step: ${s.action}`);
        }
      }, s.action === 'shot' ? 0 : retries);
    }
    if (figures.length > 0) {
      fs.writeFileSync(path.join(out, 'figures.json'), JSON.stringify(figures, null, 2) + '\n', 'utf8');
    }
  } finally {
    await browser.close();
  }
}

main().catch(e => {
  console.error(JSON.stringify({ ok: false, code: 'CAPTURE_ERROR', message: e.message }));
  process.exitCode = 1;
});
