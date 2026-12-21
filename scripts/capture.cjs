// Local web projects only. Install Playwright beside a working copy or expose it via NODE_PATH.
const fs = require('node:fs'), path = require('node:path');
const {chromium} = require('playwright');
async function main() {
  const plan = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
  const out = path.resolve(process.argv[3]);
  const url = new URL(plan.url);
  if (!['http:', 'https:'].includes(url.protocol) ||
      !['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname) ||
      url.username || url.password) throw Error('Only local test URLs are supported');
  fs.mkdirSync(out, {recursive:true});
  const browser = await chromium.launch({headless:true, ...(process.env.USE_LOCAL_CHROME==='1'?{channel:'chrome'}:{})});
  try {
    const ctx = await browser.newContext({viewport:{width:1440,height:960}, deviceScaleFactor:1.5,
      acceptDownloads:false, serviceWorkers:'block', locale:'zh-CN'});
    await ctx.route('**/*', route => {
      const raw = route.request().url();
      if (raw.startsWith('data:') || /^blob:https?:\/\/(127\.0\.0\.1|localhost|\[::1\])(?::|\/)/i.test(raw)) {
        return route.continue();
      }
      const u = new URL(raw);
      return ['http:','https:'].includes(u.protocol) && ['127.0.0.1','localhost','[::1]'].includes(u.hostname)
        ? route.continue() : route.abort();
    });
    const page = await ctx.newPage();
    page.setDefaultTimeout(12000);
    const res = await page.goto(url.href,{waitUntil:'domcontentloaded'});
    if (!res || !res.ok()) throw Error('Local page failed');
    for (const s of plan.steps) {
      const el = s.selector && page.locator(s.selector);
      switch (s.action) {
        case 'click': await el.click(); break;
        case 'fill': await el.fill(s.value); break;
        case 'select': await el.selectOption(s.value); break;
        case 'wait': await el.waitFor({state:'visible'}); break;
        case 'expect':
          await el.waitFor({state:'visible'});
          if (!(await el.innerText()).includes(s.text)) throw Error('Unexpected test result');
          break;
        case 'shot': {
          if (!/^[a-z0-9_-]+\.png$/i.test(s.name)) throw Error('Use a simple PNG filename');
          const dest = path.join(out,s.name);
          if (fs.existsSync(dest)) throw Error('Refusing to overwrite a screenshot');
          await page.evaluate(()=>document.fonts.ready);
          const mask = (s.mask || []).map(sel=>page.locator(sel));
          const data = await (el || page).screenshot({animations:'disabled',mask,maskColor:'#424242'});
          fs.writeFileSync(dest,data,{flag:'wx'});
          console.log('Saved',s.name); break;
        }
        default: throw Error('Unknown step');
      }
    }
  } finally { await browser.close(); }
}
main().catch(e=>{console.error(e.message);process.exitCode=1});
