/* يفتح صفحة الدخول ويملأ البيانات. البيانات تُحفظ في ذاكرة الجلسة فقط وتُمسح فور الاستخدام أو بعد 3 دقائق. */
const TTL = 3 * 60 * 1000;
const busy = new Set();

chrome.runtime.onMessage.addListener((msg, sender, send) => {
  if (!msg || msg.type !== 'LOGIN') return;
  if (!sender.tab || !String(sender.url || '').startsWith('https://maktabb.github.io/Tax/')) { send({ ok: false, error: 'مصدر غير مسموح' }); return; }
  startLogin(msg).then(() => send({ ok: true }), e => send({ ok: false, error: String(e && e.message || e) }));
  return true;
});

async function startLogin(m) {
  let u; try { u = new URL(m.url); } catch (e) { throw new Error('رابط غير صالح'); }
  if (u.protocol !== 'https:') throw new Error('الرابط لازم يبدأ بـ https');
  const tab = await chrome.tabs.create({ url: u.href, active: true });
  await chrome.storage.session.set({ ['p' + tab.id]: { username: m.username, password: m.password, autoSubmit: !!m.autoSubmit, exp: Date.now() + TTL } });
}

chrome.tabs.onUpdated.addListener((tabId, info, tab) => { if (info.status === 'complete') tryFill(tabId, tab); });
chrome.tabs.onRemoved.addListener(tabId => chrome.storage.session.remove('p' + tabId));
chrome.action.onClicked.addListener(async tab => { // نقرة على أيقونة الإضافة = إذن المستخدم للموقع
  const key = 'p' + tab.id; const st = await chrome.storage.session.get(key); if (!st[key]) return;
  try { const o = new URL(tab.url).origin + '/*'; await chrome.permissions.request({ origins: [o] }); } catch (e) { }
  tryFill(tab.id, tab);
});

async function tryFill(tabId, tab) {
  const key = 'p' + tabId; if (busy.has(tabId)) return;
  const st = await chrome.storage.session.get(key); const p = st[key]; if (!p) return;
  if (Date.now() > p.exp) { chrome.storage.session.remove(key); return; }
  let origin; try { origin = new URL(tab.url).origin + '/*'; } catch (e) { return; }
  if (!/^https:/.test(tab.url) || tab.url.startsWith('https://maktabb.github.io/Tax/')) return;
  if (!(await chrome.permissions.contains({ origins: [origin] }))) { chrome.action.setBadgeText({ tabId, text: '!' }); chrome.action.setBadgeBackgroundColor({ tabId, color: '#c9a227' }); return; }
  busy.add(tabId);
  try {
    const res = await chrome.scripting.executeScript({ target: { tabId, allFrames: true }, func: fillForm, args: [p.username, p.password, p.autoSubmit] });
    if (res.some(r => r.result && String(r.result).startsWith('filled'))) { await chrome.storage.session.remove(key); chrome.action.setBadgeText({ tabId, text: '' }); }
  } catch (e) { /* نحاول مرة أخرى مع التنقل التالي */ }
  finally { busy.delete(tabId); }
}

/* تعمل داخل صفحة المنظومة */
async function fillForm(user, pass, auto) {
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const vis = el => { const r = el.getBoundingClientRect(); const cs = getComputedStyle(el); return r.width > 0 && r.height > 0 && cs.visibility !== 'hidden' && cs.display !== 'none' && !el.disabled; };
  const setVal = (el, v) => {
    const d = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value'); el.focus(); d.set.call(el, v);
    ['input', 'change', 'blur'].forEach(t => el.dispatchEvent(new Event(t, { bubbles: true })));
  };
  for (let i = 0; i < 40; i++) {
    const pw = [...document.querySelectorAll('input[type=password]')].find(vis);
    if (pw) {
      const inputs = [...document.querySelectorAll('input')].filter(vis); const idx = inputs.indexOf(pw); let u = null;
      for (let j = idx - 1; j >= 0; j--) { const t = (inputs[j].type || 'text').toLowerCase(); if (['text', 'email', 'tel', 'number', ''].includes(t)) { u = inputs[j]; break; } }
      if (u) setVal(u, user); setVal(pw, pass);
      const cap = !!document.querySelector('iframe[src*="recaptcha"],.g-recaptcha,iframe[src*="hcaptcha"],[class*="captcha" i]');
      if (auto && !cap) {
        const scope = pw.closest('form') || document;
        const btn = scope.querySelector('button[type=submit],input[type=submit]') || [...scope.querySelectorAll('button')].find(vis);
        if (btn) { await sleep(300); btn.click(); }
      }
      return cap ? 'filled-captcha' : 'filled';
    }
    await sleep(500);
  }
  return 'none';
}
