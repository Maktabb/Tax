/* جسر بين صفحة المنصة والإضافة. يعمل فقط على https://maktabb.github.io/Tax/ */
(function () {
  const ORIGIN = location.origin;
  const hello = () => window.postMessage({ src: 'tp-ext', type: 'READY', version: chrome.runtime.getManifest().version }, ORIGIN);
  window.addEventListener('message', e => {
    if (e.source !== window || e.origin !== ORIGIN) return;
    const d = e.data;
    if (!d || d.src !== 'tp-page') return;
    if (d.type === 'PING') return hello();
    if (d.type === 'LOGIN') {
      chrome.runtime.sendMessage({ type: 'LOGIN', url: d.url, username: d.username, password: d.password, autoSubmit: !!d.autoSubmit }, res => {
        window.postMessage({ src: 'tp-ext', type: 'LOGIN_RESULT', ok: !!(res && res.ok), error: res && res.error || (chrome.runtime.lastError && chrome.runtime.lastError.message) || '', nonce: d.nonce }, ORIGIN);
      });
    }
  });
  hello();
})();
