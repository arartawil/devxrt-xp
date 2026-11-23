// Shared API helper — POST as text/plain so the browser sends a "simple" request (no CORS preflight)
window.api = async function (action, data) {
  const body = JSON.stringify(Object.assign({ action: action }, data || {}));
  let lastErr;
  for (let i = 0; i < 2; i++) {
    try {
      const res = await fetch(window.DEVXRT_API, { method: 'POST', body: body, redirect: 'follow' });
      return await res.json();
    } catch (e) { lastErr = e; await new Promise(r => setTimeout(r, 800)); }
  }
  return { ok: false, error: 'network', detail: String(lastErr) };
};
window.store = {
  get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem(k, v); } catch (e) {} },
  del(k) { try { localStorage.removeItem(k); } catch (e) {} }
};
