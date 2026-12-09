/* SoSciartal Giveaway: sign-in and server calls shared by both pages */
(function () {
  const C = window.GIVEAWAY_CONFIG || {};
  const SCOPES = ["openid", "profile", "email"];
  let pca = null, account = null;

  async function init() {
    if (window.__GA_TEST_TOKEN__) return { name: "Test" };
    if (!C.clientId || C.clientId.indexOf("PASTE") === 0) throw new Error("The giveaway has not been set up yet: config.js still has placeholder values.");
    pca = new msal.PublicClientApplication({
      auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: location.origin + location.pathname, navigateToLoginRequestUrl: true },
      cache: { cacheLocation: "localStorage" },
    });
    await pca.initialize();
    const r = await pca.handleRedirectPromise();
    account = (r && r.account) || pca.getAllAccounts()[0] || null;
    if (account) pca.setActiveAccount(account);
    return account;
  }

  function clearStuck() {
    [sessionStorage, localStorage].forEach(st => { try { Object.keys(st).filter(k => k.indexOf("msal.") === 0 && /interaction|request\.params|request\.state|request\.origin|nonce|urlHash/i.test(k)).forEach(k => st.removeItem(k)); } catch (e) {} });
  }
  async function signIn() {
    const go = () => pca.loginRedirect({ scopes: SCOPES, redirectStartPage: location.href, prompt: "select_account" });
    try { await go(); }
    catch (e) {
      if (String(e && (e.errorCode || e.message)).indexOf("interaction_in_progress") >= 0) { clearStuck(); try { await go(); return; } catch (e2) { e = e2; } }
      const box = document.getElementById("gateMsg"); const msg = "Sign-in could not start: " + (e && (e.errorMessage || e.message) || e);
      if (box) box.textContent = msg; else alert(msg);
      console.error(e);
    }
  }
  function signOut() { return pca.logoutRedirect({ account, postLogoutRedirectUri: location.origin + location.pathname }); }

  async function token() {
    if (window.__GA_TEST_TOKEN__) return window.__GA_TEST_TOKEN__;
    try {
      const r = await pca.acquireTokenSilent({ scopes: SCOPES, account });
      return r.idToken;
    } catch (e) {
      await pca.loginRedirect({ scopes: SCOPES, redirectStartPage: location.href });
      throw new Error("Signing you in again…");
    }
  }

  async function api(path, opts) {
    opts = opts || {};
    const headers = { Authorization: "Bearer " + await token() };
    if (opts.body && typeof opts.body !== "string") { headers["Content-Type"] = "application/json"; opts.body = JSON.stringify(opts.body); }
    const res = await fetch(C.apiBase.replace(/\/$/, "") + path, { method: opts.method || "GET", headers, body: opts.body });
    if (opts.raw) { if (!res.ok) throw new Error("Request failed (" + res.status + ")"); return res; }
    const data = await res.json().catch(() => ({}));
    if (!res.ok) { const e = new Error(data.error || "Request failed (" + res.status + ")"); e.status = res.status; throw e; }
    return data;
  }

  // Shared bits for both pages
  const pad = (x, n) => String(x).padStart(n || 2, "0");
  function stamp(ms) { const d = new Date(ms); return pad(d.getHours()) + ":" + pad(d.getMinutes()) + ":" + pad(d.getSeconds()) + "." + pad(Math.floor(d.getMilliseconds() / 10)); }
  function hm(ms) { const d = new Date(ms); return pad(d.getHours()) + ":" + pad(d.getMinutes()); }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
  function ini(n) { return String(n || "?").split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0].toUpperCase()).join(""); }
  const wait = ms => new Promise(r => setTimeout(r, ms));

  // Confetti in brand colours
  let parts = [], raf = 0, cv, cx;
  function confetti() {
    if (matchMedia("(prefers-reduced-motion: reduce)").matches) return;
    cv = cv || document.getElementById("fx"); if (!cv) return; cx = cx || cv.getContext("2d");
    cv.width = innerWidth; cv.height = innerHeight;
    const cols = ["#17CDDB", "#00D8BC", "#022D33", "#E0FFF0", "#0AEBFF"], r = (a, b) => a + Math.random() * (b - a);
    for (let i = 0; i < 180; i++) parts.push({ x: cv.width * r(.3, .7), y: cv.height * .35, vx: r(-9, 9), vy: r(-16, -4), w: r(6, 12), h: r(10, 18), a: r(0, 6), va: r(-.3, .3), c: cols[i % 5], life: 0 });
    if (!raf) raf = requestAnimationFrame(tick);
  }
  function tick() {
    cx.clearRect(0, 0, cv.width, cv.height);
    parts.forEach(p => { p.vy += .45; p.vx *= .99; p.x += p.vx; p.y += p.vy; p.a += p.va; p.life++; cx.save(); cx.translate(p.x, p.y); cx.rotate(p.a); cx.fillStyle = p.c; cx.fillRect(-p.w / 2, -p.h / 2, p.w, p.h * Math.abs(Math.cos(p.life / 6))); cx.restore(); });
    parts = parts.filter(p => p.y < cv.height + 40 && p.life < 260);
    raf = parts.length ? requestAnimationFrame(tick) : 0;
    if (!raf) cx.clearRect(0, 0, cv.width, cv.height);
  }

  const CROWN = '<svg class="crown" viewBox="0 0 84 84" aria-hidden="true"><path d="M12 62 L8 26 L28 42 L42 16 L56 42 L76 26 L72 62 Z" fill="#17CDDB"/><path d="M42 16 L56 42 L76 26 L72 62 L42 62 Z" fill="#00D8BC"/><rect x="12" y="62" width="60" height="9" rx="2" fill="#E0FFF0"/><circle cx="42" cy="16" r="4" fill="#fff"/></svg>';

  window.GA = { init, signIn, signOut, api, stamp, hm, esc, ini, wait, confetti, CROWN, account: () => account };
})();
