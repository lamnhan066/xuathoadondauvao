// DOM marker shared across isolated worlds; JS globals are per-world.
if (document.documentElement.hasAttribute("data-hoadon-content")) {
  // already injected by another mechanism (manifest or scripting.executeScript)
} else {
  document.documentElement.setAttribute("data-hoadon-content", "1");
  window.__HOADON_CONTENT_INJECTED = true;

  let publishTimer = null;
  let lastSignature = "";
  let cachedAuthRestored = false;
  const seenPageFetchIds = [];

  // Matches a raw JWT (header.payload.signature). The portal uses HS512
  // tokens (header eyJhbGciOiJIUzUxMiJ9) but accept any JWT shape.
  const RAW_JWT_RE = /[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/g;
  const JWT_COOKIE_NAMES = ["jwt", "token", "accesstoken", "access_token", "authorization"];

  function extractJwtFromText(value) {
    if (typeof value !== "string" || !value) return "";
    // Fast path: whole value is a JWT (optionally prefixed with Bearer).
    const bearerMatch = value.match(/Bearer\s+([A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+)/i);
    if (bearerMatch) return bearerMatch[1];
    const trimmed = value.trim();
    if (/^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$/.test(trimmed)) return trimmed;
    // Slow path: JWT embedded inside a JSON blob (e.g. persisted redux state).
    if (trimmed.length > 20 && (trimmed[0] === "{" || trimmed[0] === "[")) {
      RAW_JWT_RE.lastIndex = 0;
      const embedded = RAW_JWT_RE.exec(trimmed);
      if (embedded && looksLikeJwt(embedded[0])) return embedded[0];
    }
    return "";
  }

  function looksLikeJwt(token) {
    const parts = String(token || "").split(".");
    if (parts.length !== 3) return false;
    try {
      const payload = JSON.parse(base64UrlDecode(parts[1]));
      // Accept tokens with or without exp; reject obvious non-JWT dot-strings.
      return payload !== null && typeof payload === "object";
    } catch (e) {
      return false;
    }
  }

  function base64UrlDecode(segment) {
    const base64 = String(segment || "").replace(/-/g, "+").replace(/_/g, "/");
    const padded = base64 + "=".repeat((4 - (base64.length % 4)) % 4);
    // decodeURIComponent(escape()) handles UTF-8 payloads without extra deps.
    return decodeURIComponent(
      Array.prototype.map
        .call(atob(padded), (c) => `%${`00${c.charCodeAt(0).toString(16)}`.slice(-2)}`)
        .join("")
    );
  }

  function getJwtExpiryMs(token) {
    try {
      const payload = JSON.parse(base64UrlDecode(String(token).split(".")[1]));
      const exp = Number(payload?.exp);
      return Number.isFinite(exp) && exp > 0 ? exp * 1000 : 0;
    } catch (e) {
      return 0;
    }
  }

  function isJwtUsable(token) {
    if (!token) return false;
    const expMs = getJwtExpiryMs(token);
    // Tokens without exp are treated as usable; expired ones are not.
    return expMs === 0 || expMs > Date.now() + 30 * 1000;
  }

  // Use a single fetch probe to determine authentication state.
  async function buildPortalFlow() {
    const liveAuth = readLiveAuthorization();
    if (liveAuth) {
      cacheLiveAuth(liveAuth);
    } else {
      // No live credential (typical right after a page reload, before the
      // Next.js app rehydrates its redux store). Try restoring the last
      // known-good session so the portal — and this extension — survive reloads.
      await restoreCachedAuthIfNeeded();
    }

    const authorization = liveAuth || "";
    const snapshotAuth = authorization || (await getCachedAuthorization()) || "";

    const payload = {
      phase: snapshotAuth ? "authenticated-shell" : "unknown",
      hasLoginModal: false,
      hasInvoiceSearch: false,
      hasLoggedInActionButton: false,
      isLoggedInUi: Boolean(snapshotAuth),
      title: (typeof document !== "undefined" && document.title) || "",
      url: window.location.href,
      evidence: [],
      updatedAt: new Date().toISOString()
    };

    if (snapshotAuth) {
      payload.evidence.push({
        type: "auth",
        source: authorization ? "storage-or-cookie" : "extension-cache"
      });
    } else {
      payload.evidence.push({ type: "auth", source: "missing-token" });
    }

    return payload;
  }

  async function publishPortalFlow() {
    try {
      const payload = await buildPortalFlow();
      const signature = JSON.stringify(payload);
      if (signature === lastSignature) return;
      lastSignature = signature;

      try {
        if (chrome && chrome.runtime && chrome.runtime.sendMessage) {
          chrome.runtime.sendMessage({ type: "PORTAL_FLOW", payload }, (response) => {
            if (chrome.runtime.lastError) {
              console.warn("PORTAL_FLOW sendMessage error:", chrome.runtime.lastError);
            }
          });
        }
      } catch (e) {
        console.warn("PORTAL_FLOW sendMessage exception:", e);
      }
    } catch (e) {
      console.warn("publishPortalFlow error:", e);
    }
  }

  function readLiveAuthorization() {
    const storageSnapshot = collectStorageSnapshot();
    return (
      findBearerValue(storageSnapshot) ||
      buildBearerFromValue(storageSnapshot.jwt) ||
      buildBearerFromValue(storageSnapshot.JWT) ||
      buildBearerFromValue(storageSnapshot.token) ||
      buildBearerFromValue(storageSnapshot.accessToken) ||
      buildBearerFromValue(storageSnapshot.access_token) ||
      buildBearerFromValue(findJwtCookieValue()) ||
      ""
    );
  }

  function readPortalRequestContext() {
    const authorization = readLiveAuthorization();
    if (authorization) cacheLiveAuth(authorization);
    const storageSnapshot = collectStorageSnapshot();

    return {
      authorization,
      acceptLanguage: storageSnapshot.language || "vi",
      actionQuery: "Tìm kiếm (hóa đơn mua vào)",
      actionScoQuery: "Tìm kiếm (hóa đơn máy tính tiền mua vào)",
      endPoint: "/tra-cuu/tra-cuu-hoa-don",
      cookieJwt: findJwtCookieValue() || null,
      source: authorization ? "page-storage" : "cookie"
    };
  }

  function collectStorageSnapshot() {
    const snapshot = {};

    try {
      for (let index = 0; index < localStorage.length; index += 1) {
        const key = localStorage.key(index);
        if (key) {
          snapshot[key] = localStorage.getItem(key);
        }
      }
    } catch (error) {
      console.error('collectStorageSnapshot localStorage error:', error);
    }

    try {
      for (let index = 0; index < sessionStorage.length; index += 1) {
        const key = sessionStorage.key(index);
        if (key) {
          snapshot[key] = sessionStorage.getItem(key);
        }
      }
    } catch (error) {
      console.error('collectStorageSnapshot sessionStorage error:', error);
    }

    return snapshot;
  }

  function findBearerValue(snapshot) {
    for (const value of Object.values(snapshot || {})) {
      const jwt = extractJwtFromText(value);
      if (jwt) return `Bearer ${jwt}`;
    }

    return "";
  }

  function buildBearerFromValue(value) {
    if (typeof value !== "string") return "";
    const trimmed = value.trim();
    if (!trimmed) return "";
    if (/^Bearer\s+/i.test(trimmed)) return trimmed;
    if (/^[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+$/.test(trimmed)) {
      return `Bearer ${trimmed}`;
    }
    return "";
  }

  function findJwtCookieValue() {
    const cookies = String((typeof document !== "undefined" && document.cookie) || "").split(";");
    for (const cookie of cookies) {
      const [rawKey, ...rest] = cookie.split("=");
      const key = rawKey.trim();
      if (JWT_COOKIE_NAMES.includes(key.toLowerCase())) {
        const jwt = extractJwtFromText(rest.join("=").trim());
        if (jwt) return jwt;
      }
    }

    return "";
  }

  function cacheLiveAuth(authorization) {
    try {
      const raw = String(authorization || "").replace(/^Bearer\s+/i, "").trim();
      if (!raw || !isJwtUsable(raw)) return;
      if (chrome?.runtime?.sendMessage) {
        chrome.runtime.sendMessage(
          {
            type: "PORTAL_AUTH",
            payload: {
              authorization: `Bearer ${raw}`,
              actionQuery: "Tìm kiếm (hóa đơn mua vào)",
              actionScoQuery: "Tìm kiếm (hóa đơn máy tính tiền mua vào)",
              endPoint: "/tra-cuu/tra-cuu-hoa-don"
            }
          },
          () => {
            if (chrome.runtime.lastError) return;
          }
        );
      }
    } catch (e) {
      console.warn("cacheLiveAuth error:", e);
    }
  }

  async function getCachedAuthorization() {
    try {
      const response = await new Promise((resolve) => {
        try {
          chrome.runtime.sendMessage({ type: "GET_PORTAL_AUTH" }, resolve);
        } catch (e) {
          resolve(null);
        }
      });
      const authorization = response?.data?.authorization || "";
      const raw = authorization.replace(/^Bearer\s+/i, "").trim();
      return raw && isJwtUsable(raw) ? `Bearer ${raw}` : "";
    } catch (e) {
      return "";
    }
  }

  async function restoreCachedAuthIfNeeded() {
    if (cachedAuthRestored) return;
    try {
      if (readLiveAuthorization()) return;
      const authorization = await getCachedAuthorization();
      if (!authorization) return;
      const raw = authorization.replace(/^Bearer\s+/i, "").trim();
      // The portal's own bundle reads its session from the `jwt` cookie on
      // startup (universalCookies.get("jwt")), so writing it back before the
      // app finishes booting keeps the user logged in across page reloads.
      document.cookie = `jwt=${raw}; path=/; SameSite=Lax`;
      cachedAuthRestored = true;
    } catch (e) {
      console.warn("restoreCachedAuthIfNeeded error:", e);
    }
  }

  function schedulePublishPortalFlow() {
    if (publishTimer) {
      clearTimeout(publishTimer);
    }

    publishTimer = setTimeout(() => {
      publishTimer = null;
      publishPortalFlow();
    }, 200);
  }

  function isElementVisible(element) {
    if (!element) return false;
    const style = window.getComputedStyle(element);
    return style.display !== "none" && style.visibility !== "hidden" && style.opacity !== "0";
  }

  function normalizeText(value) {
    return String(value || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .toLowerCase()
      .replace(/đ/g, "d")
      .replace(/\s+/g, " ")
      .trim();
  }

  function startObserving() {
    try {
      const root = (typeof document !== "undefined" && document.documentElement) || null;
      if (!root || typeof MutationObserver === "undefined") return;
      const observer = new MutationObserver(() => {
        schedulePublishPortalFlow();
      });
      observer.observe(root, {
        childList: true,
        subtree: true,
        attributes: true,
        characterData: true
      });
    } catch (e) {
      console.warn("startObserving error:", e);
    }
  }

  if (typeof document !== "undefined" && document.documentElement) {
    startObserving();
  } else if (typeof document !== "undefined") {
    document.addEventListener("DOMContentLoaded", startObserving, { once: true });
  }

  try {
    publishPortalFlow();
  } catch (e) {
    console.warn("publishPortalFlow initial invocation failed:", e);
  }

  // The portal rehydrates its session asynchronously after a reload; re-check
  // a few times so a transient "missing-token" is corrected without user action.
  try {
    [1200, 3000, 6000].forEach((ms) => {
      setTimeout(() => {
        lastSignature = "";
        publishPortalFlow();
      }, ms);
    });
  } catch (e) {
    console.warn("delayed republish setup failed:", e);
  }

  // Listen for page fetch requests from the extension and perform them in page context
  try {
    if (chrome && chrome.runtime && chrome.runtime.onMessage && chrome.runtime.onMessage.addListener) {
      chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
        try {
          if (!message) return false;

          if (message.type === "GET_PORTAL_REQUEST_CONTEXT") {
            sendResponse({ ok: true, data: readPortalRequestContext() });
            return false;
          }

          if (!message || message.type !== "PAGE_FETCH") return false;

          // Double-delivery backstop: same id served twice in one world.
          const incomingId = typeof message.id === "string" ? message.id : "";
          if (incomingId) {
            if (seenPageFetchIds.indexOf(incomingId) !== -1) return false;
            seenPageFetchIds.push(incomingId);
            if (seenPageFetchIds.length > 50) seenPageFetchIds.shift();
          }

          const url = message.url;
          const method = message.method || "GET";
          const requestHeaders = {
            Accept: "application/json, text/plain, */*",
            "Accept-Language": "vi",
            ...(message.headers || {})
          };

          const id = `ext_page_fetch_${Date.now()}_${Math.random().toString(36).slice(2)}`;

          function handleMessage(event) {
            if (event.source !== window || !event.data || event.data.source !== "EXT_PAGE_FETCH" || event.data.id !== id) return;
            window.removeEventListener("message", handleMessage);
            const data = event.data;
            sendResponse({ ok: !data.error && data.status >= 200 && data.status < 400, status: data.status, body: data.body, error: data.error });
          }

          window.addEventListener("message", handleMessage);

          // Perform the page fetch with retries and per-attempt timeout
          const runPageFetch = async () => {
            const maxRetries = message.retries ?? 3;
            const attemptTimeout = message.timeout ?? 1500; // ms per attempt

            try {
              const result = await doFetchAttempt(id, url, method, requestHeaders, maxRetries, attemptTimeout);
              sendResponse({ ok: !result.error && result.status >= 200 && result.status < 400, status: result.status, body: result.body, error: result.error });
            } catch (e) {
              sendResponse({ ok: false, error: e?.message || String(e) });
            }
          };

          runPageFetch();

          return true; // async
        } catch (e) {
          console.warn("onMessage handler error:", e);
          return false;
        }
      });
    }
  } catch (e) {
    console.warn("Failed to register chrome.runtime.onMessage listener:", e);
  }

  async function doFetchAttempt(id, url, method, requestHeaders, maxRetries, attemptTimeout) {
    return new Promise((resolve) => {
      let attempts = 0;
      let attemptTimer = null;
      let overallTimer = null;

      function cleanup() {
        window.removeEventListener("message", onMessage);
        if (attemptTimer) clearTimeout(attemptTimer);
        if (overallTimer) clearTimeout(overallTimer);
      }

      function onMessage(event) {
        if (event.source !== window || !event.data || event.data.source !== "EXT_PAGE_FETCH" || event.data.id !== id) return;
        cleanup();
        const data = event.data;
        if (data.error) {
          resolve({ error: data.error });
        } else {
          resolve({ status: data.status, body: data.body });
        }
      }

      window.addEventListener("message", onMessage);

      function attempt() {
        attempts += 1;
        window.postMessage({ source: "EXT_PAGE_FETCH_REQUEST", id, url, method, headers: requestHeaders }, "*");
        attemptTimer = setTimeout(() => {
          if (attempts < maxRetries) {
            attempt();
          } else {
            cleanup();
            resolve({ error: "timeout" });
          }
        }, attemptTimeout);
      }

      // Overall safety timeout (a bit longer than attempts total)
      overallTimer = setTimeout(() => {
        cleanup();
        resolve({ error: "timeout" });
      }, maxRetries * attemptTimeout + 500);

      attempt();
    });
  }
}
