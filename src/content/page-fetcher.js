// DOM marker shared across isolated worlds; JS globals are per-world.
if (document.documentElement.hasAttribute("data-ext-page-fetch")) {
} else {
  document.documentElement.setAttribute("data-ext-page-fetch", "1");
  window.__EXT_PAGE_FETCH_INJECTED = true;

  window.addEventListener(
    "message",
    async function (event) {
      if (
        event.source !== window ||
        !event.data ||
        event.data.source !== "EXT_PAGE_FETCH_REQUEST"
      ) {
        return;
      }

      const { id, url, method = "GET", headers = {} } = event.data;
      try {
        const res = await fetch(url, {
          method,
          credentials: "include",
          mode: "cors",
          cache: "no-store",
          redirect: "follow",
          referrer: "https://hoadondientu.gdt.gov.vn/tra-cuu/tra-cuu-hoa-don",
          referrerPolicy: "strict-origin-when-cross-origin",
          headers: {
            Accept: "application/json, text/plain, */*",
            "Accept-Language": "vi",
            ...headers
          }
        });
        const text = await res.text();
        window.postMessage(
          { source: "EXT_PAGE_FETCH", id, status: res.status, body: text },
          "*"
        );
      } catch (e) {
        window.postMessage(
          {
            source: "EXT_PAGE_FETCH",
            id,
            error: e && e.message ? e.message : String(e)
          },
          "*"
        );
      }
    },
    false
  );
}
