// Serves the demo at koalabots.com.au/one-click-report/.
// The files come from one fixed commit, and each is checked against its fingerprint before it is sent.
const BASE = "/one-click-report/";
const SOURCE = "https://cdn.jsdelivr.net/gh/mhash1993oz-hub/one-click-report@COMMIT/web/";

// File name: content type and SHA-256 fingerprint.
const FILES = { /* FILES */ };

const HEADERS = {
  // 'wasm-unsafe-eval' lets SQLite run in the browser. 'unsafe-inline' is for styles only: bar widths are set on the page.
  "Content-Security-Policy":
    "default-src 'none'; script-src 'self' 'wasm-unsafe-eval'; style-src 'self' 'unsafe-inline'; font-src 'self'; img-src 'self' data:; connect-src 'self'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'",
  "X-Frame-Options": "DENY",
  "X-Content-Type-Options": "nosniff",
  "Referrer-Policy": "strict-origin-when-cross-origin",
  "Permissions-Policy": "camera=(), microphone=(), geolocation=()",
};

const plain = (text, status) =>
  new Response(text, { status, headers: { ...HEADERS, "Content-Type": "text/plain; charset=utf-8", "Cache-Control": "no-store" } });

async function fingerprint(bytes) {
  const hash = new Uint8Array(await crypto.subtle.digest("SHA-256", bytes));
  return [...hash].map((byte) => byte.toString(16).padStart(2, "0")).join("");
}

export default {
  async fetch(request) {
    const url = new URL(request.url);
    if (request.method !== "GET" && request.method !== "HEAD") return plain("Method not allowed", 405);
    if (url.pathname === BASE.slice(0, -1)) return Response.redirect(url.origin + BASE, 301);

    const name = url.pathname.startsWith(BASE) ? url.pathname.slice(BASE.length) || "index.html" : "";
    if (!Object.hasOwn(FILES, name)) return plain("Page not found", 404);

    const [type, expected] = FILES[name];
    const source = await fetch(SOURCE + name, { cf: { cacheEverything: true } });
    const bytes = await source.arrayBuffer();
    if (!source.ok || (await fingerprint(bytes)) !== expected) {
      return plain("The demo is not available right now. Please try again soon.", 502);
    }
    // Browsers keep files for five minutes, so an update shows soon after it goes live.
    return new Response(request.method === "HEAD" ? null : bytes, {
      headers: { ...HEADERS, "Content-Type": type, "Cache-Control": "public, max-age=300" },
    });
  },
};
