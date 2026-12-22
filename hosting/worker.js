// Serves the demo at koalabots.com.au/one-click-report/.
// The files come from one fixed commit, and each is checked against its fingerprint before it is sent.
const BASE = "/one-click-report/";
const SOURCE = "https://cdn.jsdelivr.net/gh/mhash1993oz-hub/one-click-report@073e5792a52b95e6eeb2961f003678bf660ad3dd/web/";

// File name: content type and SHA-256 fingerprint.
const FILES = {
  "app.js": [
    "text/javascript; charset=utf-8",
    "5f83ca40886e235f8c6fb8f200134f15dc0497094edee2cf0b6bab0b1fe7e856"
  ],
  "data/00.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "7f0f93fb60fa08f7ed320aab7fdf3bb1c634e571af283dddec4e89a36f13245e"
  ],
  "data/01.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "12ab0e5f9973fe948859ff24d685d02be2b6aa4453ce6e9e097523852cf8bf14"
  ],
  "data/02.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "be7a66c2eee00def2331cb770618b19d1a420f0cc026b7aeef1c1fb1a1a454ec"
  ],
  "data/03.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "d27a649196481b536b631ff53ca81e4ac420f05814da50942864dbb9ee870a80"
  ],
  "data/04.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "56af89423c5274f9bd2a50586f09cad8d931c39cde664aa37d4559fb8d0ad743"
  ],
  "data/05.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "c77dcf7ae7af562379df924ea51d5b5a5d03cb603afa4dd04b77a56ce786b2e5"
  ],
  "data/06.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "54fe7389e4f54d406a5a07602d46a2815f14ad9d355d489c807ce577705534ae"
  ],
  "data/07.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "8388e1d3b1e1c43056627f437f59c080ecd2df553819e8feae074361ba45d96f"
  ],
  "data/08.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "7fd8d63af81beaac0cec95ed4bc751bd87dc362921b09c9b4fc9d2b46aa9a32a"
  ],
  "data/09.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "518a764f7f88d95afa49f40199e5d275ba0ee9ba9dc050f5f0a3dbe3e62606eb"
  ],
  "data/10.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "0cd753d640e48dfedcebb45f6fe54619bb38c667a3098b85547b893797c6b085"
  ],
  "data/11.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "ae875306c7ccb3f8ab6aa62cc956ce7d96c6d7722dae0f90738d182c2cc9968d"
  ],
  "data/12.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "4d83f0e8d1844f45c0a8f3487818c57ecba5342753ac6c584ef97080d4706d08"
  ],
  "data/13.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "49cbbf676ce279fd3910da45abed9ff0cd0090522a535f0f64af8681a9b49957"
  ],
  "data/14.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "79ad6abcb4999c1b299c8bad499d3adad2ca76b2ecaa65587eca5f9985e66259"
  ],
  "data/15.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "b9a9ae22f821a7703efb9ba677326e6ccabad1fb798a6eb161045a75523457cd"
  ],
  "data/16.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "2631f3cf0488be9d4948aa6530793f868ede0305ba0b1ec3778f9be316f12c97"
  ],
  "data/17.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "dc2c8d8d8304c7f266853bcb82149af940f28078845b40a534b5f6b442638f95"
  ],
  "data/18.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "a1d93c2205888572c61c24cdcb4f49971865a529920436b23949a5f5fcd48c43"
  ],
  "data/19.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "fea776049132be4a7cde4dae7da59273a27886ae99a071faaa021b28f6b758fa"
  ],
  "data/20.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "153f390a44273d627fb44e035ddb3dbdca074e37da69acc682f66a3523ba7582"
  ],
  "data/21.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "f33c3d9c8ce11e9d20eb93ea4212bca253725347f0851fa8998aa867814552bc"
  ],
  "data/22.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "782ac6dc7ddf90d7113a36ca01d60411f51d0781743e9a2c51a527e56b9a1244"
  ],
  "data/23.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "90264058de0fdc627f21fe301f66156a53f21cf7143db66bc0570cd140d05bc3"
  ],
  "data/24.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "b183bfb06ef5db75f9bf870861640e8804111a8bc585e232423ece33db0737ca"
  ],
  "data/25.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "f4144ba37d82bae6b6f0e1f61497c240d043f5e32079d7da7be8af79362476b4"
  ],
  "data/26.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "2dc596a554cca73fdc3637e820f25748c0a4482b855c26209dedf81a7c2ed362"
  ],
  "data/27.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "28e2e4d24a49fa99acef5d80626b60841381ca4517155bed2710602dc84845ba"
  ],
  "data/28.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "2568fecac48ae8ab882b9c22e660c9ab36620026513316c3623ac88400abed2d"
  ],
  "data/29.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "d04eadc297cf008b660e12214da6bd756f67e641c2f007be17e585b2bbe8e53a"
  ],
  "data/30.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "6fadb22d79ebef4d44359d6edf90d9f5e2d7d2153f8a8f4fed5964157d802829"
  ],
  "data/31.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "e1398089e7a595901dd5d83581f542060449c3854a5ef5cf008a0c87392d5b6f"
  ],
  "favicon.svg": [
    "image/svg+xml",
    "893cb2fbeaac36acf45df690b32f13d06dcc55965ce6c862926f00fe7f1bf5fb"
  ],
  "fonts/ibm-plex-sans-latin-400-normal.woff2": [
    "font/woff2",
    "3b646991d30055a93a4ecc499713d4347953a74a947ecab435ab72070cbdab0e"
  ],
  "fonts/ibm-plex-sans-latin-500-normal.woff2": [
    "font/woff2",
    "0717336fb31fcdcde4b8deb3675bb4a0f7f6d484864afcd6751ac29975962203"
  ],
  "fonts/ibm-plex-sans-latin-600-normal.woff2": [
    "font/woff2",
    "8960851d691c054ed38e259bdcf1a6190d157b4203ed5bb32c632a863fb8ec2f"
  ],
  "index.html": [
    "text/html; charset=utf-8",
    "6acc96ccb3eadfef630c46dec2ea6d9ad353a02f4a96f7dd878c21bfcdfdf5ca"
  ],
  "lib/sql-wasm-inline.js": [
    "text/javascript; charset=utf-8",
    "b2e4d04078fbf750e1d8d4b5b1a6e8e704aa770b88ff2a9a424838ba4ae95259"
  ],
  "lib/xlsx.core.min.js": [
    "text/javascript; charset=utf-8",
    "82d32e9e10fc77e90e5eb78e333515135e52fd087c592c48f5a1d2aea4453ed9"
  ],
  "licences/IBM-Plex-Sans.txt": [
    "text/plain; charset=utf-8",
    "d0283623ef57e722fd0eb688a8041589670c608ab780cd3612d06ba6f153d3fd"
  ],
  "licences/SheetJS.txt": [
    "text/plain; charset=utf-8",
    "4d2a38ac35cda06a555c84074a819d413339cd3691b822cae50f8f322fe01f64"
  ],
  "licences/sql.js.txt": [
    "text/plain; charset=utf-8",
    "60a3f6e4d7b29b4321359e683b36cf198d24f58e24582070f56e6fa89d5ee2be"
  ],
  "logo.svg": [
    "image/svg+xml",
    "45a44272a298bd4e005d62900be465adf91835fd29d31f465e0dfd5a1e84933b"
  ],
  "sample-report.xlsx": [
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "f363fbe2a6152a5a99d87af64bfa7307cee7a2c50e779387665f15ead487e4aa"
  ],
  "steps.js": [
    "text/javascript; charset=utf-8",
    "3373753074813cb7c8d81e986a6dc3cdcfe73d02a42b556df5779a19bd839af2"
  ],
  "style.css": [
    "text/css; charset=utf-8",
    "a1a109f97b1329deb856d8363d39834d2bfab4b53bc67b298e2a038ee0f428e9"
  ]
};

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
