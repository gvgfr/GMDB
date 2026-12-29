// Draws the Masala Meter score card (1200x630) that chat apps show when a
// film link is shared: poster on the left, the film page's score meter on
// the right. Called from generate-movie-pages.js; needs Playwright +
// Chromium (installed in the GitHub workflow). Without them it does
// nothing and the share pages keep using the plain poster.
//
// Only films whose card would look different are redrawn (score, title,
// details, poster or this template changed), tracked in og/manifest.json,
// so a normal 6-hourly run renders a handful of images, not ~1,000.
const fs = require("fs");
const path = require("path");
const crypto = require("crypto");

const OG_DIR = path.join(__dirname, "..", "og");
const MANIFEST = path.join(OG_DIR, "manifest.json");
// Bump to redraw every card after a design change.
const TEMPLATE_VERSION = "1";

// Kept in sync by hand with MASALA_TIERS in index.html.
const TIERS = [
  { name: "Mokkai", min: 0, color: "#FF5C7A", flames: "🔥" },
  { name: "Parava illa", min: 50, color: "#FFB020", flames: "🔥🔥" },
  { name: "Paakkalam", min: 65, color: "#7C5CFC", flames: "🔥🔥🔥" },
  { name: "Semma", min: 75, color: "#5BA8FF", flames: "🔥🔥🔥🔥" },
  { name: "Vera Level", min: 85, color: "#10D96A", flames: "🔥🔥🔥🔥🔥" }
];
const BOUNDS = [0, 50, 65, 75, 85, 100];

function esc(str) {
  return String(str == null ? "" : str).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function cardInfo(m) {
  const score = Math.round(Number(m.GauthamScore));
  if (!(score > 0)) return null;
  const tier = TIERS.filter(t => score >= t.min).pop();
  const year = String(m.Year || "").trim();
  const meta = [String(m.Language || "").trim(), year, String(m.Director || "").split(",")[0].trim()].filter(Boolean).join(" · ");
  return { score, tier, title: String(m.Title || "").trim(), meta, poster: String(m.PosterURL || "").trim() };
}

function cardHash(info) {
  return crypto.createHash("sha1")
    .update([TEMPLATE_VERSION, info.score, info.title, info.meta, info.poster].join("|"))
    .digest("hex").slice(0, 10);
}

function cardHtml(info) {
  const { score, tier, title, meta, poster } = info;
  const bars = TIERS.map((t, i) =>
    `<i class="${t === tier ? "on" : ""}" style="background:${t.color};flex:${BOUNDS[i + 1] - BOUNDS[i]}"></i>`).join("");
  const pos = Math.max(1.5, Math.min(98.5, score));
  const titleClass = title.length > 30 ? "ttl xlong" : title.length > 14 ? "ttl long" : "ttl";
  const posterHtml = poster
    ? `<div class="p" style="background-image:url('${esc(poster)}')"></div><img id="pimg" src="${esc(poster)}" style="display:none" alt=""/>`
    : `<div class="p ph"><span>${esc(title)}</span></div>`;
  return `<!DOCTYPE html><html><head><meta charset="utf-8">
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@900&family=Inter:wght@400;700&family=Bricolage+Grotesque:opsz,wght@12..96,800&display=block" rel="stylesheet"/>
<style>
*{box-sizing:border-box;margin:0;padding:0}
html,body{width:1200px;height:630px;background:#0e0e0e;font-family:Inter,sans-serif;overflow:hidden}
.card{width:1200px;height:630px;display:flex}
.p{width:420px;height:630px;background-size:cover;background-position:center 20%;flex:none;position:relative}
.p:after{content:"";position:absolute;right:0;top:0;bottom:0;width:60px;background:linear-gradient(90deg,transparent,#0e0e0e)}
.ph{background:linear-gradient(160deg,#3a2a1a,#120c07);display:flex;align-items:center;justify-content:center;text-align:center;padding:40px}
.ph span{font-family:'Playfair Display',serif;font-weight:900;color:#ffffffb0;font-size:46px;line-height:1.1}
.c{flex:1;padding:58px 64px 50px 56px;display:flex;flex-direction:column;min-width:0}
.lbl{font-size:22px;letter-spacing:5px;color:#E52020;font-weight:700}
.top{display:flex;align-items:flex-end;gap:14px;margin-top:14px}
.num{font-family:'Playfair Display',serif;font-weight:900;font-size:170px;line-height:.82;color:${tier.color}}
.out{font-size:40px;color:#888;margin-bottom:12px}
.tier{font-family:'Bricolage Grotesque',sans-serif;font-weight:800;font-size:46px;margin-top:38px;line-height:1.1;white-space:nowrap;color:${tier.color}}
.tier .f{font-size:34px}
.bar{display:flex;gap:6px;margin-top:30px;position:relative}
.bar i{height:20px;border-radius:6px;opacity:.3}.bar i.on{opacity:1}
.ptr{position:absolute;top:-12px;width:10px;height:44px;background:#fff;border-radius:5px;transform:translateX(-50%);box-shadow:0 0 0 4px #0e0e0e}
.foot{margin-top:auto;display:flex;align-items:flex-end;justify-content:space-between;gap:20px}
.foot>div:first-child{min-width:0}
.ttl{font-family:'Playfair Display',serif;font-weight:900;font-size:52px;color:#fff;line-height:1.05;max-width:500px;overflow:hidden;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}
.ttl.long{font-size:40px}.ttl.xlong{font-size:32px}
.meta{font-size:22px;color:#9a9a9a;margin-top:6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:500px}
.site{font-size:20px;color:#777;white-space:nowrap}.site b{color:#E52020}
</style></head><body><div class="card">${posterHtml}<div class="c">
<div class="lbl">MASALA METER</div>
<div class="top"><span class="num">${score}</span><span class="out">/100</span></div>
<div class="tier"><span class="f">${tier.flames}</span> ${esc(tier.name)}</div>
<div class="bar">${bars}<span class="ptr" style="left:${pos}%"></span></div>
<div class="foot"><div><div class="${titleClass}">${esc(title)}</div><div class="meta">${esc(meta)}</div></div><div class="site"><b>●</b> masalameterratings.com</div></div>
</div></div></body></html>`;
}

// films: [{ slug, movie }]. Returns { slug: hash } for every film that has
// a card on disk, or null if Playwright isn't available.
async function renderShareImages(films) {
  let chromium;
  try { ({ chromium } = require("playwright")); }
  catch (e) { console.log("Playwright not installed: share pages keep the plain poster."); return null; }

  fs.mkdirSync(OG_DIR, { recursive: true });
  let manifest = {};
  try { manifest = JSON.parse(fs.readFileSync(MANIFEST, "utf8")); } catch (e) { manifest = {}; }

  const wanted = {};
  const todo = [];
  for (const { slug, movie } of films) {
    const info = cardInfo(movie);
    if (!info) continue;
    const hash = cardHash(info);
    wanted[slug] = hash;
    if (manifest[slug] !== hash || !fs.existsSync(path.join(OG_DIR, slug + ".jpg"))) todo.push({ slug, info, hash });
  }

  const done = {};
  if (todo.length) {
    const browser = await chromium.launch();
    const page = await browser.newPage({ viewport: { width: 1200, height: 630 }, deviceScaleFactor: 1 });
    for (const { slug, info, hash } of todo) {
      try {
        await page.setContent(cardHtml(info), { waitUntil: "networkidle", timeout: 30000 });
        await page.evaluate(() => document.fonts.ready);
        // A poster that won't load gets the title placeholder instead of a black box.
        const posterOk = await page.evaluate(() => { const i = document.getElementById("pimg"); return !i || (i.complete && i.naturalWidth > 0); });
        if (!posterOk) {
          await page.setContent(cardHtml({ ...info, poster: "" }), { waitUntil: "networkidle", timeout: 30000 });
          await page.evaluate(() => document.fonts.ready);
        }
        await page.screenshot({ path: path.join(OG_DIR, slug + ".jpg"), type: "jpeg", quality: 82, clip: { x: 0, y: 0, width: 1200, height: 630 } });
        done[slug] = hash;
      } catch (err) {
        console.log(`Share image failed for ${slug}: ${err.message}`);
      }
    }
    await browser.close();
  }

  // Keep cards still wanted (old or new), drop the rest.
  const next = {};
  for (const slug of Object.keys(wanted)) {
    if (done[slug]) next[slug] = done[slug];
    else if (manifest[slug] === wanted[slug] && fs.existsSync(path.join(OG_DIR, slug + ".jpg"))) next[slug] = manifest[slug];
  }
  for (const f of fs.readdirSync(OG_DIR)) {
    if (f.endsWith(".jpg") && !next[f.slice(0, -4)]) fs.unlinkSync(path.join(OG_DIR, f));
  }
  fs.writeFileSync(MANIFEST, JSON.stringify(next, null, 0));
  console.log(`Share images: ${Object.keys(done).length} drawn, ${Object.keys(next).length} in total.`);
  return next;
}

module.exports = { renderShareImages, cardHtml, cardInfo };
