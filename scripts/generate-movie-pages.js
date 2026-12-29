// Generates one static HTML file per movie in /m/ so link-preview crawlers
// (which never run this site's JS) see that movie's own poster/title in
// og:image/og:title instead of the generic site-wide card. Each page just
// redirects a human visitor straight into the real app. Re-run this on a
// schedule (see .github/workflows/generate-movie-pages.yml) since the movie
// list lives in a Sheet that's edited independently of deploys.
const fs = require("fs");
const path = require("path");
const { renderShareImages, SIZE: CARD_SIZE } = require("./share-image");

const API_URL = "https://script.google.com/macros/s/AKfycbz9ngvixIyBdUhi5caTheX74ppJyQtjFB_rvBbIfs4OS3nLJ-sY8vRLUDmSEZYbaEp2/exec";
const SITE_URL = "https://masalameterratings.com/";
const OUT_DIR = path.join(__dirname, "..", "m");
const FALLBACK_IMAGE = SITE_URL + "share-preview.png";

// Kept in sync by hand with slugifyMovie() in index.html — both must
// produce the same slug for the same title/year, or share links 404.
function slugify(title, year) {
  let base = String(title || "")
    .toLowerCase()
    .normalize("NFKD").replace(/[̀-ͯ]/g, "")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
  if (year) base += "-" + String(year).trim();
  return base || "movie";
}

// encodeURIComponent deliberately leaves !'()* unescaped, but most chat
// apps' link auto-detection treats a trailing "!" (or similar) as sentence
// punctuation and silently drops it from the clickable link — so a shared
// "?movie=Hi!" URL can arrive as "?movie=Hi" once pasted into
// iMessage/WhatsApp/SMS/etc. Escape those characters too so they survive
// intact. Kept in sync by hand with the identical helper in index.html and
// movies_script.gs.
function encodeURIComponentStrict(str) {
  return encodeURIComponent(str).replace(/[!'()*]/g, c => "%" + c.charCodeAt(0).toString(16).toUpperCase());
}

// Kept in sync by hand with the MASALA_TIERS boundaries in index.html.
function getTierFromScore(score) {
  const s = Number(score);
  if (s >= 85) return "Vera Level";
  if (s >= 75) return "Semma";
  if (s >= 65) return "Paakkalam";
  if (s >= 50) return "Parava illa";
  if (s > 0) return "Mokkai";
  return null;
}

function escapeHtml(str) {
  return String(str || "").replace(/[&<>"']/g, c => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[c]));
}

function pageHtml(movie, scoreCard) {
  const title = movie.Title;
  const year = movie.Year || "";
  const score = movie.GauthamScore;
  const tier = getTierFromScore(score);
  const poster = movie.PosterURL || FALLBACK_IMAGE;
  // The Masala Meter score card (og/<slug>.jpg) when one was drawn; ?v=
  // changes with the score so chat apps fetch the new picture.
  const shareImage = scoreCard || poster;
  const appUrl = SITE_URL + "index.html?movie=" + encodeURIComponentStrict(title);
  const pageTitle = `${title}${year ? ` (${year})` : ""} — Masala Meter`;
  const description = score
    ? `${title} scores ${score}/100 on the Masala Meter${tier ? ` (${tier})` : ""}. Read the full review, where to stream, and similar picks.`
    : `Read the Masala Meter review for ${title}, find where to stream, and get similar-film picks.`;

  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="robots" content="noindex"/>
<meta http-equiv="refresh" content="0; url=${escapeHtml(appUrl)}"/>
<title>${escapeHtml(pageTitle)}</title>
<link rel="canonical" href="${escapeHtml(appUrl)}"/>
<meta property="og:type" content="website"/>
<meta property="og:url" content="${escapeHtml(appUrl)}"/>
<meta property="og:title" content="${escapeHtml(pageTitle)}"/>
<meta property="og:description" content="${escapeHtml(description)}"/>
<meta property="og:image" content="${escapeHtml(shareImage)}"/>${scoreCard ? `
<meta property="og:image:width" content="${CARD_SIZE.width}"/>
<meta property="og:image:height" content="${CARD_SIZE.height}"/>
<meta property="og:image:type" content="image/jpeg"/>` : ""}
<meta name="twitter:card" content="summary_large_image"/>
<meta name="twitter:title" content="${escapeHtml(pageTitle)}"/>
<meta name="twitter:description" content="${escapeHtml(description)}"/>
<meta name="twitter:image" content="${escapeHtml(shareImage)}"/>
<script>location.replace(${JSON.stringify(appUrl)});</script>
</head>
<body>
<p>Redirecting to <a href="${escapeHtml(appUrl)}">${escapeHtml(pageTitle)}</a>…</p>
</body>
</html>
`;
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

// The Apps Script endpoint occasionally 404s/errors on a cold start;
// retry a few times before giving up so a scheduled run doesn't fail
// on a transient blip.
async function fetchMovies() {
  const attempts = 4;
  let lastErr;
  for (let i = 0; i < attempts; i++) {
    try {
      const res = await fetch(API_URL + "?action=movies");
      if (res.ok) return res.json();
      lastErr = new Error(`Failed to fetch movies: ${res.status}`);
    } catch (err) {
      lastErr = err;
    }
    if (i < attempts - 1) await sleep(2 ** i * 1000);
  }
  throw lastErr;
}

async function main() {
  const data = await fetchMovies();
  const movies = data.filter(m => m.Title && m.GauthamScore !== "" && m.GauthamScore != null);

  // Static snapshot of the exact same raw payload the live action=movies
  // endpoint returns, committed to the repo root so GitHub Pages serves it
  // same-origin alongside index.html. The site's loadMovies() fetches this
  // first and paints instantly from it before the live Apps Script call
  // resolves — that call can take several seconds on a cold start, and
  // until now a first-time visitor (no localStorage cache yet) had no
  // fast path at all and just sat on a blank grid for it. A snapshot up to
  // ~6 hours stale is a fine stand-in for the general catalog; the live
  // fetch still runs regardless and is what actually updates the page.
  fs.writeFileSync(path.join(__dirname, "..", "movies-snapshot.json"), JSON.stringify(data));

  fs.mkdirSync(OUT_DIR, { recursive: true });

  const seen = new Map();
  const films = movies.map(m => {
    const base = slugify(m.Title, m.Year);
    const count = seen.get(base) || 0;
    seen.set(base, count + 1);
    return { slug: count > 0 ? `${base}-${count + 1}` : base, movie: m };
  });

  // Score-card share images (needs Playwright; skipped without it).
  let cards = null;
  try { cards = await renderShareImages(films); }
  catch (err) { console.log("Share images skipped: " + err.message); }

  const files = new Set();
  for (const { slug, movie } of films) {
    const card = cards && cards[slug] ? `${SITE_URL}og/${slug}.jpg?v=${cards[slug]}` : null;
    fs.writeFileSync(path.join(OUT_DIR, `${slug}.html`), pageHtml(movie, card));
    files.add(`${slug}.html`);
  }

  for (const existing of fs.readdirSync(OUT_DIR)) {
    if (existing.endsWith(".html") && !files.has(existing)) {
      fs.unlinkSync(path.join(OUT_DIR, existing));
    }
  }

  console.log(`Generated ${files.size} movie pages in ${OUT_DIR}`);
}

main().catch(err => { console.error(err); process.exit(1); });
