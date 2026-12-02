// Runs automatically before every `npx cap copy` / `npx cap sync`
// (the "capacitor:copy:before" npm hook in package.json).
//
// Bundles a copy of the website into the app so it still opens with no
// internet (or if the site can't be reached): capacitor.config.json's
// server.errorPath points at www/offline.html. The movie list it shows is
// the newest one the app saved on the phone while online, or failing
// that, the movies-snapshot.json bundled here at build time.
const fs = require("fs");
const path = require("path");

const root = path.resolve(__dirname, "..", "..");   // the GMDB repo
const www = path.resolve(__dirname, "..", "www");

const copies = [
  ["index.html", "offline.html"],
  ["movies-snapshot.json", "movies-snapshot.json"],
  ["icon-192.png", "icon-192.png"],
  ["apple-touch-icon.png", "apple-touch-icon.png"],
  ["manifest.json", "manifest.json"]
];
for (const [from, to] of copies) {
  const src = path.join(root, from);
  if (!fs.existsSync(src)) {
    if (from === "index.html" || from === "movies-snapshot.json") {
      throw new Error("prepare-offline: missing " + src + " — run this from the GMDB repo after `git pull`.");
    }
    continue;
  }
  fs.copyFileSync(src, path.join(www, to));
}
console.log("prepare-offline: bundled offline copy of the site into www/ (" +
  Math.round(fs.statSync(path.join(www, "movies-snapshot.json")).size / 1024) + " KB of movies).");
