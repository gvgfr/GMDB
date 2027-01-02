/**
 * @OnlyCurrentDoc
 * Limits this script's Google permission to THIS spreadsheet only (not every
 * spreadsheet in the account). It never opens another file, so nothing
 * changes in how it works; Google asks once to re-approve the narrower access.
 */
// =============================================
// CONFIGURATION — fill in your keys here
// =============================================
const TMDB_API_KEY =
const GEMINI_API_KEY =
const OMDB_API_KEY =
const SPOTIFY_CLIENT_ID =
const SPOTIFY_CLIENT_SECRET =

// =============================================
// GEMINI MODELS — the only place model names live.
// "-latest" names always point to Google's newest model of that kind:
// Google swaps them itself (with an email 2 weeks before), so a retired
// model can never break the script or quietly change its price again
// (gemini-2.5-flash was retired Dec 1, 2026 and silently re-routed).
// To pin a specific model instead, put its name here (e.g. "gemini-3.6-flash").
// =============================================
const GEMINI_MODEL = "gemini-flash-latest";           // quality jobs: scoring films and songs
const GEMINI_LITE_MODEL = "gemini-flash-lite-latest"; // routine jobs: Ask, streaming/theater/OTT checks, lookups
function geminiUrl_(model) {
  return "https://generativelanguage.googleapis.com/v1beta/models/" + model + ":generateContent?key=" + GEMINI_API_KEY;
}




// Similar-movies cache columns (used by the "Discover More" endpoint below)
const SIMILAR_CACHE_COL = 36;
const SIMILAR_CACHE_DATE_COL = 37;

// A short film isn't a quality problem, it's the wrong TYPE of content for
// a feature-film site — TMDB catalogs shorts under the same "movie" type
// as real features with no separate category, and the auto-add bots' TMDB
// Discover queries make no runtime distinction, so a short (often only
// watchable for free on YouTube, which is common for shorts specifically)
// can slip in looking just like a real release. 40 minutes is the
// standard short-vs-feature line (same threshold the Academy Awards use).
// Used only against a CONFIRMED runtime below this — 0/missing means TMDB
// doesn't have the figure yet (common for brand-new Indian releases and
// pre-release "Coming Soon" entries), which isn't evidence of anything.
const SHORT_FILM_MAX_MINUTES = 40;

// Gemini's streaming-platform prompts (streamingLive/streamingLiveUK in
// fillMovieData, and checkStreamingViaGemini_'s own dedicated check) are all
// told to return "N/A" when a film isn't actually confirmed streaming — but
// an LLM answering a live-search question doesn't always follow that
// instruction literally. When it finds real news that a film is still
// theatrical-only, it can report that status itself (e.g. "In Theaters",
// "Theatrical Release", "Still in Cinemas") instead of the requested "N/A".
// Every caller that accepts a Gemini "platform name" answer must reject
// these the same way it already rejects a confirmed India-only platform —
// otherwise a non-answer like "In Theaters" gets written into the Streaming
// column as if it were a real provider, which then reads as truthy to every
// later "is this movie streaming" check (including the StreamingSince
// stamp), permanently misreporting a still-theatrical film as streaming.
const NON_PLATFORM_STREAMING_ANSWER = /\b(in |still )?(theaters?|theatres?|theatrical(ly)?|cinemas?)\b|not( yet)? (confirmed|available)|unconfirmed|coming soon|pending( release)?|\btbd\b|\bunknown\b/i;

// Find a movie's row by title (case-insensitive), narrowing by year if given.
// Returns the row number, or null if not found. Used to cache/read
// "Discover More" results per movie instead of re-asking Gemini every view.
function findMovieRow_(sheet, title, year) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return null;
  const titles = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const years = year ? sheet.getRange(2, 2, lastRow - 1, 1).getValues() : null;
  const wanted = String(title).trim().toLowerCase();
  for (let i = 0; i < titles.length; i++) {
    if (String(titles[i][0]).trim().toLowerCase() === wanted) {
      if (year && years && String(years[i][0]).trim() !== String(year).trim()) continue;
      return i + 2;
    }
  }
  return null;
}

// =============================================
// MAIN FUNCTION — triggered on cell edit
// =============================================
function fillMovieData(e) {
  if (!e) {
    Logger.log("Manual run detected");
    return;
  }

  // The installable "On edit" trigger fires for an edit on ANY sheet in the
  // workbook, not just this one — without this guard, typing into the Songs
  // tab would run this function against the Movies sheet using the Songs
  // sheet's edited row/column, silently reading/overwriting the wrong row.
  if (e.range.getSheet().getName() !== "Movies") return;

  // --- Bulk re-entrancy guard ---
  // During bulk jobs (bulk import / auto-add), the bulk function calls this directly.
  // The installable onEdit trigger ALSO fires on the same setValue edit, causing a race
  // that overwrites rows. A real trigger event carries fields like authMode/triggerUid;
  // our direct calls pass a hand-built {range:...} without them. If a bulk job is running
  // and THIS invocation came from the trigger, stand down — let the direct call handle it.
  // Stored as the job's start time: a run killed at the 6-min limit never
  // reaches its finally, and the old plain "true" then stayed set forever,
  // silently turning off auto-fill for titles typed into the sheet. A flag
  // older than 10 min (or a leftover "true") is treated as stale.
  const bulkFlag = Number(PropertiesService.getScriptProperties().getProperty("BULK_RUNNING"));
  const bulkRunning = bulkFlag > 0 && Date.now() - bulkFlag < 10 * 60 * 1000;
  const isTriggerEvent = !!(e && (e.authMode || e.triggerUid));
  if (bulkRunning && isTriggerEvent) {
    Logger.log("Bulk in progress — ignoring trigger fire to avoid double-processing.");
    return;
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");

  // --- Multi-row paste handling ---
  // Pasting several titles at once (e.g. 10 rows into column A) fires ONE
  // edit event whose range spans ALL pasted rows, not one event per row.
  // Without this, only the very first pasted row would ever get processed.
  // Loop through each row in the pasted range instead, one at a time.
  if (e.range.getNumRows() > 1 && e.range.getColumn() === 1 && !e.forceRescore) {
    const startRow = e.range.getRow();
    const numRows = e.range.getNumRows();
    SpreadsheetApp.getActive().toast(
      "Pasted " + numRows + " rows detected — filling each one (this will take a while, ~30-40s per movie).",
      "GMDB", 8
    );
    for (let r = startRow; r < startRow + numRows; r++) {
      if (r === 1) continue; // skip header
      const rowTitle = sheet.getRange(r, 1).getValue();
      if (rowTitle) {
        try {
          fillMovieData({ range: sheet.getRange(r, 1) });
        } catch (err) {
          Logger.log("Multi-paste fill failed for row " + r + ": " + err);
        }
        Utilities.sleep(1000);
      }
    }
    return;
  }

  const lastRow = e.range.getRow();

  SpreadsheetApp.getActive().toast("Fetching data for row " + lastRow);

  if (e.range.getColumn() !== 1) return;
  if (e.range.getRow() === 1) return;

  // Force to a string immediately — Google Sheets auto-converts a cell
  // containing only digits (e.g. a movie literally titled "29") into a
  // Number, which has no .trim() and crashes later code that assumes text.
  const title = String(sheet.getRange(lastRow, 1).getValue()).trim();
  if (!title) return;

  // --- Re-trigger / manual-edit guard ---
  // Programmatic writes normally should not fire onEdit, but this guard also
  // protects against installable-trigger edge cases. If a real user edits an
  // already-processed title cell, clear the old metadata and refill the row
  // instead of silently skipping or reusing the old TMDB ID.
  const existingDirector = sheet.getRange(lastRow, 3).getValue();
  const forceRescore = !!(e && e.forceRescore);
  const isUserTitleEdit = isTriggerEvent &&
    e.range.getColumn() === 1 &&
    e.range.getRow() !== 1 &&
    Object.prototype.hasOwnProperty.call(e, "value");

  if (existingDirector && !forceRescore) {
    if (isUserTitleEdit) {
      Logger.log("User changed processed row " + lastRow + "; clearing old metadata and refilling.");
      // Keep the newly typed title in column A, wipe stale metadata/old TMDB ID.
      sheet.getRange(lastRow, 2, 1, 34).clearContent();
    } else {
      Logger.log("Row " + lastRow + " already processed, skipping.");
      return;
    }
  }

  // --- Not released yet: don't score it ---
  // A "Releasing soon" row (added ahead of release by autoAddUpcomingReleases)
  // has its release date in column 31. Scoring it before then gives a score
  // with no reviews behind it, so leave it alone; autoScoreReleasedFilms
  // reviews it on the day it comes out. (A title typed into a fresh row has
  // no date yet, and a user retyping a title cleared it just above.)
  if (!isUserTitleEdit) {
    const relCell = sheet.getRange(lastRow, 31).getValue();
    const relDay = relCell instanceof Date ? Utilities.formatDate(relCell, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(relCell || "").slice(0, 10);
    const todayDay = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    if (/^\d{4}-\d{2}-\d{2}$/.test(relDay) && relDay > todayDay) {
      Logger.log("Row " + lastRow + " ('" + title + "') releases " + relDay + " — not scoring it before release.");
      SpreadsheetApp.getActive().toast("'" + title + "' releases " + relDay + " — it will be reviewed automatically once it's out.", "GMDB", 8);
      return;
    }
  }

  // --- Language keyword detection ---
  // If user types "Gilli Tamil", script searches "Gilli" and forces Tamil results
  const languageKeywords = {
    "tamil": "ta", "hindi": "hi", "telugu": "te",
    "malayalam": "ml", "kannada": "kn", "bengali": "bn", "marathi": "mr"
  };

  let cleanTitle = title.trim();
  let forcedLanguage = null;
  let forcedYear = null;

  // Detect a trailing 4-digit year (e.g. "Dilwale 2015") to pick the exact version
  const yearMatch = cleanTitle.match(/\s+(19|20)\d{2}$/);
  if (yearMatch) {
    forcedYear = yearMatch[0].trim();
    cleanTitle = cleanTitle.replace(/\s+(19|20)\d{2}$/, "").trim();
  }

  for (const [word, code] of Object.entries(languageKeywords)) {
    const regex = new RegExp("\\s+" + word + "$", "i");
    if (regex.test(cleanTitle)) {
      cleanTitle = cleanTitle.replace(regex, "").trim();
      forcedLanguage = code;
      break;
    }
  }

  // RE-SCORE SAFETY: after the first fill, column 1 holds the clean official
  // title WITHOUT the "Hindi"/"2012" hints. On a re-score we'd otherwise search
  // a bare title and grab the WRONG same-named film. Only use stored year/language
  // during forceRescore; for a normal user edit, old metadata belongs to the old movie.
  if (forceRescore && !forcedYear) {
    const storedYear = String(sheet.getRange(lastRow, 2).getValue()).trim();
    if (/^(19|20)\d{2}$/.test(storedYear)) forcedYear = storedYear;
  }
  if (forceRescore && !forcedLanguage) {
    const storedLangName = String(sheet.getRange(lastRow, 30).getValue()).trim().toLowerCase();
    const nameToCode = { tamil:"ta", hindi:"hi", telugu:"te", malayalam:"ml", kannada:"kn", bengali:"bn", marathi:"mr" };
    if (nameToCode[storedLangName]) forcedLanguage = nameToCode[storedLangName];
  }

  // --- EXACT-ID FAST PATH for RE-SCORE ONLY ---
  // Stored TMDB ID is perfect for re-scoring the same row, but dangerous for
  // normal user edits because it would keep fetching the old movie. Therefore
  // only trust column 35 when forceRescore is true.
  const TMDB_ID_COL = 35;
  let movie = null;
  const storedId = String(sheet.getRange(lastRow, TMDB_ID_COL).getValue()).trim();
  if (forceRescore && /^\d+$/.test(storedId)) {
    try {
      const byIdUrl = "https://api.themoviedb.org/3/movie/" + storedId +
        "?api_key=" + TMDB_API_KEY;
      const byId = JSON.parse(UrlFetchApp.fetch(byIdUrl).getContentText());
      if (byId && byId.id) {
        movie = byId; // exact film — has title, original_language, release_date, etc.
        Logger.log("Re-score using stored TMDB id " + storedId + " -> " + byId.title);
      }
    } catch (idErr) {
      Logger.log("Stored TMDB id fetch failed (" + storedId + "): " + idErr + " — falling back to search.");
    }
  }

  // --- TMDB Search (uses cleanTitle, e.g. "Gilli" not "Gilli Tamil") ---
  // Only runs if we didn't already resolve the film by stored ID.
  const searchUrl =
    "https://api.themoviedb.org/3/search/movie?api_key=" +
    TMDB_API_KEY +
    "&include_adult=false" +
    "&query=" +
    encodeURIComponent(cleanTitle);

  // BUG FIX: when a specific year was given (e.g. typing "Sardar 2022"),
  // this used to run the plain query above and filter the year client-side
  // further down. TMDB's plain text search sorts by relevance/popularity
  // and returns only one page of ~20 results — for a short, generic title
  // shared with an older, more popular film (the 1993 "Sardar" vs the 2022
  // one), the intended film can be crowded out of that single page
  // entirely, so the year filter below never even sees it and silently
  // falls through to ranking the WRONG film by overall popularity instead.
  // Asking TMDB to filter by primary_release_year server-side first avoids
  // that. Only fall back to the plain query if the year-scoped search
  // comes up empty, so a slightly-off year on TMDB's own data doesn't
  // create a dead end where nothing gets added at all.
  let searchResponse = { results: [] };
  if (!movie && forcedYear) {
    searchResponse = JSON.parse(
      UrlFetchApp.fetch(searchUrl + "&primary_release_year=" + encodeURIComponent(forcedYear)).getContentText()
    );
  }
  if (!movie && !searchResponse.results.length) {
    searchResponse = JSON.parse(UrlFetchApp.fetch(searchUrl).getContentText());
  }

  if (!movie && !searchResponse.results.length) return;

  const indianLanguages = ["ta", "hi", "te", "ml", "kn", "bn", "mr"];
  const queryLower = cleanTitle.toLowerCase().trim();

  // Helper: score a result by how well it matches (exact title + Indian language + popularity)
  function rankResults(results) {
    return results.slice().sort((a, b) => {
      // 1. Exact title match wins big
      const aExact = (a.title || "").toLowerCase().trim() === queryLower ? 1 : 0;
      const bExact = (b.title || "").toLowerCase().trim() === queryLower ? 1 : 0;
      if (aExact !== bExact) return bExact - aExact;
      // 2. Original-title exact match (handles transliteration)
      const aOrig = (a.original_title || "").toLowerCase().trim() === queryLower ? 1 : 0;
      const bOrig = (b.original_title || "").toLowerCase().trim() === queryLower ? 1 : 0;
      if (aOrig !== bOrig) return bOrig - aOrig;
      // 3. Then by popularity
      return b.popularity - a.popularity;
    });
  }

  // Best match: when we have BOTH year and language, require both — this pins
  // down the exact film on a re-score (e.g. the Hindi 2012 "Cocktail", not another).
  if (!movie && forcedYear && forcedLanguage) {
    const both = searchResponse.results.filter(m =>
      m.release_date && m.release_date.substring(0, 4) === forcedYear &&
      m.original_language === forcedLanguage);
    movie = rankResults(both)[0];
  }

  // Next: a specific year was given — prefer the movie matching that year
  if (!movie && forcedYear) {
    const yearMatches = searchResponse.results.filter(m => m.release_date && m.release_date.substring(0, 4) === forcedYear);
    movie = rankResults(yearMatches)[0];
  }

  // Otherwise: force language if known, else Indian languages — ranked by exact match
  if (!movie) {
    const langFiltered = searchResponse.results.filter(m => forcedLanguage
      ? m.original_language === forcedLanguage
      : indianLanguages.includes(m.original_language));
    movie = rankResults(langFiltered)[0];
  }

  // Fall back to best-ranked overall if no Indian match found
  if (!movie) {
    movie = rankResults(searchResponse.results)[0];
  }

  const movieId = movie.id;

  // Store the TMDB ID so future re-scores use the exact-ID fast path above.
  sheet.getRange(lastRow, TMDB_ID_COL).setValue(movieId);

  // --- Trailer ---
  const videosUrl =
    "https://api.themoviedb.org/3/movie/" +
    movieId +
    "/videos?api_key=" +
    TMDB_API_KEY;

  const videos = JSON.parse(UrlFetchApp.fetch(videosUrl).getContentText());

  const videoResults = videos.results || [];
  const trailer =
    videoResults.find(v =>
      v.site === "YouTube" && v.type === "Trailer" && v.official
    ) ||
    videoResults.find(v =>
      v.site === "YouTube" && (v.type === "Trailer" || v.type === "Teaser")
    );

  const trailerUrl = trailer
    ? "https://www.youtube.com/watch?v=" + trailer.key
    : "https://www.youtube.com/results?search_query=" + encodeURIComponent(cleanTitle + " official trailer");

  // --- Streaming Providers ---
  const providerUrl =
    "https://api.themoviedb.org/3/movie/" +
    movieId +
    "/watch/providers?api_key=" +
    TMDB_API_KEY;

  const providerData = JSON.parse(UrlFetchApp.fetch(providerUrl).getContentText());

  let streaming = "";
  let streamType = "";
  if (providerData.results && providerData.results.US) {
    const us = providerData.results.US;
    // Priority: subscription (flatrate) > free > rent > buy
    if (us.flatrate && us.flatrate.length) {
      streaming = us.flatrate.map(p => p.provider_name).join(", ");
      streamType = "stream";
    } else if (us.free && us.free.length) {
      streaming = us.free.map(p => p.provider_name).join(", ");
      streamType = "free";
    } else if (us.ads && us.ads.length) {
      streaming = us.ads.map(p => p.provider_name).join(", ");
      streamType = "free";
    } else if (us.rent && us.rent.length) {
      streaming = us.rent.map(p => p.provider_name).join(", ");
      streamType = "rent";
    } else if (us.buy && us.buy.length) {
      streaming = us.buy.map(p => p.provider_name).join(", ");
      streamType = "buy";
    }
  }

  let streamingUK = "";
  let streamTypeUK = "";
  if (providerData.results && providerData.results.GB) {
    const gb = providerData.results.GB;
    // Priority: subscription (flatrate) > free > rent > buy
    if (gb.flatrate && gb.flatrate.length) {
      streamingUK = gb.flatrate.map(p => p.provider_name).join(", ");
      streamTypeUK = "stream";
    } else if (gb.free && gb.free.length) {
      streamingUK = gb.free.map(p => p.provider_name).join(", ");
      streamTypeUK = "free";
    } else if (gb.ads && gb.ads.length) {
      streamingUK = gb.ads.map(p => p.provider_name).join(", ");
      streamTypeUK = "free";
    } else if (gb.rent && gb.rent.length) {
      streamingUK = gb.rent.map(p => p.provider_name).join(", ");
      streamTypeUK = "rent";
    } else if (gb.buy && gb.buy.length) {
      streamingUK = gb.buy.map(p => p.provider_name).join(", ");
      streamTypeUK = "buy";
    }
  }

  // --- Movie Details ---
  const detailsUrl =
    "https://api.themoviedb.org/3/movie/" +
    movieId +
    "?api_key=" +
    TMDB_API_KEY;

  const details = JSON.parse(UrlFetchApp.fetch(detailsUrl).getContentText());
  const releaseDate = details.release_date || movie.release_date || "";
  const releaseYear = releaseDate ? releaseDate.substring(0, 4) : "";

  // --- ADULT / PORN CONTENT GUARD ---
  // Reject the film if TMDB flags it as adult, or if its title/genres signal
  // pornographic content. Prevents friends from adding porn to the database.
  const adultTitlePatterns = /\b(xxx|porn|erotic|erotica|adult film|hardcore|softcore|bhabhi\s*hot|uncut\s*adult|18\+|nsfw)\b/i;
  const isAdultFlagged = details.adult === true;
  const titleLooksAdult = adultTitlePatterns.test(String(details.title || "")) ||
                          adultTitlePatterns.test(String(details.original_title || ""));
  if (isAdultFlagged || titleLooksAdult) {
    Logger.log("BLOCKED adult content: " + (details.title || cleanTitle) + " (row " + lastRow + ")");
    // Wipe the row so nothing partial remains
    try {
      sheet.getRange(lastRow, 1, 1, 35).clearContent();
      sheet.getRange(lastRow, 1).setValue("[blocked: adult content not allowed]");
    } catch (wErr) { Logger.log("Adult-row cleanup failed: " + wErr); }
    SpreadsheetApp.getActive().toast("That title was blocked (adult content is not allowed).", "GMDB", 6);
    return;
  }

  // --- SHORT FILM GUARD --- (see SHORT_FILM_MAX_MINUTES above for why)
  if (details.runtime > 0 && details.runtime < SHORT_FILM_MAX_MINUTES) {
    Logger.log("BLOCKED short film (" + details.runtime + " min): " + (details.title || cleanTitle) + " (row " + lastRow + ")");
    try {
      sheet.getRange(lastRow, 1, 1, 35).clearContent();
      sheet.getRange(lastRow, 1).setValue("[blocked: short film, not a feature]");
    } catch (wErr) { Logger.log("Short-film row cleanup failed: " + wErr); }
    SpreadsheetApp.getActive().toast("That title was blocked (" + details.runtime + " min — looks like a short film, not a feature).", "GMDB", 6);
    return;
  }

  // --- Credits ---
  const creditsUrl =
    "https://api.themoviedb.org/3/movie/" +
    movieId +
    "/credits?api_key=" +
    TMDB_API_KEY;

  const credits = JSON.parse(UrlFetchApp.fetch(creditsUrl).getContentText());

  const director = (credits.crew || []).find(p => p.job === "Director")?.name || "";
  const genre = (details.genres || []).map(g => g.name).join(", ");

  // Top cast photos (TMDB's own credits.cast, sorted by billing order) for
  // display on the website. Stored as JSON: [{name, photo}]. photo is ""
  // if TMDB has no profile image on file for that actor.
  const castPhotos = (credits.cast || [])
    .slice(0, 6)
    .map(p => ({
      name: p.name || "",
      photo: p.profile_path ? "https://image.tmdb.org/t/p/w185" + p.profile_path : ""
    }));
  const posterUrl = details.poster_path
    ? "https://image.tmdb.org/t/p/w500" + details.poster_path
    : "";

  // --- OMDB (use cleanTitle so "Gilli Tamil" doesn't confuse OMDB) ---
  let omdbUrl =
    "https://www.omdbapi.com/?apikey=" +
    OMDB_API_KEY +
    "&t=" +
    encodeURIComponent(cleanTitle);
  if (releaseYear) omdbUrl += "&y=" + encodeURIComponent(releaseYear);

  const omdbData = JSON.parse(UrlFetchApp.fetch(omdbUrl).getContentText());

  // Resolve a readable language name early so it can anchor Gemini's IMDb
  // search for generic titles (e.g. "Youth") that collide with same-named
  // films in other languages/countries.
  const langMapEarly = {ta:"Tamil", hi:"Hindi", ml:"Malayalam", te:"Telugu", kn:"Kannada", bn:"Bengali", mr:"Marathi", en:"English"};
  const filmLanguage = langMapEarly[movie.original_language] || movie.original_language || "";

  // --- Gemini AI Review (use cleanTitle + safe release year for accuracy) ---
  // If Gemini fails (quota, safety filter, invalid response after its own
  // retries), don't let that wipe out a row that otherwise has perfectly
  // good TMDB data already fetched above (director, genre, poster, rating,
  // streaming). This matters most for the website's "+ Add Movie" flow
  // (doPost), which is a fire-and-forget no-cors POST — there's no other
  // way for anyone to ever find out this failed, so the row would
  // otherwise sit as a bare, invisible stub (just the typed title) forever.
  //
  // Re-check the CURRENT director cell (not the earlier existingDirector
  // var, which can be stale — e.g. isUserTitleEdit already cleared columns
  // 2-35 above, so existingDirector's in-memory value no longer matches
  // what's actually in the sheet). If there's real existing data right
  // now, re-throw and abort exactly like before this fix — safest to leave
  // a good row completely untouched rather than risk overwriting it with
  // blanks below. Only fall back to a safe empty review when there's
  // genuinely nothing to lose.
  let aiReview;
  try {
    // On a re-score the film was found by its stored TMDB ID, so give
    // Gemini TMDB's title rather than whatever text is in the cell — a
    // title Sheets had turned into a date ("Mon Sep 21 2026 00:00:00 …")
    // otherwise got reviewed as-is, and Gemini found nothing and scored 0.
    const reviewTitle = (forceRescore && (details.title || movie.title)) || cleanTitle;
    aiReview = getGeminiMovieReview(reviewTitle, releaseYear, filmLanguage);
  } catch (geminiErr) {
    const currentDirector = sheet.getRange(lastRow, 3).getValue();
    if (currentDirector) {
      throw geminiErr;
    }
    Logger.log("Gemini review failed for '" + cleanTitle + "' (row " + lastRow + "): " + geminiErr +
      " — saving TMDB data only; row needs a re-score (Fill next blank movie will pick it up).");
    aiReview = {
      consensusTier: "", gauthamScore: "", writingQuality: "", emotionalImpact: "",
      engagementPacing: "", performances: "", rewatchability: "", criticalConsensus: "",
      audienceReception: "", reviewSummary: "", storyline: "", trivia: "",
      reviewSources: "", scoreReasoning: "", confidence: "", ottInfo: "",
      cast: "", musicDirector: "", hitSongs: "", hitSongsDetails: [], takeaway: "",
      imdbRatingLive: "", imdbVotesLive: "", streamingLive: "", streamingLiveUK: "",
      letterboxdRatingLive: "", boxOfficeVerdict: "", wordOfMouth: ""
    };
  }

  // --- Write all data to sheet ---
  // Use official TMDB title instead of what user typed
  const officialTitle = details.title || movie.title || cleanTitle;
  // Plain-text format first: otherwise Sheets auto-converts a title that
  // looks like a date (e.g. "September 21") into a Date, and every later
  // lookup then searches for "Mon Sep 21 2026 00:00:00 GMT-0400 …".
  sheet.getRange(lastRow, 1).setNumberFormat("@").setValue(officialTitle);
  sheet.getRange(lastRow, 2).setValue(releaseYear);
  sheet.getRange(lastRow, 31).setValue(releaseDate); // full YYYY-MM-DD for precise sorting

  // Same protection as ratings/streaming: TMDB's credits/details endpoints
  // can occasionally return incomplete data on a given call even for a
  // movie that has this info. Never let a temporary gap silently erase
  // previously-confirmed Director/Genre/Poster — this is the exact field
  // (Director) involved in the original incident that started all of
  // today's fixes, so it's worth closing this properly.
  const existingDirectorVal = sheet.getRange(lastRow, 3).getValue();
  if (director || !existingDirectorVal) sheet.getRange(lastRow, 3).setValue(director);

  const existingGenre = sheet.getRange(lastRow, 4).getValue();
  if (genre || !existingGenre) sheet.getRange(lastRow, 4).setValue(genre);

  const existingPoster = sheet.getRange(lastRow, 5).getValue();
  if (posterUrl || !existingPoster) sheet.getRange(lastRow, 5).setValue(posterUrl);
  // TMDB genuinely returns 0 for movies with no votes yet on TMDB itself
  // (very new/niche releases) — same situation as IMDb's "N/A" above. Only
  // overwrite an existing real rating if TMDB actually has a nonzero value
  // this time, so a temporary 0 never erases a good number.
  const newTmdbRating = details.vote_average || 0;
  const existingTmdbRating = sheet.getRange(lastRow, 6).getValue();
  if (newTmdbRating || !existingTmdbRating) sheet.getRange(lastRow, 6).setValue(newTmdbRating);
  // OMDB is a third-party aggregator that syncs from IMDb on its own
  // schedule (not live) — it commonly lags days/weeks behind IMDb's actual
  // site for brand-new releases. This isn't just a "missing data" problem —
  // OMDB can confidently return a STALE-but-present number (e.g. an early
  // 7.1 rating that has since moved to 8.9 as more votes came in), and a
  // present-but-wrong value used to always beat Gemini's live search, so
  // re-scoring never actually corrected it. Fix: for RECENT releases
  // specifically (where this swing is common — ratings are volatile in the
  // first several weeks as the voter pool grows), trust the live search
  // over OMDB's cache. For older, more settled titles, OMDB's number is
  // very unlikely to still be wrong, so keep it as the primary source there.
  const omdbRating = (omdbData.imdbRating && omdbData.imdbRating !== "N/A") ? omdbData.imdbRating : "";
  const omdbVotes = (omdbData.imdbVotes && omdbData.imdbVotes !== "N/A") ? omdbData.imdbVotes : "";
  // Defensive cleanup in case Gemini doesn't perfectly follow the format
  // instructions — strip any "/10" suffix and trim whitespace regardless.
  const rawGeminiRating = String(aiReview.imdbRatingLive || "").replace(/\s*\/\s*10\s*$/, "").trim();
  const geminiRating = (rawGeminiRating && rawGeminiRating !== "N/A") ? rawGeminiRating : "";
  const geminiVotes = (aiReview.imdbVotesLive && aiReview.imdbVotesLive !== "N/A") ? String(aiReview.imdbVotesLive).trim() : "";

  const relTimeForImdb = new Date(releaseDate || "").getTime();
  const isRecentForImdb = !isNaN(relTimeForImdb) && relTimeForImdb >= (Date.now() - 60 * 24 * 60 * 60 * 1000); // 60 days
  const newImdbRating = (isRecentForImdb && geminiRating) ? geminiRating : (omdbRating || geminiRating);
  const newImdbVotes = (isRecentForImdb && geminiVotes) ? geminiVotes : (omdbVotes || geminiVotes);
  const existingImdbRating = sheet.getRange(lastRow, 7).getValue();
  const existingImdbVotes = sheet.getRange(lastRow, 8).getValue();
  if (newImdbRating || !existingImdbRating) sheet.getRange(lastRow, 7).setValue(newImdbRating);
  if (newImdbVotes || !existingImdbVotes) sheet.getRange(lastRow, 8).setValue(newImdbVotes);
  // --- Score-based tier override ---
  // Kept in sync by hand with the MASALA_TIERS boundaries in index.html.
  function getTierFromScore(score) {
    const s = Number(score);
    if (s >= 85) return "Vera Level";
    if (s >= 75) return "Semma";
    if (s >= 65) return "Paakkalam";
    if (s >= 50) return "Parava illa";
    return "Mokkai";
  }
  // --- Audience reception: combine several independent signals ---
  // Gemini's single audienceReception number swung with whatever one search
  // turned up. Combine it with ratings we already fetch and two fixed-label
  // verdicts, so no single source (one bad search, one fan-brigaded IMDb
  // rating) can move the result much. Only when Gemini actually answered —
  // a failed review leaves this blank like every other dimension.
  // Skip it when Gemini came back with no real review (every dimension 0
  // or blank) — otherwise a lone IMDb rating produced an audience score
  // sitting next to an empty review.
  const geminiReviewed = ["writingQuality", "emotionalImpact", "engagementPacing", "performances", "rewatchability", "criticalConsensus"]
    .some(k => Number(aiReview[k]) > 0);
  if (geminiReviewed && aiReview.audienceReception !== "" && aiReview.audienceReception != null) {
    const audience = computeAudienceReception_({
      gemini: aiReview.audienceReception,
      letterboxd: aiReview.letterboxdRatingLive,
      imdbRating: newImdbRating || existingImdbRating,
      imdbVotes: newImdbVotes || existingImdbVotes,
      tmdbRating: details.vote_average,
      tmdbVotes: details.vote_count,
      boxOfficeVerdict: aiReview.boxOfficeVerdict,
      wordOfMouth: aiReview.wordOfMouth
    });
    if (audience.score) {
      Logger.log("Audience reception for '" + officialTitle + "': " + audience.score +
        " (Gemini said " + aiReview.audienceReception + ") from " + audience.used.join(", ") +
        (audience.dropped.length ? "; ignored " + audience.dropped.join(", ") : ""));
      aiReview.audienceReception = audience.score;
    }
  }

  // Compute the score here from the seven dimensions instead of trusting
  // Gemini's own gauthamScore: it's told the weights, but its arithmetic
  // isn't reliable, so the published weights wouldn't actually hold.
  // Falls back to Gemini's number only if a dimension is missing.
  const SCORE_WEIGHTS = {
    writingQuality: 0.20, engagementPacing: 0.20, emotionalImpact: 0.15,
    audienceReception: 0.15, performances: 0.10, rewatchability: 0.10,
    criticalConsensus: 0.10
  };
  let computedScore = 0, haveAllDims = true;
  Object.keys(SCORE_WEIGHTS).forEach(k => {
    const v = Number(aiReview[k]);
    if (aiReview[k] === "" || aiReview[k] == null || !isFinite(v) || v <= 0 || v > 100) haveAllDims = false;
    else computedScore += v * SCORE_WEIGHTS[k];
  });
  const geminiScore = Math.round(Number(aiReview.gauthamScore)) || "";
  const roundedScore = haveAllDims ? Math.round(computedScore) : geminiScore;
  if (haveAllDims && geminiScore && Math.abs(roundedScore - geminiScore) >= 3) {
    Logger.log("Score for '" + officialTitle + "': computed " + roundedScore + " from dimensions, Gemini said " + geminiScore + " — using computed.");
  }
  // getTierFromScore() always returns SOME tier (falls through to "Mokkai"
  // for 0/NaN) — only meaningful when there's an actual score to back it;
  // otherwise this would write "Mokkai" next to a blank score (e.g. the
  // Gemini-failure fallback above), which is misleading and unnecessary
  // since a blank score already keeps the row off the site regardless.
  const correctedTier = roundedScore ? getTierFromScore(roundedScore) : "";

  sheet.getRange(lastRow, 9).setValue(correctedTier);
  sheet.getRange(lastRow, 10).setValue(roundedScore);
  // When this film was last scored, so rescoreNewlyStreaming can tell a
  // film scored around its theater release from one scored once it was
  // already streaming.
  if (roundedScore) {
    try {
      const scoredId = String(sheet.getRange(lastRow, 35).getValue()).trim();
      if (/^\d+$/.test(scoredId)) PropertiesService.getScriptProperties().setProperty("SCORED_" + scoredId, String(Date.now()));
    } catch (e) { /* bookkeeping only */ }
  }
  sheet.getRange(lastRow, 11).setValue(stripCitationMarkers_(aiReview.reviewSummary));
  sheet.getRange(lastRow, 33).setValue(stripCitationMarkers_(aiReview.storyline));   // Storyline (synopsis)
  sheet.getRange(lastRow, 34).setValue(stripCitationMarkers_(aiReview.trivia));      // Trivia (facts)
  sheet.getRange(lastRow, 12).setValue(aiReview.reviewSources);
  sheet.getRange(lastRow, 13).setValue(stripCitationMarkers_(aiReview.scoreReasoning));
  sheet.getRange(lastRow, 14).setValue(aiReview.confidence);

  // Same protection as IMDb/TMDB ratings: a re-score can hit a brief TMDB
  // data gap or licensing blip and get an empty providers response even
  // though the movie hasn't actually left streaming. Only overwrite the
  // existing streaming info if we actually found something new this time;
  // never let "found nothing" silently erase previously-confirmed data.
  // (refreshStreamingStatus is the DEDICATED function for detecting a movie
  // actually leaving a platform over time — that one still clears freely,
  // since watching for removal is its whole purpose.)
  //
  // FALLBACK: if TMDB's own provider check found nothing, fall back to
  // Gemini's live Google Search result (same call already made for scoring,
  // no extra cost). TMDB's structured provider data (via JustWatch) can lag
  // several days behind real announcements for brand-new releases — Gemini's
  // live search can catch a real news article about a streaming release
  // before TMDB's database has synced it.
  //
  // HARD BLOCKLIST: confirmed India-exclusive platforms that Gemini has been
  // observed reporting as "US" availability by mistake — it finds real news
  // about the movie streaming in India and conflates that with the explicit
  // "in the US" instruction. JioHotstar specifically is verified NOT
  // available in the US at all (geo-blocked, India-only) via direct
  // research, not assumption. If Gemini names one of these, treat it the
  // same as if it had found nothing, rather than trusting the US claim.
  const INDIA_ONLY_PLATFORMS = /jiohotstar|^hotstar$|disney\+? ?hotstar/i;
  let geminiStreamingRaw = (aiReview.streamingLive && aiReview.streamingLive !== "N/A")
    ? stripCitationMarkers_(aiReview.streamingLive) : "";
  if (geminiStreamingRaw && INDIA_ONLY_PLATFORMS.test(geminiStreamingRaw)) {
    Logger.log("Rejected Gemini streaming claim '" + geminiStreamingRaw + "' for '" + officialTitle + "' — confirmed India-only platform, not trusted as US availability.");
    geminiStreamingRaw = "";
  }
  if (geminiStreamingRaw && NON_PLATFORM_STREAMING_ANSWER.test(geminiStreamingRaw)) {
    Logger.log("Rejected Gemini streaming claim '" + geminiStreamingRaw + "' for '" + officialTitle + "' — reports a status (e.g. still theatrical), not an actual platform.");
    geminiStreamingRaw = "";
  }
  const geminiStreaming = geminiStreamingRaw;
  const effectiveStreaming = streaming || geminiStreaming;

  const existingStreaming = sheet.getRange(lastRow, 15).getValue();
  if (effectiveStreaming || !existingStreaming) {
    sheet.getRange(lastRow, 15).setValue(effectiveStreaming);
  }

  // --- UK streaming (col 41): same protect-existing-data pattern as the US
  // column above, with the same TMDB-empty -> Gemini live-search fallback
  // (TMDB/JustWatch provider data can lag real UK announcements too).
  let geminiStreamingUK = (aiReview.streamingLiveUK && aiReview.streamingLiveUK !== "N/A")
    ? stripCitationMarkers_(aiReview.streamingLiveUK) : "";
  if (geminiStreamingUK && NON_PLATFORM_STREAMING_ANSWER.test(geminiStreamingUK)) {
    Logger.log("Rejected Gemini UK streaming claim '" + geminiStreamingUK + "' for '" + officialTitle + "' — reports a status (e.g. still theatrical), not an actual platform.");
    geminiStreamingUK = "";
  }
  const effectiveStreamingUK = streamingUK || geminiStreamingUK;

  const existingStreamingUK = sheet.getRange(lastRow, 41).getValue();
  if (effectiveStreamingUK || !existingStreamingUK) {
    sheet.getRange(lastRow, 41).setValue(effectiveStreamingUK);
  }

  // --- US theatrical status (col 43): gates the site's "Now in Theaters"
  // badge and "Likely in Theaters" showtimes link — see checkUSTheatricalRelease_
  // for why this needs a live search instead of trusting TMDB's release_date.
  // Only worth checking for a genuinely recent release; skip it entirely for
  // old catalog adds/re-scores where the badge could never show anyway (0-60
  // days covers both frontend consumers' eligibility windows with buffer).
  // Never overwrite an existing "Yes" — once confirmed, stays confirmed.
  const daysSinceRelease = isNaN(relTimeForImdb) ? null : (Date.now() - relTimeForImdb) / (24 * 60 * 60 * 1000);
  const existingUsTheatrical = sheet.getRange(lastRow, 43).getValue();
  if (!existingUsTheatrical && daysSinceRelease !== null && daysSinceRelease >= -7 && daysSinceRelease <= 60) {
    try {
      if (checkUSTheatricalRelease_(officialTitle, releaseYear, filmLanguage)) {
        sheet.getRange(lastRow, 43).setValue("Yes");
      }
    } catch (err) {
      Logger.log("US theatrical check failed for '" + officialTitle + "': " + err);
    }
  }

  // --- StreamingSince (col 32): stamp the date a film first appears on streaming ---
  // Only for recent releases (last 5 months), so old catalog titles aren't flagged "new".
  try {
    const sinceCell = sheet.getRange(lastRow, 32);
    // Trim + treat whitespace-only as empty — a stray space or leftover
    // invalid value from an earlier failed attempt would otherwise read as
    // "truthy" and permanently block re-stamping on every future re-score,
    // even though the cell looks empty in the sheet.
    const existingSinceRaw = sinceCell.getValue();
    const existingSince = String(existingSinceRaw || "").trim();
    const relTime = new Date(releaseDate || "").getTime();
    // BUG FIX: this only checked "not older than 5 months," never "has the
    // release date actually passed" — so a film with a future ReleaseDate
    // (always "recent" by that lone check) could get stamped as streaming
    // TODAY the moment TMDB/Gemini reported provider info early, ahead of
    // its real release (e.g. Babita Singh Reporting: ReleaseDate 2 days
    // out, but Amazon Prime Video already showing in TMDB/Gemini's search).
    const isRecent = !isNaN(relTime) && relTime <= Date.now() && relTime >= (Date.now() - 5 * 30 * 24 * 60 * 60 * 1000); // 5 months, matches the website's "New on Streaming" window
    // Use whichever confirms streaming — a fresh find from THIS run, or the
    // already-known value already protected in column 15. Without this,
    // a transient TMDB/Gemini gap on a re-score (common — same class of
    // issue we've hit before) would silently block the stamp forever, even
    // though the movie is genuinely already confirmed streaming from an
    // earlier successful run. This is exactly what happened with Thaai
    // Kizhavi: effectiveStreaming="" on this run, despite "Apple TV, Hulu"
    // already sitting correctly in the Streaming column.
    const currentlyStreaming = effectiveStreaming || existingStreaming;
    if (!existingSince) {
      Logger.log("StreamingSince check for row " + lastRow + " (" + officialTitle + "): effectiveStreaming=" + JSON.stringify(effectiveStreaming) + ", existingStreaming=" + JSON.stringify(existingStreaming) + ", isRecent=" + isRecent + ", releaseDate=" + releaseDate);
    }
    if (currentlyStreaming && !existingSince && isRecent) {
      sinceCell.setValue(new Date());
    }
    // No "clear stamp if !streaming" here anymore — a transient TMDB gap
    // during a re-score shouldn't erase a real streaming-arrival date.
    // refreshStreamingStatus is the function that legitimately clears this
    // when a movie actually leaves a platform.
  } catch (sinceErr) {
    Logger.log("StreamingSince stamp failed for row " + lastRow + ": " + sinceErr);
  }
  // Use accurate TMDB-based label where available, otherwise Gemini's
  // confirmed fallback. Same preserve-if-empty protection as above.
  const existingOttLabel = sheet.getRange(lastRow, 16).getValue();
  let ottLabel = "";
  if (streaming) {
    const typeLabel = { stream: "Stream", free: "Free", rent: "Rent", buy: "Buy" }[streamType] || "Available";
    ottLabel = typeLabel + " on " + streaming + " (US)";
    sheet.getRange(lastRow, 16).setValue(ottLabel);
  } else if (geminiStreaming) {
    // Gemini confirmed it but doesn't tell us rent/buy/subscription — use a
    // neutral label rather than guessing the exact type.
    ottLabel = "Available on " + geminiStreaming + " (US)";
    sheet.getRange(lastRow, 16).setValue(ottLabel);
  } else if (!existingOttLabel) {
    sheet.getRange(lastRow, 16).setValue(""); // genuinely never had one — fine to leave blank
  }
  // else: found nothing new, but a real label already exists — leave it alone.
  sheet.getRange(lastRow, 17).setValue(trailerUrl);
  const r = (v) => v ? Math.round(Number(v)) : "";
  sheet.getRange(lastRow, 18).setValue(r(aiReview.writingQuality));
  sheet.getRange(lastRow, 19).setValue(r(aiReview.emotionalImpact));
  sheet.getRange(lastRow, 20).setValue(r(aiReview.engagementPacing));
  sheet.getRange(lastRow, 21).setValue(r(aiReview.performances));
  sheet.getRange(lastRow, 22).setValue(r(aiReview.rewatchability));
  sheet.getRange(lastRow, 23).setValue(r(aiReview.criticalConsensus));
  sheet.getRange(lastRow, 24).setValue(r(aiReview.audienceReception));
  // Map language code to readable name and write to column 30 (AD)
  const langMap = {ta:"Tamil", hi:"Hindi", ml:"Malayalam", te:"Telugu", kn:"Kannada", bn:"Bengali", mr:"Marathi", en:"English"};
  const langName = langMap[movie.original_language] || movie.original_language || "";
  sheet.getRange(lastRow, 30).setValue(langName);
  sheet.getRange(lastRow, 26).setValue(aiReview.cast || "");
  sheet.getRange(lastRow, 27).setValue(aiReview.musicDirector || "");
  sheet.getRange(lastRow, 28).setValue(aiReview.hitSongs || "");
  sheet.getRange(lastRow, 29).setValue(stripCitationMarkers_(aiReview.takeaway));
  // HitSongsDetails (col 42): per-song "why it's a hit" + Masala Meter Song
  // Score, keyed to the titles in column 28 (HitSongs). Same
  // preserve-if-empty caution as cast photos below — a Gemini response that
  // skipped this array shouldn't erase a previously-good one.
  let hitSongsDetails = [];
  if (Array.isArray(aiReview.hitSongsDetails)) {
    hitSongsDetails = aiReview.hitSongsDetails
      .filter(d => d && d.title)
      .map(d => {
        const scoreNum = Math.round(Number(d.score) * 10) / 10;
        return {
          title: String(d.title).trim(),
          singers: stripCitationMarkers_(d.singers),
          whyHit: stripCitationMarkers_(d.whyHit),
          score: (scoreNum > 0 && scoreNum <= 10) ? scoreNum.toFixed(1) : "",
          raaga: String(d.raaga || "").trim(),
          trivia: stripCitationMarkers_(d.trivia || ""),
          arrangement: stripCitationMarkers_(d.arrangement || "")
        };
      });
  }
  const existingSongDetails = sheet.getRange(lastRow, 42).getValue();
  if (hitSongsDetails.length || !existingSongDetails) {
    sheet.getRange(lastRow, 42).setValue(JSON.stringify(hitSongsDetails));
  }
  // Same protection — don't overwrite existing cast photos with an empty
  // list if this particular TMDB credits call happened to return none.
  const existingCastPhotos = sheet.getRange(lastRow, 38).getValue();
  if (castPhotos.length || !existingCastPhotos) {
    sheet.getRange(lastRow, 38).setValue(JSON.stringify(castPhotos));
  }
  // --- Keep the sheet tidy: clip long text + fix this row's height to 21px ---
  try {
    // Clip wrapping for the whole row so long reviews don't expand the row
    sheet.getRange(lastRow, 1, 1, 35).setWrap(false);
    // Force a uniform compact row height
    sheet.setRowHeight(lastRow, 21);
  } catch (tidyErr) {
    Logger.log("Row tidy failed for row " + lastRow + ": " + tidyErr);
  }
}


// =============================================
// GEMINI AI REVIEW
// =============================================
// Combines audience signals into one 0-100 audienceReception score.
// Each signal is put on a 0-100 scale; public ratings with too few votes
// are skipped, and a public rating far out of line with the rest is
// treated as fan/hate voting and dropped. With 4+ signals the highest and
// lowest are trimmed before averaging, so one outlier can't swing it.
// Returns {score: "" when there's nothing to go on, used, dropped}.
const BOX_OFFICE_SCORES = { "sleeper hit": 92, "strong hold": 82, "average": 62, "opened big then crashed": 45, "flop": 35 };
const WORD_OF_MOUTH_SCORES = { "very positive": 90, "positive": 76, "mixed": 58, "negative": 38 };
function parseVoteCount_(v) {
  const m = String(v || "").replace(/,/g, "").trim().match(/^([\d.]+)\s*([km])?/i);
  if (!m) return 0;
  return Number(m[1]) * (/k/i.test(m[2] || "") ? 1000 : /m/i.test(m[2] || "") ? 1000000 : 1);
}
function computeAudienceReception_(src) {
  const used = [], dropped = [];
  const verdicts = [], ratings = [];
  const g = Number(src.gemini);
  if (isFinite(g) && g > 0 && g <= 100) verdicts.push({ name: "Gemini " + Math.round(g), v: g });
  const bo = BOX_OFFICE_SCORES[String(src.boxOfficeVerdict || "").trim().toLowerCase()];
  if (bo) verdicts.push({ name: "box office '" + src.boxOfficeVerdict + "'", v: bo });
  const wom = WORD_OF_MOUTH_SCORES[String(src.wordOfMouth || "").trim().toLowerCase()];
  if (wom) verdicts.push({ name: "word of mouth '" + src.wordOfMouth + "'", v: wom });

  const lb = Number(String(src.letterboxd || "").replace(/[^\d.]/g, ""));
  if (lb > 0 && lb <= 5) ratings.push({ name: "Letterboxd " + lb, v: lb * 20 });
  const imdb = Number(String(src.imdbRating || "").replace(/\s*\/\s*10\s*$/, ""));
  if (imdb > 0 && imdb <= 10) {
    if (parseVoteCount_(src.imdbVotes) >= 500) ratings.push({ name: "IMDb " + imdb, v: imdb * 10 });
    else dropped.push("IMDb " + imdb + " (too few votes)");
  }
  const tmdb = Number(src.tmdbRating);
  if (tmdb > 0 && tmdb <= 10) {
    if (Number(src.tmdbVotes) >= 50) ratings.push({ name: "TMDB " + tmdb, v: tmdb * 10 });
    else dropped.push("TMDB " + tmdb + " (too few votes)");
  }

  // Public ratings are where brigading shows up: drop one that sits 20+
  // points from the middle of the other signals.
  let signals = verdicts.slice();
  ratings.forEach(r => {
    const others = verdicts.concat(ratings.filter(x => x !== r)).map(x => x.v).sort((a, b) => a - b);
    if (others.length) {
      const mid = others.length % 2 ? others[(others.length - 1) / 2] : (others[others.length / 2 - 1] + others[others.length / 2]) / 2;
      if (Math.abs(r.v - mid) >= 20) { dropped.push(r.name + " (out of line)"); return; }
    }
    signals.push(r);
  });

  if (!signals.length) return { score: "", used: used, dropped: dropped };
  let pool = signals.slice().sort((a, b) => a.v - b.v);
  if (pool.length >= 4) {
    dropped.push(pool[0].name + " (lowest, trimmed)", pool[pool.length - 1].name + " (highest, trimmed)");
    pool = pool.slice(1, -1);
  }
  pool.forEach(x => used.push(x.name));
  const avg = pool.reduce((sum, x) => sum + x.v, 0) / pool.length;
  return { score: Math.round(avg), used: used, dropped: dropped };
}

// Extra rules for every "is this streaming in the US now?" question (the
// dedicated check below and the streamingLive field of a re-score):
// - Today's date. Gemini has no clock, so "streams on SonyLIV from Nov 13"
//   read on Nov 13 looked like a future date and got "N/A" (Anbil Avan,
//   and Dorothy before it). With a postponement check, so an old
//   announcement for a release that slipped doesn't count.
// - SonyLIV, ZEE5, Sun NXT, Aha and Netflix run the same service in the
//   US, but their Indian releases are only covered by Indian outlets, so
//   the US-specific-source rule rejected them. Prime Video keeps the
//   strict rule (its India and US catalogs really differ); JioHotstar
//   never counts.
function streamingDateAndPlatformRules_(title) {
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM d, yyyy");
  return `TODAY'S DATE is ${today}.

RELEASE DATES: an announced streaming date that is today or earlier means the
film IS streaming now, but only after checking it wasn't delayed. Search
"${title}" OTT postponed / delayed / new date. If newer coverage reports a
postponement, use the new date instead. If the announced date is more than 2
days ago and you find nothing at all from on or after that date (no "now
streaming" article, no platform listing), treat it as unconfirmed ("N/A"). An
announced date after today is NOT current availability.

GLOBAL INDIAN STREAMING SERVICES: SonyLIV, ZEE5, Sun NXT, Aha and Netflix run
the same service in the US as in India, so a confirmed release on one of them
counts as US availability even when your sources are Indian outlets (two
credible sources must still agree). This overrides the "US-specific source"
rule for these five only. Amazon Prime Video still needs a US-specific source,
and JioHotstar never counts as US availability.`;
}

// =============================================
// DAILY REVIEW BUDGET — each full film review is a paid Gemini call with
// several Google searches (roughly 5-15¢ each). The automatic jobs stop
// for the day once this many reviews have run; they pick up tomorrow.
// Typing a title into the sheet yourself is never blocked.
// =============================================
const AUTO_REVIEW_DAILY_MAX = 10;
function reviewDayKey_() {
  return "REVIEW_COUNT_" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd");
}
function countGeminiReview_() {
  try {
    const props = PropertiesService.getScriptProperties();
    const k = reviewDayKey_();
    props.setProperty(k, String(Number(props.getProperty(k) || 0) + 1));
    const oldest = "REVIEW_COUNT_" + Utilities.formatDate(new Date(Date.now() - 14 * 86400000), Session.getScriptTimeZone(), "yyyyMMdd");
    props.getKeys().forEach(x => { if (x.indexOf("REVIEW_COUNT_") === 0 && x < oldest) props.deleteProperty(x); });
  } catch (e) { /* counting must never break a review */ }
}
function autoReviewAllowed_() {
  try { return Number(PropertiesService.getScriptProperties().getProperty(reviewDayKey_()) || 0) < AUTO_REVIEW_DAILY_MAX; }
  catch (e) { return true; }
}

// FREE PRE-SCREEN (TMDB only, no Gemini): skip films that almost never
// earn a place before paying for a full review. Returns null to go ahead,
// or {reason, sure}; "sure" skips are remembered like a low score.
//  - only on YouTube (free YouTube releases; YouTube rent/buy is fine)
//  - a short film (under 60 minutes), or a stand-up / stage special
//  - rated under 4.5/10 on TMDB by 10+ people
//  - no poster and almost no interest yet (not remembered: retried later)
function tmdbPrescreen_(tmdbId) {
  if (!tmdbId) return null;
  try {
    const m = JSON.parse(UrlFetchApp.fetch("https://api.themoviedb.org/3/movie/" + tmdbId + "?api_key=" + TMDB_API_KEY +
      "&append_to_response=watch/providers,keywords", { muteHttpExceptions: true }).getContentText());
    if (!m || !m.id) return null;
    const names = [];
    const res = (m["watch/providers"] || {}).results || {};
    ["US", "IN"].forEach(cc => ["flatrate", "free", "ads", "rent", "buy"].forEach(t =>
      ((res[cc] || {})[t] || []).forEach(p => names.push(String(p.provider_name || "")))));
    if (names.length && names.every(n => /youtube/i.test(n) && !/youtube tv/i.test(n))) return { reason: "only on YouTube", sure: true };
    if (m.runtime > 0 && m.runtime < 60) return { reason: "short film, " + m.runtime + " min", sure: true };
    const kw = ((m.keywords || {}).keywords || []).map(k => String(k.name || "")).join(" | ");
    if (/stand-?up|comedy special|concert film|live performance/i.test(kw)) return { reason: "stand-up / stage special, not a film", sure: true };
    if (m.vote_count >= 10 && m.vote_average > 0 && m.vote_average < 4.5) return { reason: "TMDB " + m.vote_average.toFixed(1) + "/10", sure: true };
    if (!m.poster_path && !(m.popularity >= 1)) return { reason: "no poster, very little interest yet", sure: false };
    return null;
  } catch (e) {
    return null; // TMDB hiccup: don't block the film
  }
}

function getGeminiMovieReview(title, year, filmLanguage) {

  const prompt = `
You are an Indian cinema expert and critic. This database focuses exclusively on Indian cinema.

Always prefer the Indian film when multiple films share the same title.
Prioritize: Tamil, Telugu, Malayalam, Kannada, Hindi, Marathi, Bengali.
English movies are ok if reviewed by New York Times or NPR.

For the movie "${title}" (${year}):

Use Google Search to find reviews, audience discussions, and critic opinions.

IMPORTANT: Indian cinema often has limited formal reviews. When formal reviews are scarce:
- Use audience word of mouth, Reddit r/Kollywood, r/BollyBlindsNGossip, r/tollywood
- Use YouTube comment sentiment on trailers
- Use box office performance as a signal of audience reception
- Never penalize a film just for lacking reviews

SCORING — evaluate each dimension from 0-100:

writingQuality: Story structure, screenplay, dialogue, originality
emotionalImpact: Does the film move you? Emotional depth and resonance
engagementPacing: Entertainment & pacing — is it a good time? Fun, holds attention, flow, editing, runtime justification
performances: Acting quality, chemistry, standout performances
rewatchability: Would you watch again? Replay value
criticalConsensus: What critics say (be generous if reviews are scarce)
audienceReception: How regular moviegoers (not star fans) responded — word of mouth, recommendations, box office staying power

CALIBRATION ANCHORS — use these as your scoring reference for Tamil cinema.
These are definitive benchmarks. Score all other movies relative to these.

MUST WATCH (90-100) — All-time great Tamil and Malayalam films:

MALAYALAM MUST WATCH:
Thondimuthalum Driksakshiyum (2017) = 94
Jallikattu (2019) = 93
Kumbalangi Nights (2019) = 92
Ayyapanum Koshiyum (2020) = 91
Nayattu (2021) = 91
Sudani From Nigeria (2018) = 91
Maheshinte Prathikaram (2016) = 91
Mayaanadhi (2017) = 90
Angamaly Diaries (2017) = 90

TAMIL MUST WATCH (IMDb 8.1+ films, all-time greats):
Nayakan (1987) = 97
Thevar Magan (1992) = 96
Kadaisi Vivasayi (2021) = 96
Resurrection (2018) = 96
Anbe Sivam (2003) = 95
Jai Bhim (2021) = 95
Mahanadi (1994) = 95
Moondram Pirai (1982) = 95
Pariyerum Perumal (2018) = 94
Soorarai Pottru (2020) = 94
96 (2018) = 93
Visaaranai (2015) = 93
Meiyazhagan (2024) = 93
Thalapathi (1991) = 93
Kaithi (2019) = 92
Asuran (2019) = 92
Sarpatta Parambarai (2021) = 92
Vada Chennai (2018) = 92
Karnan (2021) = 92
Super Deluxe (2019) = 92
Aruvi (2016) = 91
Vikram (2022) = 91
Maharaja (2024) = 91
Ratsasan (2018) = 91
Thani Oruvan (2015) = 91
Anniyan (2005) = 91
Mudhalvan (1999) = 91
Iruvar (1997) = 91
Papanasam (2015) = 91
Virumandi (2004) = 91
Pudhu Pettai (2006) = 91
Mandela (2021) = 91
Vikram Vedha (2017) = 90
Aaranya Kaandam (2010) = 90
Jigarthanda (2014) = 90
The Crow Egg (2014) = 90
Pithamagan (2003) = 90
Soodhu Kavvum (2013) = 90
Baasha (1995) = 90
Theeran Adhigaram Ondru (2017) = 90
Thillu Mullu (1981) = 90
Alai Payuthey (2000) = 90
Padayappa (1999) = 90
Apoorva Sagodharargal (1989) = 90
Dhuruvangal Pathinaaru (2016) = 90
Mouna Ragam (1986) = 90
Chithha (2023) = 90
Kannathil Muthamittal (2002) = 90
Bombay (1995) = 90
Kuruthipunal (1995) = 90
Michael Madana Kama Rajan (1990) = 90

STRONG RECOMMEND (75-89) — Very good Tamil/Malayalam films:
Maanadu (2021) Tamil = 82
Doctor (2021) Tamil = 78
PS1 (2022) Tamil = 80
Vendhu Thanindhathu Kaadu (2022) Tamil = 83
Sita Ramam (2022) Telugu/Tamil = 82
Gargi (2022) Tamil = 81
Merku Thodarchi Malai (2018) Tamil = 83
Thadam (2019) Tamil = 79
Game Over (2019) Tamil = 78
Love Today (2022) Tamil = 76
Maanagaram (2017) Tamil = 78
Peranbu (2019) Tamil = 85
Virus (2019) Malayalam = 89
Kappela (2020) Malayalam = 82
Unda (2019) Malayalam = 80
Vikrithi (2019) Malayalam = 78
Helen (2019) Malayalam = 79
Android Kunjappan (2019) Malayalam = 77
Uyare (2019) Malayalam = 76
Ishq (2019) Malayalam = 78
Trance (2020) Malayalam = 72

WORTH WATCHING (60-74) — Decent but flawed:
Maragatha Nanayam (2017) = 65
Aval (2017) = 68
Neruppu Da (2017) = 63
Mercury (2018) = 66
Pyaar Prema Kaadhal (2018) = 67
Sardar (2022) = 65

WORTH WATCHING (60-74) anchor for mixed-review commercial films:
Karuppu (2026) = 58 — Suriya mass film, good first half, weak second half, mixed reviews, "flawed but watchable"

SKIP (below 60) — Poor quality, disappointing films:
Beast (2022) = 42
Don (2022) = 48
Sura (2010) Vijay = 20 (IMDb 3.1 — one of worst Tamil films ever)
Aalwar (2007) Ajith = 22 (IMDb 3.0 — very poor)
Tirupathi (2006) Ajith = 25 (IMDb 3.2)
Parattai Engira Azhagu Sundaram (2007) Dhanush = 22 (IMDb 2.8 — worst)
Anbanavan Asaradhavan Adangadhavan (2017) STR = 20 (IMDb 2.2 — among worst ever)
Inga Enna Solluthu (2014) STR = 22 (IMDb 2.5)
Pakka (2018) = 15 (IMDb 1.7 — terrible)
Villu (2009) Vijay = 28 (IMDb 3.6)
Mappillai (2011) Dhanush = 28 (IMDb 3.5)
Jana (2004) Ajith = 25 (IMDb 3.3)
Alex Pandian (2013) Karthi = 28 (IMDb 3.1)
90 Ml (2019) = 28 (IMDb 3.3)
Aegan (2008) Ajith = 35 (IMDb 4.5)
Seema Raja (2018) Sivakarthikeyan = 35 (IMDb 4.3)
Mr. Local (2019) Sivakarthikeyan = 30 (IMDb 3.4)
Puli (2015) Vijay = 32 (IMDb 4.4)
Saamy Square (2018) Vikram = 35 (IMDb 4.4)

SCORING RULES:
IMPORTANT: Do NOT use IMDb ratings as a scoring guide for Indian films.
IMDb scores for Tamil/Indian films are heavily distorted by fan brigading,
hate voting by rival fan bases, and Western voters who don't understand Indian cinema.

HOW TO SCORE EACH VARIABLE — use these specific signals:

writingQuality (screenplay, story, dialogue, originality):
- Signals: top critics (e.g. Baradwaj Rangan, Sudhir Srinivasan) comment on script/writing, critic praise for story structure
- High score if: original concept, tight screenplay, meaningful dialogue
- Low score if: formulaic, plot holes, lazy writing, copy of another film

emotionalImpact (does the film move you, emotional depth):
- Signals: Critics mentioning emotional resonance, audience crying/moved reactions on Reddit
- High score if: genuine emotional moments, relatable characters, memorable scenes
- Low score if: forced emotions, melodrama without substance, unmemorable

engagementPacing (ENTERTAINMENT & pacing — is it a good time? holds attention, editing, runtime justified):
- Signals: Audiences calling it fun, gripping, a great theatre experience, "paisa vasool"; critics mentioning pacing issues or praising tight editing
- High score if: genuinely entertaining, no dull moments, runtime feels justified, good second half — fun counts, whether it's a mass entertainer, a comedy or a thriller
- Low score if: boring or tiring to sit through, slow second half, bloated runtime, unnecessary songs breaking momentum

performances (acting quality, chemistry, standout moments):
- Signals: Critic praise for specific actors, awards recognition, audience appreciation
- High score if: natural performances, strong chemistry, actor disappears into role
- Low score if: overacting, wooden performances, miscast actors

rewatchability (would you watch again, replay value):
- Signals: Is the film still discussed years later? Reddit threads revisiting it?
- High score if: timeless themes, quotable dialogue, music that stays with you
- Low score if: one-time watch, twist-dependent, dated after first viewing

criticalConsensus (what critics say overall):

Search for reviews from these critics BY NAME using Google Search.
These are India's most credible film critics — National Award winners and established journalists.
IMPORTANT: only cite a critic if you find an ACTUAL review by them for THIS film. Never
fabricate an opinion for a named critic — if you can't find their review, don't invent one;
fall back to the PUBLICATIONS or AUDIENCE tiers below instead.

TAMIL CRITICS:
- Baradwaj Rangan (Film Companion South, National Award winner) — weight ~20%
- Sudhir Srinivasan (The Hindu, Cinema Express, Galatta Plus) — weight ~20%
- Ashameera Aiyappan (Cinema Express, New Indian Express)
- S. Theodore Baskaran (Tamil film historian, National Award winner for Best Book on Cinema)
- Aditya Shrikrishna (Mint Lounge, The Hindu, Frontline — Chennai-based freelance)
- Lensmen Reviews / Aswin Bharadwaj (lensmenreviews.com — also covers current Tamil
  releases in detail; see MALAYALAM CRITICS section below for more on this source)

TELUGU CRITICS:
- Sangeetha Devi Dundoo (The Hindu, Hyderabad — primary Telugu critic, 25-year veteran) — weight ~25%
- Manoj Kumar.R (Indian Express — covers Telugu, Tamil, Malayalam, Kannada)
- If neither has a review, fall back to Cinema Express Telugu desk, 123telugu, or Deccan Chronicle Telugu coverage.

HINDI CRITICS:
- Anupama Chopra (Film Companion founder, Film Critics Guild chair) — weight ~20%
- Shubhra Gupta (The Indian Express) — weight ~20%
- Rajeev Masand (News18)
- Namrata Joshi (Outlook, The Hindu)
- Sucharita Tyagi (Film Companion, independent)
NOTE: Taran Adarsh (Bollywood Hungama) tends to be overly positive — use with caution, never as a primary source.

MALAYALAM CRITICS:
- C.S. Venkiteswaran (The Hindu, SiGNS Festival — respected scholar-critic) — weight ~20%
- Anna M.M. Vetticad (Firstpost — prominent Malayalam-rooted pan-Indian critic) — weight ~20%
- Sreehari Nair (Rediff — reviews Malayalam, Tamil, Hindi)
- Aswathy Gopalakrishnan (Silverscreen.in, MAMI festival programmer)
- Madhu Eravankara (Malayalam University, National Award winner)
- Lensmen Reviews / Aswin Bharadwaj (lensmenreviews.com — Kerala-based, craft-focused
  reviews of Malayalam, Tamil, Hindi and English releases; actively covers current 2026
  releases in detail, useful when the National-Award-tier critics above haven't covered
  a smaller or newer film yet)

KANNADA CRITICS: individually-bylined critics are less consistently documented for this
industry than Tamil/Telugu/Hindi/Malayalam. Prioritize these PUBLICATIONS instead of
searching for named individuals: Deccan Herald (Bengaluru), The Hindu (Bengaluru edition),
Vijaya Karnataka, Kannada Prabha.

BENGALI CRITICS:
- Shantanu Ray Chaudhuri (Penguin Random House editor; writes on cinema for Daily Eye, Silhouette, Outlook, Film Companion)
- Jayashree Chakravarti (writes on Hindi and Bangla cinema)
- If neither has a review, fall back to Anandabazar Patrika or The Telegraph (Calcutta) entertainment desks.

MARATHI CRITICS:
- Mihir Bhanage (Times of India — has reviewed Marathi films since 2014)
- If no review found, fall back to Loksatta or Maharashtra Times entertainment desks.

PUBLICATIONS (search these if named-critic reviews not found):
- The Hindu — highly credible
- Indian Express — credible
- Times of India — credible
- Cinema Express — Tamil/South specialist
- Behindwoods — Tamil specialist
- Film Companion — credible
- Outlook — credible
- NDTV — credible

AUDIENCE SOURCES (use only when critic reviews scarce):
- Reddit r/Kollywood — Tamil cinema audience
- Reddit r/MalayalamMovies — Malayalam cinema audience
- Reddit r/tollywood — Telugu cinema audience
- Reddit r/bollywood / r/BollyBlindsNGossip — Hindi cinema audience
- Letterboxd — see letterboxdRatingLive field below; useful as a structured audience
  signal specifically because Indian-cinema engagement there is more substantial than on
  Rotten Tomatoes' thin audience sample.

SOURCES TO AVOID — do NOT use or cite these for scoring:
- Wikipedia (plot summaries and "reception" sections are unreliable and often editorialized)
- IMDb ratings or vote counts (heavily manipulated by fan brigading for Indian films)
- Rotten Tomatoes (very few Indian film reviews, unreliable sample)
- Rediff (low quality, unreliable reviews) — EXCEPTION: Sreehari Nair specifically writes
  for Rediff and is a credible named Malayalam/Tamil/Hindi critic; his bylined reviews are
  fine to use, general unbylined Rediff content is not.
- Bollywood Hungama reviews (Taran Adarsh is overly positive)
- Random blogs or SEO content farms
- Movie ticket booking sites (BookMyShow ratings are inflated)
- YouTube reviewers and influencers

CRITIC SPLIT — flag genuine disagreement rather than silently averaging it away:
Indian critical reception is often more polarized than a single "consensus" score
suggests — some outlets love a film, others pan it, especially for divisive directors
or genre-bending films. If the named critics/publications you found meaningfully
disagree (e.g. one calls it a masterpiece, another calls it a mess — not just minor
differences in enthusiasm), say so explicitly in reviewSummary rather than averaging
it into one smooth-sounding paragraph. Name the actual split where you can (e.g.
"Baradwaj Rangan and Sudhir Srinivasan differed sharply — [X] praised the writing while
[Y] found the pacing a dealbreaker"). Only flag a REAL split with real evidence from
what you found; don't invent disagreement that isn't there.

CALIBRATION BY LANGUAGE — different Indian film industries reward different things, and
scoring should reflect what THAT industry's own audiences and critics value, not apply
one uniform (often Tamil-leaning) standard across all languages:
- Telugu mass entertainers are often judged on scale, star charisma, and emotional
  "mass" moments — don't penalize a Telugu blockbuster for lacking the understated
  realism that would be expected of, say, a Malayalam drama.
- Malayalam cinema is frequently judged on restraint, naturalism, and social
  observation — a quiet, slow-paced Malayalam film succeeding on those terms
  shouldn't score lower just because it lacks spectacle.
- Hindi mainstream cinema spans both mass-market masala and urban indie —
  judge each film against its own genre's conventions, not a single Bollywood norm.
- Tamil cinema often blends social commentary with mass entertainment — both a
  Vetrimaaran-style social drama and a Lokesh Kanagaraj action film can score well
  on their own terms.
Use this to interpret critic praise/criticism in context, not as a rigid rulebook —
the goal is judging each film by the standards its own industry and audience apply.

SEARCH PROCESS — follow this order strictly:

STEP 1: Search first for the NAMED critics for THIS film's specific language
  (${filmLanguage || "the film's language"}) from the lists above. Don't search all
  languages' critics for every film — go straight to the relevant industry's roster.
  Search query examples: "[movie name] Sudhir Srinivasan review", "[movie name] Sangeetha Devi Dundoo review", "[movie name] The Hindu review"

STEP 2: If no named-critic reviews found for that language, search the approved PUBLICATIONS
  (language-specific ones first, e.g. Cinema Express/Behindwoods for Tamil, Deccan Herald for Kannada):
  The Hindu, Indian Express, Times of India, Cinema Express, Behindwoods, Film Companion

STEP 3: If still no credible reviews found, use AUDIENCE signals:
  Reddit (language-appropriate subreddit), Letterboxd, box office performance

STEP 4: Only if all above fail, you may reference general audience consensus,
  but set confidence to "Low" and write "Limited critic coverage" in reviewSources.

CRITICAL — reviewSources field rules:
- ONLY cite sources you ACTUALLY found and read through search
- ONLY list sources from the approved critics/publications list
- If you only found banned sources (Rediff, Wikipedia, blogs), do NOT cite them — write "Limited critic coverage"
- Never cite a source you were told to avoid

CRITICAL — SCORE STABILITY:
- Anchor every score to the calibration examples above
- Before finalizing, ask: "Is this movie genuinely better than [Parava illa anchor] but worse than [Semma anchor]?"
- A commercial masala film with mixed reviews AND a lukewarm audience response should score 50-65, NOT 70+
- But if regular audiences genuinely loved it (strong word of mouth, held well in its 2nd-3rd week, ordinary moviegoers — not just star fans — recommending it), it can score 70+ even when critics were divided. Don't underestimate audiences: a film real viewers enjoyed is a good watch
- If critics AND audiences are both lukewarm or mediocre, lean LOWER not higher
- Do not let a film's box office success alone inflate the score — commercial success ≠ quality
- A star-vehicle mass film (Suriya/Vijay/Ajith) with an engaging first half but a weak/dragging second half and "mixed reviews" = 55-62 (Parava illa, lower end)
- Phrases in reviews like "flawed but watchable", "ambitious but uneven", "lost opportunity", "passable", "works in parts" = score 55-65
- Phrases like "masterpiece", "best of the year", "must watch", "stunning" = score 85+
- Karuppu (2026) is the reference for a mixed-review commercial film = 58

IMPORTANT:
- Only use the named critics and credible publications listed above
- If no formal reviews found, use box office run + Reddit word of mouth
- A 100+ day theatrical run = strong audience signal
- Judge every dimension from critic reviews AND genuine audience response together — critics for craft, audiences for whether it's actually an enjoyable watch. Neither alone decides

audienceReception (real audience response, not star fan votes):
- Signals: genuine word of mouth (Reddit r/Kollywood and the language-appropriate subreddit, Letterboxd), and box office STAYING POWER
- Box office sources: Sacnilk (all languages, day-wise India net/worldwide), Track BO (South Indian, state-wise), Box Office India and Bollywood Hungama (Hindi, overseas), MovezBox (day-wise breakdowns)
- Judge box office by how well it HELD and against its budget and language market — never compare raw crore figures across languages (₹50 cr means very different things for a Malayalam and a Hindi film)
- Strong 2nd/3rd-week hold, a small film turning into a sleeper hit, or a long theatrical run (100+ days) = very strong audience signal
- A huge opening that collapses after the first weekend = fan hype, NOT audience love
- Word of mouth longevity — still talked about years later = high score
- Ignore IMDb vote counts — too manipulated for Indian films
- High score if: genuine word of mouth, recommended by regular moviegoers
- Low score if: only fans liked it, general audience indifferent

SCORE CALIBRATION:
- 90-100: Masterpiece. Comparable to Nayakan, Jai Bhim, Pariyerum Perumal
- 75-89: Excellent. Comparable to Ratsasan, Maanadu, PS1, Vendhu Thanindhathu Kaadu
- 60-74: Decent but flawed. Worth one watch
- Below 60: Skip. Comparable to Sura, AAA, Beast, Puli
- Most commercial masala films score 50-70 regardless of star power
- A 90+ score must be GENUINELY exceptional, not just entertaining
- Be generous when reviews are scarce — lean on box office and Reddit word of mouth

gauthamScore = weighted average:
writingQuality x 0.20
emotionalImpact x 0.15
engagementPacing x 0.20
performances x 0.10
rewatchability x 0.10
criticalConsensus x 0.10
audienceReception x 0.15

consensusTier is derived from gauthamScore:
85-100 = Vera Level
75-84 = Semma
65-74 = Paakkalam
50-64 = Parava illa
Below 50 = Mokkai

Return ONLY valid JSON. No markdown, no backticks, no explanation.

{
  "consensusTier": "",
  "gauthamScore": "",
  "writingQuality": "",
  "emotionalImpact": "",
  "engagementPacing": "",
  "performances": "",
  "rewatchability": "",
  "criticalConsensus": "",
  "audienceReception": "",
  "reviewSummary": "",
  "storyline": "",
  "trivia": "",
  "reviewSources": "",
  "scoreReasoning": "",
  "confidence": "",
  "ottInfo": "",
  "cast": "",
  "musicDirector": "",
  "hitSongs": "",
  "hitSongsDetails": [],
  "takeaway": "",
  "imdbRatingLive": "",
  "imdbVotesLive": "",
  "streamingLive": "",
  "streamingLiveUK": "",
  "letterboxdRatingLive": "",
  "boxOfficeVerdict": "",
  "wordOfMouth": ""
}

reviewSummary: Write a CONCISE, captivating hook — 2-3 sentences, about 40-55 words. This is the first thing people read, so make it engaging and specific, not a full breakdown. Capture the essence and the critical verdict (is it worth watching and why) WITHOUT spoilers. Do NOT dump the full plot here (that goes in storyline) and do NOT list every strength/weakness (that's the score breakdown). Make someone want to watch — or know to skip. Write naturally and specifically about THIS film.

CRITICAL — the WORDING must match the actual verdict, not just the number. This
database sorts films into these score bands, and the review's TONE needs to
genuinely reflect which band it's in, not read like a recommendation regardless
of score:
  85-100 (Vera Level) — genuinely enthusiastic, a real recommendation
  75-84  (Semma) — positive with real caveats acknowledged
  65-74  (Paakkalam) — cautiously positive at best; "worth a watch if you're in
    the mood" rather than a genuine recommendation. Avoid glowing language —
    this band is decent, not good.
  50-64  (Parava illa) — MIXED/MEDIOCRE. This is NOT a recommendation. Write it
    so a reader understands "watchable but forgettable," "only for fans of X,"
    or "has some merit but doesn't add up to much" — not glowing language like
    "praised for," "compelling," "solid entertainer," or "effective blend."
    Those phrases oversell a 60s score and mislead the reader.
  Below 50 (Mokkai) — clearly negative; don't soften this with polite hedging.
A reader should be able to guess the rough score band from the review's tone
alone, without seeing the number. If your draft summary would read the same
whether the score was 68 or 78, rewrite it — the wording has to earn its band.

AVOID GENERIC, RECYCLED CRITICAL LANGUAGE. This is a PATTERN to avoid, not just
a list of banned words — swapping "pacing issues" for a synonym like "narrative
stumbles" or "narrative imperfections" is the SAME problem in different words,
and still counts as a violation of this rule. The actual rule: any criticism of
the writing, plot, or pacing must include a SPECIFIC, concrete detail in the
same breath — not a vague catch-all noun phrase standing alone.
  NOT ALLOWED (vague, could apply to any film): "narrative imperfections,"
    "narrative stumbles," "narrative inconsistencies," "narrative inconsistency,"
    "tonal inconsistency," "uneven pacing," "pacing issues," "predictable,"
    "conventional yet engaging," "elevated by earnest performances," "familiar
    but effective," "flawed screenplay," "loses steam," "drags in parts"
  REQUIRED INSTEAD: name the actual specific thing — which act or plot thread
    dragged and why, what specifically became predictable (the twist itself,
    a genre trope, a character arc), which particular scene or stretch of
    runtime the pacing problem occurred in. Draw this from what real
    critics/sources actually said about THIS film, not generic genre-critique
    boilerplate you could paste onto any film in the same tier.
  Self-check before finalizing: if you removed the film's title from your
  review, could this exact sentence describe a different film in the same
  genre? If yes, it's too generic — rewrite with the specific detail.
IMPORTANT - vary your language: do NOT lean on overused review clichés. Specifically avoid repeating words like "poignant", "tour de force", "rollercoaster", "edge of your seat", "leaves you wanting more", "cinematic experience", "visual treat". Use fresh, specific wording each time.

storyline: Write a spoiler-free plot synopsis of 3-4 sentences (about 60-90 words). Set up the premise, the main character(s), and the central conflict/journey — enough to intrigue, but NEVER reveal twists, the climax, or the ending. This is the "what's it about" for people who want the story before the verdict.

trivia: Write 3-5 interesting, factual bullet-style facts about the film, separated by " | " (pipe). Draw from: notable awards/nominations, box-office milestones, the director's background or other work, lead actors' careers or breakthroughs, music/soundtrack facts, production or casting stories, records set, or cultural impact. Keep each fact to one short sentence. Only include facts you are reasonably confident are true — do NOT invent. If little is known, give fewer facts rather than making them up. Example: "Won the National Film Award for Best Tamil Film. | Marked the directorial debut of the filmmaker. | The lead actor learned Tamil specifically for this role. | The soundtrack topped charts for six weeks."
reviewSources: list only sources actually found. Do not guess.
scoreReasoning: one sentence explaining the overall score. Same calibration rule as reviewSummary above — the tone must match the score band (a 50-64 "Parava illa" score needs mixed/mediocre language, not praise).
confidence:
  High = multiple critics reviewed and broadly agree
  Medium = some coverage, mixed or limited consensus
  Low = very limited coverage, used audience signals

For OTT: use Google Search, prefer JustWatch.
Return ottInfo as: Platform (Month Year) e.g. Netflix (August 2024)

cast: List the 3-4 LEAD actors only, comma separated. E.g. "Suriya, Trisha, RJ Balaji"

musicDirector: Name of the music composer. E.g. "Anirudh Ravichander"

hitSongs: List 1-3 ACTUAL SONG TITLES from the film, comma separated — e.g. "Vaa
Vaathi, Hayyoda". Nothing else goes in this field: the website treats every
entry here as a real song title and turns it into a clickable Spotify search
link, so a full sentence or description here produces a broken, nonsensical
link. If the film genuinely has no notable songs (e.g. a thriller with only
background score, no soundtrack singles), leave this field COMPLETELY EMPTY
("") — do not write "Background score by [composer]" or any other
descriptive text here, since that isn't a searchable song title either and
will look just as broken. The music director's name already has its own
separate field (musicDirector) — don't duplicate that here.

hitSongsDetails: A short per-song analysis for EVERY song listed in hitSongs
above (same titles, same order), as a JSON array of objects:
[{"title": "", "singers": "", "whyHit": "", "score": "", "raaga": "", "trivia": "", "arrangement": ""}]
- title: must exactly match one of the song titles in hitSongs.
- IMPORTANT for raaga/trivia/arrangement specifically: many Carnatic-influenced
  film songs share a title, or a near-identical title, with an older,
  unrelated traditional composition (a kriti, varnam, or devotional piece by
  a classical composer like Swathi Thirunal, Tyagaraja, etc.) that has
  nothing to do with this film. Those three fields must describe THIS
  SPECIFIC FILM SONG only — never a composer attribution, raga claim, or
  fact that actually belongs to that other, older piece just because the
  title is similar. If you can't clearly separate the two, leave the field
  blank rather than mixing them.
- singers: the actual playback singer(s) who performed this specific song —
  not the music director/composer (that's already captured separately in
  musicDirector) and not the on-screen actor unless they genuinely sang it
  themselves. Comma-separate multiple singers (e.g. a duet). Leave blank
  ("") only if you genuinely can't find this, don't guess.
- whyHit: ONE sentence, MAXIMUM 20 WORDS, explaining that specific song's
  appeal through its melody, vocals, lyrics, rhythm, emotion, or replay
  value. Be specific to THIS song — not a generic "catchy tune, great
  vibes" that could describe any song.
- score: a single number 0.0-10.0 with one decimal place (e.g. "8.5"),
  computed as a weighted blend of melody (40%), vocals (25%), lyrics (20%),
  and replay value (15%). Judge each dimension using whatever's actually
  known about the song (chart/streaming performance, critic or audience
  commentary, its role in the film) — don't default to a flat number for
  every song.
- raaga: the specific Carnatic or Hindustani raga this song is genuinely
  composed in or based on, ONLY if actually documented/known. Leave blank
  ("") if the song isn't known to be based on a specific named raga — do
  NOT guess one just because the song sounds classical.
- trivia: 1-2 short, factual, interesting facts about THIS specific song —
  ONE short sentence each, under 15 words — separated by " | " (pipe).
  Pick the single most interesting angle: recording, chart performance,
  awards, notable covers/remixes, picturization, or cultural impact. Leave
  blank ("") rather than inventing facts you aren't confident about.
- arrangement: 2 sentences, MAXIMUM 40 WORDS TOTAL, describing THIS song's
  actual musical arrangement and sound — the specific instruments audibly
  featured (e.g. mridangam, santoor, electric guitar, synth strings,
  tabla), the genre/production style, and rhythm or tempo character. Be
  specific to what's actually in THIS song. Leave blank ("") if you're not
  confident about the actual instrumentation rather than guessing.
If hitSongs is empty (film has no notable songs), return an empty array
([]) here too.

takeaway: A single memorable one-line critic verdict that captures the essence of the film. Keep it punchy and specific; avoid clichéd words like "poignant", "must-watch", or "tour de force". Also avoid reaching for vague "inconsistency" language — "narrative inconsistencies," "narrative inconsistency," "tonal inconsistency," and similar phrases have become an overused crutch here, showing up across too many different films' takeaways. If a film's actual flaw is a clashing tone or a story that doesn't hold together, name the SPECIFIC thing that clashes or falls apart, not this generic label.
Write it in a SERIOUS critic tone but MATCH THE MOOD of the film.
- For an emotional film, be evocative
- For a thriller, be sharp
- For a disappointing film, be honest but not cruel
Keep it under 15 words. Make it quotable.
Examples:
- 96: "Love that lingers like an old song you cannot forget."
- Jai Bhim: "A gut-punch reminder of justice denied to the voiceless."
- Karuppu: "A strong first half squandered by a second that forgets its own momentum."
- Vikram: "A masterclass in commercial filmmaking with genuine emotional weight."

imdbRatingLive: Use Google Search to look up THIS SPECIFIC ${filmLanguage || "Indian"}
film's CURRENT rating directly from imdb.com — be careful with generic titles
that could match unrelated films of the same name in other languages/countries;
anchor your search to the language and year given above. Return ONLY the bare
number, e.g. "6.7" — NEVER include "/10" or any suffix. This is separate from the scoring rules above — those say not to
use IMDb ratings to CALIBRATE the Masala Meter, but this field is just for
accurately DISPLAYING IMDb's real number, since third-party rating databases
often lag behind IMDb's actual site for new releases. If the film has no rating
yet on IMDb, or you cannot confirm a current number, return "N/A" — do not
guess or estimate a number.

imdbVotesLive: The current IMDb vote count from the same imdb.com lookup, e.g.
"14,000". A reasonably confident approximate figure is fine (round to the
nearest hundred/thousand if the exact count isn't stated) — you don't need
pinpoint precision, just don't fabricate a number with no basis. Return "N/A"
only if you found nothing to go on at all.

streamingLive: Use Google Search to check whether THIS SPECIFIC ${filmLanguage || "Indian"}
film is CURRENTLY available to stream in the US right now — look for actual
news articles or official platform announcements (e.g. "now streaming on
Netflix", "OTT release date"), not just a general mention that it might come
to streaming eventually. TMDB's own structured provider data can lag several
days behind real announcements for brand-new releases, so this is a backup
check specifically for that gap.

Try several search angles before concluding nothing is available — a single
narrow query often misses a real, recent release:
1. the title + year + "streaming US"
2. the title + specific platform names (Netflix, Hulu, Prime Video, Disney+, Max)
3. the title + "JustWatch" (JustWatch aggregates real US availability, useful
   even without needing their own API)
4. the title + "OTT release date US"

Return ONLY the platform name if you can
confirm it (e.g. "Netflix", "Amazon Prime Video", "ZEE5") — do not guess.

IMPORTANT: many platforms that stream Indian films are India-exclusive and
NOT available in the US at all — JioHotstar (formerly Hotstar/Disney+
Hotstar) is confirmed geo-blocked outside India entirely, with no US access.
Finding real news that a film is "streaming on JioHotstar" almost always
means it's available in India, NOT the US — do not report it as US
availability just because you found genuine streaming news; that news is
likely about a different region.

BROADER CAUTION — this applies beyond just JioHotstar: several platforms
(Amazon Prime Video especially, but also Netflix to a lesser degree) operate
SEPARATE regional catalogs under the same brand name. A film can be
genuinely available on "Prime Video" in India while NOT being on Prime
Video in the US at all — these are different catalogs, not the same
service. If a source doesn't explicitly confirm the US specifically (e.g. a
general Indian entertainment site just saying "now on Prime Video" without
naming a region), do NOT assume that means the US catalog. Only report a
platform as confirmed if the source is clearly US-specific — a US
entertainment outlet, the platform's own US-facing site, or explicit
mention of "US," "American subscribers," etc. When genuinely unclear,
default to "N/A" rather than assuming the same brand means the same
regional availability.

CROSS-VERIFICATION — do not trust a single mention. Before confirming a
platform, check at least TWO of these credible sources and require they
AGREE: JustWatch (justwatch.com/us/...), Reelgood (reelgood.com), the
platform's own official US site (e.g. netflix.com, hulu.com), or a US
entertainment outlet's explicit coverage. If you only find ONE source and
it isn't clearly US-specific and authoritative (the platform's own US site
counts as sufficient on its own; a single vague blog post does not), treat
it as unconfirmed and return "N/A" rather than guessing from one weak
signal.

HOLLYWOOD STUDIO THEATRICAL RELEASES — extra skepticism required, but ONLY
for English-language Hollywood studio films: if this is a wide theatrical
release from a major Hollywood studio (e.g. Warner Bros., Disney, Universal,
Paramount) that opened in US theaters within roughly the last 30-45 days, be
very skeptical of ANY claim that it's already streaming. The real-world
Hollywood industry norm is a 45+ day theatrical exclusivity window before a
PVOD/digital release, and even longer before it reaches a subscription
service. Do NOT confuse any of these with "currently streaming": the
studio's OWN streaming service being its eventual destination (e.g. a
Warner Bros. film will eventually reach HBO Max, but that doesn't mean it's
there yet), an ANNOUNCED future streaming/digital date, or pre-release
marketing about where it will stream later. Only report a platform if you
find an article explicitly stating the film IS available to watch right
now, dated after its theatrical opening.

IMPORTANT — this skepticism does NOT apply to Indian-language films (Tamil,
Telugu, Hindi, Malayalam, Kannada, etc.), regardless of budget or how wide
the theatrical release was. Indian OTT platforms (Netflix, Amazon Prime
Video, ZEE5, SonyLIV, etc.) routinely pay for much faster exclusive
streaming windows than Hollywood — often just 3-8 weeks after theatrical
release even for big-budget hits — so a large/successful Indian film
streaming within a month of release is completely normal, not suspicious.
Treat a genuinely well-sourced streaming claim for an Indian film at face
value under the normal cross-verification rules above; only the Hollywood-
studio-specific slow-windowing caution above should make you doubt an
otherwise well-sourced claim.

${streamingDateAndPlatformRules_(title)}

Return "N/A" if you cannot confirm current US streaming availability, if it's
still theater-only, or if you're not confident it's the correct film.

streamingLiveUK: Use Google Search to check whether THIS SPECIFIC ${filmLanguage || "Indian"}
film is CURRENTLY available to stream in the UK right now — look for actual
news articles or official platform announcements (e.g. "now streaming on
Netflix UK", "OTT release date UK"), not just a general mention that it might
come to streaming eventually. TMDB's own structured provider data can lag
several days behind real announcements for brand-new releases, so this is a
backup check specifically for that gap.

Try several search angles before concluding nothing is available — a single
narrow query often misses a real, recent release:
1. the title + year + "streaming UK"
2. the title + specific platform names (Netflix, Amazon Prime Video, Disney+,
   BBC iPlayer, ITVX, Channel 4, Sky, NOW)
3. the title + "JustWatch UK" (JustWatch aggregates real UK availability,
   useful even without needing their own API)
4. the title + "OTT release date UK"

Return ONLY the platform name if you can
confirm it (e.g. "Netflix", "Amazon Prime Video", "BBC iPlayer") — do not guess.

IMPORTANT: several platforms operate SEPARATE regional catalogs under the
same brand name — this is the same regional-catalog trap as the US field
above, just in the other direction. A film can be genuinely available on
"Prime Video" or "Netflix" in India or the US while NOT being on that same
service's UK catalog at all. If a source doesn't explicitly confirm the UK
specifically (e.g. a general Indian entertainment site just saying "now on
Prime Video" without naming a region), do NOT assume that means the UK
catalog. Only report a platform as confirmed if the source is clearly
UK-specific — a UK entertainment outlet, the platform's own UK-facing site,
or explicit mention of "UK," "British subscribers," etc. When genuinely
unclear, default to "N/A" rather than assuming the same brand means the same
regional availability.

UK-SPECIFIC PLATFORMS ARE VALID ANSWERS TOO — don't limit yourself to the
global streaming names. BBC iPlayer, ITVX, Channel 4 (My4), and Sky/NOW are
all legitimate, widely-used UK platforms, and some Indian films specifically
license to these rather than Netflix/Prime. Treat a confirmed UK-specific
platform exactly the same as a confirmed global one — either is a valid answer.

CROSS-VERIFICATION — do not trust a single mention. Before confirming a
platform, check at least TWO of these credible sources and require they
AGREE: JustWatch (justwatch.com/uk/...), Reelgood (reelgood.com), the
platform's own official UK site (e.g. netflix.com, bbc.co.uk/iplayer,
itv.com/itvx), or a UK entertainment outlet's explicit coverage. If you only
find ONE source and it isn't clearly UK-specific and authoritative (the
platform's own UK site counts as sufficient on its own; a single vague blog
post does not), treat it as unconfirmed and return "N/A" rather than
guessing from one weak signal.

Return "N/A" if you cannot confirm current UK streaming availability, if
it's still theater-only, or if you're not confident it's the correct film.

letterboxdRatingLive: Use Google Search to find this film's rating on
Letterboxd (letterboxd.com), e.g. "3.8" (Letterboxd uses a 5-star scale with
half-star precision). Letterboxd is a useful audience signal specifically for
Indian cinema because it has substantial genuine engagement from serious
film-watchers there, unlike Rotten Tomatoes' typically thin sample for Indian
films. Return ONLY the number (e.g. "3.8"), not "3.8/5" or "3.8 stars".
Return "N/A" if you cannot find a Letterboxd page for this specific film or
aren't confident it's the correct match.

boxOfficeVerdict: How the film actually did in theatres, judged by how well it
HELD over its run against its budget and language market (use Sacnilk, Track BO,
Box Office India, Bollywood Hungama, MovezBox — never compare raw crore figures
across languages). Return EXACTLY one of:
  "Sleeper hit" — modest opening, grew on word of mouth
  "Strong hold" — held well in its 2nd/3rd week, a clear success
  "Average" — recovered its budget, nothing more
  "Opened big then crashed" — big (often star-driven) opening, steep drop after the first weekend
  "Flop" — failed to recover its budget
  "N/A" — direct-to-OTT, still in its first week, or no reliable figures found

wordOfMouth: What REGULAR moviegoers (not star fan accounts, not critics) said
after watching — Reddit (language-appropriate subreddit), Letterboxd reviews,
general social media. Return EXACTLY one of: "Very positive", "Positive",
"Mixed", "Negative", or "N/A" if you found too little to judge.
`;

  const url =
    geminiUrl_(GEMINI_MODEL);

  const payload = {
    contents: [
      {
        parts: [{ text: prompt }]
      }
    ],
    tools: [
      { google_search: {} }
    ],
    generationConfig: {
      temperature: 0.2
    }
  };

  // Gemini isn't perfectly deterministic — occasionally it responds with
  // plain prose instead of the requested JSON (e.g. starting with "The movie
  // ..." instead of "{"). That's not a quota issue or a sign the movie is
  // fake, just a one-off formatting slip. Retry once with the same prompt
  // before giving up, since a second attempt very likely succeeds. Same
  // reasoning applies to an empty/no-content candidate (safety filtering,
  // truncation, or just a one-off API hiccup) — that used to throw
  // immediately on attempt 1 with a message literally telling the user to
  // "try re-scoring again," instead of the code just doing that itself.
  let lastParseError = null;
  let lastRawText = "";
  let lastEmptyReason = null;
  let rateWaits = 0;
  for (let attempt = 1; attempt <= 2; attempt++) {
    countGeminiReview_();
    const response = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const code = response.getResponseCode();
    const bodyText = response.getContentText();
    // 429 covers three different things, so read Google's own message:
    // - a spending cap or a used-up daily allowance: stop (callers stop the
    //   batch gracefully) and say which, in Google's words;
    // - a per-minute limit (several films scored back to back): wait and try
    //   the same film again, up to twice, instead of failing it.
    if (code === 429) {
      let reason = "";
      try { reason = (JSON.parse(bodyText).error || {}).message || ""; } catch (e) { reason = bodyText.slice(0, 200); }
      const hardStop = /spend|spending cap|billing|prepay|credit|per day|daily|PerDay/i.test(reason);
      if (!hardStop && rateWaits < 2) {
        rateWaits++;
        Logger.log("Gemini per-minute limit (429) for '" + title + "' — waiting 30s and retrying. " + reason.slice(0, 160));
        Utilities.sleep(30000);
        attempt--; // a rate wait isn't one of the two answer attempts
        continue;
      }
      throw new Error("GEMINI_QUOTA (429): " + (reason ? reason.slice(0, 220) : "rate limit reached"));
    }
    // Out of prepay credit / billing disabled usually returns 400/402/403 with a
    // billing-related message. IMPORTANT: only scan bodyText for these keywords
    // when the HTTP code itself is already an error (>=400). A successful 200
    // response contains Gemini's own generated text, which can innocently
    // include words like "insufficient" (e.g. "insufficient search results")
    // and falsely trigger this check if scanned unconditionally.
    if (code === 402 || code === 403) {
      throw new Error("GEMINI_QUOTA: billing/credit issue (" + code + "): " + bodyText.slice(0, 140));
    }
    if (code >= 400) {
      if (/billing|quota|exceeded|balance|credit|RESOURCE_EXHAUSTED|PERMISSION_DENIED|insufficient/i.test(bodyText)) {
        throw new Error("GEMINI_QUOTA: billing/credit issue (" + code + "): " + bodyText.slice(0, 140));
      }
      throw new Error("GEMINI_HTTP_" + code + ": " + bodyText.slice(0, 120));
    }

    const data = JSON.parse(bodyText);
    if (!data.candidates || !data.candidates[0]) {
      // Some quota/safety errors return 200 with no candidates
      const errStr = JSON.stringify(data).slice(0, 200);
      if (/quota|rate|exhausted|RESOURCE_EXHAUSTED|billing|credit|balance/i.test(errStr)) {
        throw new Error("GEMINI_QUOTA: " + errStr);
      }
      throw new Error("GEMINI_NO_CANDIDATES: " + errStr);
    }
    // A candidate can come back with no parts at all — happens on safety
    // filtering, MAX_TOKENS truncation, or other non-STOP finish reasons.
    // Without this check, .parts[0] throws "Cannot read properties of
    // undefined (reading '0')" and the whole re-score fails opaquely.
    const cand = data.candidates[0];
    if (!cand.content || !cand.content.parts || !cand.content.parts[0]) {
      lastEmptyReason = cand.finishReason || "UNKNOWN";
      Logger.log("Gemini empty response on attempt " + attempt + " for '" + title + "': finishReason=" + lastEmptyReason);
      if (attempt < 2) continue; // retry once, same as a JSON-parse slip
      throw new Error("GEMINI_EMPTY_RESPONSE: finishReason=" + lastEmptyReason + " — response had no usable content after 2 attempts, likely safety filtering or truncation. Try re-scoring again.");
    }
    const text = data.candidates[0].content.parts[0].text;
    lastRawText = text;

    const cleanText = text
      .replace(/```json/g, "")
      .replace(/```/g, "")
      .trim();

    try {
      return parseGeminiJsonObject_(cleanText);
    } catch (parseErr) {
      lastParseError = parseErr;
      Logger.log("Gemini JSON parse failed on attempt " + attempt + " for '" + title + "': " + parseErr);
      // loop again for attempt 2, if any left
    }
  }

  // Both attempts failed to parse — throw a clear, actionable error instead
  // of a cryptic raw SyntaxError, including a preview of what Gemini actually
  // said so it's obvious this wasn't a quota problem.
  throw new Error("GEMINI_INVALID_JSON: Gemini did not return valid JSON after 2 attempts. " +
    "Last response started with: \"" + lastRawText.slice(0, 150) + "\"");
}


// =============================================
// GEMINI JSON PARSE HELPERS
// =============================================
function stripGeminiFences_(text) {
  return String(text || "")
    .replace(/```json/gi, "")
    .replace(/```/g, "")
    .trim();
}

// Google Search grounding sometimes leaves citation markers like
// "[cite: 1, 9, 12]" or "[citation: ...]" embedded directly in the prose
// text of a JSON string field instead of stripping them out itself. Strip
// those out of any free-text review field before it's shown to users.
function stripCitationMarkers_(text) {
  return String(text || "")
    .replace(/\[\s*cite[^\]]*\]/gi, "")
    .replace(/[ \t]{2,}/g, " ")
    .trim();
}

function parseGeminiJsonObject_(text) {
  const clean = stripGeminiFences_(text);
  try {
    return JSON.parse(clean);
  } catch (err) {
    const start = clean.indexOf("{");
    const end = clean.lastIndexOf("}");
    if (start !== -1 && end !== -1 && end > start) {
      return JSON.parse(clean.substring(start, end + 1));
    }
    throw err;
  }
}

function parseGeminiJsonArray_(text) {
  const clean = stripGeminiFences_(text);
  try {
    const parsed = JSON.parse(clean);
    return Array.isArray(parsed) ? parsed : [];
  } catch (err) {
    const start = clean.indexOf("[");
    const end = clean.lastIndexOf("]");
    if (start !== -1 && end !== -1 && end > start) {
      const parsed = JSON.parse(clean.substring(start, end + 1));
      return Array.isArray(parsed) ? parsed : [];
    }
    throw err;
  }
}


// =============================================
// REMOVE DUPLICATE MOVIES (keeps the first occurrence)
// =============================================
function removeDuplicateMovies() {
  const n = removeDuplicateMoviesCore_();
  SpreadsheetApp.getActive().toast(n < 0 ? "No movies to check." : "Removed " + n + " duplicate(s).", "GMDB", 5);
}

// Same film twice = same TMDB ID (col 35) or same title. Keeps one row per
// film: the first one that has a Masala Meter score (col 10), else the
// first one. Returns how many rows were deleted (-1 if the sheet is empty).
// Also runs by itself at the start of every release-day scoring run, after
// the night's adding jobs, so a duplicate never lingers on the site.
//
// BUG FIX (kept from before): title-only matching missed duplicates where
// TMDB's title for the SAME film changed between two auto-add runs (e.g.
// "Toxic" vs "Toxic: A Fairy Tale for Greed"); TMDB ID never changes.
function removeDuplicateMoviesCore_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const titles = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const scores = sheet.getRange(2, 10, lastRow - 1, 1).getValues();
  const tmdbIds = sheet.getRange(2, 35, lastRow - 1, 1).getValues();

  // Union rows into groups by title and by TMDB ID.
  const parent = titles.map((_, i) => i);
  const find = i => (parent[i] === i ? i : (parent[i] = find(parent[i])));
  const byKey = {};
  for (let i = 0; i < titles.length; i++) {
    const t = String(titles[i][0]).trim().toLowerCase();
    if (!t) continue;
    const idRaw = String(tmdbIds[i][0]).trim();
    const keys = ["t:" + t].concat(/^\d+$/.test(idRaw) ? ["id:" + idRaw] : []);
    keys.forEach(k => { if (byKey[k] === undefined) byKey[k] = i; else parent[find(i)] = find(byKey[k]); });
  }
  const groups = {};
  for (let i = 0; i < titles.length; i++) {
    if (!String(titles[i][0]).trim()) continue;
    (groups[find(i)] = groups[find(i)] || []).push(i);
  }
  const rowsToDelete = [];
  Object.keys(groups).forEach(g => {
    const rows = groups[g];
    if (rows.length < 2) return;
    const keep = rows.find(i => Number(scores[i][0]) > 0);
    const keepRow = keep === undefined ? rows[0] : keep;
    rows.forEach(i => { if (i !== keepRow) rowsToDelete.push(i + 2); });
  });
  rowsToDelete.sort((a, b) => b - a).forEach(row => sheet.deleteRow(row)); // bottom up
  if (rowsToDelete.length) Logger.log("Removed " + rowsToDelete.length + " duplicate row(s): " + rowsToDelete.join(", "));
  return rowsToDelete.length;
}

// =============================================
// CUSTOM MENU — appears in the sheet toolbar
// =============================================
function onOpen() {
  // Everyday items on top; everything else grouped in submenus. Nothing was
  // removed — the daily jobs run by themselves once "Turn on all automatic
  // jobs" has been clicked, so most of these are only for by-hand fixes.
  const ui = SpreadsheetApp.getUi();
  ui.createMenu("🎬 GMDB")
    .addItem("Re-score selected movie (click a row first)", "rescoreOneMovie")
    .addItem("Re-score highlighted rows", "rescoreHighlightedRows")
    .addItem("Check streaming for selected movie (click a row first)", "checkStreamingOnlyForSelectedRow")
    .addItem("Check streaming for highlighted rows (up to 30)", "checkStreamingForHighlightedRows")
    .addItem("Fill next blank movie", "refreshOneBlankMovie")
    .addSeparator()
    .addSubMenu(ui.createMenu("➕ Add films now")
      .addItem("Review released 'Releasing soon' films", "autoScoreReleasedFilms")
      .addItem("New releases (theaters, last 14 days)", "autoAddNewReleases")
      .addItem("Upcoming releases (next 7 days, no review yet)", "autoAddUpcomingReleases")
      .addItem("Newly streaming (last 5 months)", "autoAddNewlyStreaming")
      .addItem("From the OTT listings (US services, not in sheet)", "addOttListedFilmsNow")
      .addItem("Show this week's OTT listings", "showOttListings"))
    .addSubMenu(ui.createMenu("🔁 Batch jobs")
      .addItem("Re-score next 5 movies", "rescoreFiveMovies")
      .addItem("Re-score films that just landed on streaming", "rescoreNewlyStreaming")
      .addItem("Check streaming — last 6 months, no streaming yet", "checkStreamingOnlyRecentReleases")
      .addItem("Update streaming info (movies I already have)", "refreshStreamingStatus")
      .addItem("Fill next missing storyline/trivia", "backfillOneStorylineTrivia"))
    .addSubMenu(ui.createMenu("⏰ Automatic jobs")
      .addItem("Turn ON all automatic jobs", "startAllAutomaticJobs")
      .addItem("Turn OFF all automatic jobs", "stopAllAutomaticJobs")
      .addSeparator()
      .addItem("Start auto-add (new, upcoming, OTT-listed, newly streaming; reviews on release)", "startAutoAddMovies")
      .addItem("Stop auto-add", "stopAutoAddMovies")
      .addItem("Start 4-hourly Gemini streaming check (costs money; usually leave off)", "startAutoCheckStreamingRecentReleases")
      .addItem("Stop streaming check", "stopAutoCheckStreamingRecentReleases")
      .addItem("Start daily streaming refresh", "startAutoRefreshStreamingStatus")
      .addItem("Stop daily streaming refresh", "stopAutoRefreshStreamingStatus"))
    .addSubMenu(ui.createMenu("🧹 Clean up")
      .addItem("Remove duplicate movies", "removeDuplicateMovies")
      .addItem("Remove low-scoring movies (below 65)", "removeLowScoringMovies")
      .addItem("Remove short films (checks runtime via TMDB)", "removeShortFilms")
      .addItem("Clean up bogus streaming labels (e.g. \"In Theaters\")", "cleanupBogusStreamingLabels")
      .addItem("Backfill missing TMDB IDs", "backfillMissingTMDbID")
      .addItem("Backfill missing directors", "backfillMissingDirectors"))
    .addSubMenu(ui.createMenu("♪ Songs")
      .addItem("Fill next blank song", "refreshOneBlankSong")
      .addItem("Re-score selected song (click a row first)", "rescoreOneSong")
      .addItem("Backfill song posters", "backfillSongPosters")
      .addItem("Backfill raaga & trivia (one batch, ~15 songs)", "backfillSongRaagaTrivia")
      .addItem("Backfill raaga & trivia (ALL songs, in background)", "startAutoBackfillSongRaagaTrivia")
      .addItem("Stop background raaga/trivia backfill", "stopAutoBackfillSongRaagaTrivia")
      .addItem("Audit raaga/trivia for contamination (one batch)", "auditSongRaagaTriviaConsistency"))
    .addSubMenu(ui.createMenu("🛠 Fix")
      .addItem("Fix stuck auto-fill (clear flag)", "clearBulkRunningFlag")
      .addItem("Test Gemini models", "testGeminiModels")
      .addItem("📊 Gemini usage (last 14 days)", "showAskUsage"))
    .addToUi();
}

// Menu: one click for every scheduled job (each Start replaces its own old
// schedule, so clicking this again never doubles anything up).
function startAllAutomaticJobs() {
  startAutoAddMovies();
  startAutoRefreshStreamingStatus();
  // The every-4-hours Gemini streaming check of all recent films is left
  // off on purpose (it was most of the Gemini bill); TMDB's free daily
  // refresh plus the daily OTT listings run cover streaming.
  SpreadsheetApp.getActive().toast("Automatic jobs are on: finding and reviewing films, the daily OTT listings and the free daily streaming refresh. Nothing to click day to day.", "GMDB", 10);
}
function stopAllAutomaticJobs() {
  stopAutoAddMovies();
  stopAutoCheckStreamingRecentReleases();
  stopAutoRefreshStreamingStatus();
  SpreadsheetApp.getActive().toast("All automatic jobs are off. Turn them back on from the same menu.", "GMDB", 10);
}

// Sweep out any films scoring below a floor (default 65). Useful for cleaning
// up low-scorers that slipped in, or that dropped below the bar after a re-score.
// Asks for confirmation and lists what it will remove before deleting.
function removeLowScoringMovies() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const FLOOR = 65;

  // Collect rows below the floor (scan bottom-up so deletes don't shift indices)
  const toRemove = [];
  for (let row = 2; row <= lastRow; row++) {
    const title = sheet.getRange(row, 1).getValue();
    const score = Number(sheet.getRange(row, 10).getValue());
    if (title && score > 0 && score < FLOOR) {
      toRemove.push({ row: row, title: title, score: score });
    }
  }

  if (!toRemove.length) {
    SpreadsheetApp.getUi().alert("No movies below " + FLOOR + " found. Catalog is clean!");
    return;
  }

  const list = toRemove.map(t => "• " + t.title + " (" + t.score + ")").join("\n");
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    "Remove " + toRemove.length + " movie(s) below " + FLOOR + "?",
    list + "\n\nThis cannot be undone.",
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    SpreadsheetApp.getActive().toast("Cancelled — nothing removed.", "GMDB", 5);
    return;
  }

  // Delete bottom-up so row numbers stay valid
  toRemove.sort((a, b) => b.row - a.row).forEach(t => sheet.deleteRow(t.row));
  SpreadsheetApp.getActive().toast("Removed " + toRemove.length + " movie(s) below " + FLOOR + ".", "GMDB", 8);
}

// =============================================
// FILL / RE-SCORE ONE MOVIE AT A TIME
// Deliberately no bulk/auto-continuing versions of these. The previous
// incident happened because an unattended loop kept re-firing for hours
// and silently burned through quota. One row per click is slower, but it
// means you always see exactly what happened before running the next one.
// =============================================

// Fill just the next blank movie (finds the first row missing a director)
function refreshOneBlankMovie() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();

  for (let row = 2; row <= lastRow; row++) {
    const title = sheet.getRange(row, 1).getValue();
    const director = sheet.getRange(row, 3).getValue();
    const score = sheet.getRange(row, 10).getValue();
    // "Blank" = still missing either the director (an old-style stuck row)
    // or a score (e.g. a Coming Soon row that autoAddUpcomingReleases added
    // with metadata only, ahead of its actual release — this is what picks
    // those up and completes them into a real review once they're ready).
    if (title && (!director || !score)) {
      fillMovieData({ range: sheet.getRange(row, 1) });
      SpreadsheetApp.getActive().toast("Filled: " + title, "GMDB", 5);
      return;
    }
  }
  SpreadsheetApp.getActive().toast("No blank movies found!", "GMDB", 5);
}

// Re-score ONE movie: click any cell in that movie's row first, then run this.
// Uses forceRescore so a failed fetch never wipes existing good data.
function rescoreOneMovie() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const activeRange = SpreadsheetApp.getActiveRange();
  const row = activeRange ? activeRange.getRow() : 0;

  if (row < 2) {
    SpreadsheetApp.getUi().alert("Click a cell in the movie's row first, then run this again.");
    return;
  }

  const title = sheet.getRange(row, 1).getValue();
  if (!title) {
    SpreadsheetApp.getUi().alert("Row " + row + " has no title.");
    return;
  }

  try {
    fillMovieData({ range: sheet.getRange(row, 1), forceRescore: true });
    SpreadsheetApp.getActive().toast("Re-scored: " + title, "GMDB", 6);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Re-score failed for row " + row + ":\n\n" + err);
  }
}

// Lightweight alternative to rescoreOneMovie() above: fixes/checks ONLY the
// US streaming column (15) for one selected row, via a single tiny Gemini
// call (checkStreamingViaGemini_ returns one word/phrase), instead of the
// full fillMovieData/getGeminiMovieReview pipeline (review text, cast, IMDb
// lookup, similar movies, etc. — many times the Gemini quota for the exact
// same streaming check). Use this when a row's Streaming column is simply
// wrong (e.g. a false "Available on X" written by an earlier bad check) and
// nothing else about the row needs touching.
// Unlike refreshStreamingStatus()'s passive "never erase existing data
// without a fresh confirmation" protection, this ALWAYS overwrites column 15
// with whatever this check finds (including clearing it to blank on a
// confirmed "not streaming") — it's a deliberate single-row correction, not
// a background sweep, so the fresh result should win outright.
function checkStreamingOnlyForSelectedRow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const activeRange = SpreadsheetApp.getActiveRange();
  const row = activeRange ? activeRange.getRow() : 0;

  if (row < 2) {
    SpreadsheetApp.getUi().alert("Click a cell in the movie's row first, then run this again.");
    return;
  }

  const title = sheet.getRange(row, 1).getValue();
  if (!title) {
    SpreadsheetApp.getUi().alert("Row " + row + " has no title.");
    return;
  }

  const year = sheet.getRange(row, 2).getValue();
  const filmLanguage = sheet.getRange(row, 30).getValue();

  let confirmed = checkStreamingViaGemini_(String(title), String(year || ""), String(filmLanguage || ""));
  if (confirmed === null) {
    // One retry, same pattern as refreshStreamingStatus — a transient
    // failure (rate limit, empty response) shouldn't be reported as "not
    // streaming" to the user.
    Utilities.sleep(2000);
    confirmed = checkStreamingViaGemini_(String(title), String(year || ""), String(filmLanguage || ""));
  }

  if (confirmed === null) {
    SpreadsheetApp.getUi().alert("Streaming check failed for \"" + title + "\" (network/API error) — nothing was changed. Try again in a moment.");
    return;
  }

  const streamCell = sheet.getRange(row, 15);
  const previous = String(streamCell.getValue() || "");
  streamCell.setValue(confirmed);

  // BUG FIX: this used to only write column 15 (Streaming) — but the
  // website displays OTTInfo (col 16) with PRIORITY over column 15 (see
  // index.html: m.OTTInfo || m.Streaming). This tool exists specifically
  // to correct a row whose streaming info is wrong, so leaving a stale/
  // wrong OTTInfo label in place meant the site kept showing the old
  // value even after this "fix" ran — the exact same class of bug as the
  // Mandaadi incident, just in the manual correction tool itself. Same
  // label format as fillMovieData/refreshStreamingStatus; this check
  // never learns a rent/buy/subscription type, so it uses the same
  // neutral "Available" fallback they use for an unknown type.
  sheet.getRange(row, 16).setValue(confirmed ? ("Available on " + confirmed + " (US)") : "");

  // Stamp StreamingSince (col 32) the same way fillMovieData does, only when
  // this genuinely newly confirms streaming for a recent release that didn't
  // have the stamp yet — not a full re-derivation, just the one cheap
  // date check, no extra API calls.
  if (confirmed) {
    const sinceCell = sheet.getRange(row, 32);
    const existingSince = String(sinceCell.getValue() || "").trim();
    const releaseDate = sheet.getRange(row, 31).getValue();
    const relTime = new Date(releaseDate || "").getTime();
    const isRecent = !isNaN(relTime) && relTime <= Date.now() && relTime >= (Date.now() - 5 * 30 * 24 * 60 * 60 * 1000);
    if (!existingSince && isRecent) sinceCell.setValue(new Date());
  }

  if (confirmed) clearOttExpected_(sheet, row);
  const upcoming = confirmed ? null : applyStreamUpcoming_(sheet, row, String(title));
  const summary = confirmed
    ? "\"" + title + "\" confirmed streaming on: " + confirmed + (previous && previous !== confirmed ? " (was: \"" + previous + "\")" : "")
    : "\"" + title + "\" — not confirmed streaming anywhere right now." + (upcoming ? " Announced: " + upcoming.platform + " on " + upcoming.date + "." : "") + (previous ? " Cleared previous value: \"" + previous + "\"" : "");
  SpreadsheetApp.getActive().toast(summary, "GMDB", 8);
}

// Same check as "selected movie", for every highlighted row at once (any
// number of separate selections — ⌘/Ctrl-click rows), asked in parallel.
// Always asks fresh, like the single-row version.
function checkStreamingForHighlightedRows() {
  const MAX_ROWS = 30;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const rangeList = SpreadsheetApp.getActiveRangeList();
  const rowSet = {};
  (rangeList ? rangeList.getRanges() : []).forEach(r => {
    if (r.getSheet().getName() !== "Movies") return;
    for (let k = 0; k < r.getNumRows(); k++) { const row = r.getRow() + k; if (row >= 2) rowSet[row] = true; }
  });
  let rows = Object.keys(rowSet).map(Number).sort((a, b) => a - b);
  if (!rows.length) { SpreadsheetApp.getUi().alert("Highlight the movies' rows on the Movies tab first (drag across them, or ⌘/Ctrl-click), then run this again."); return; }
  const skipped = rows.length > MAX_ROWS ? rows.length - MAX_ROWS : 0;
  rows = rows.slice(0, MAX_ROWS);

  const items = rows.map(row => ({
    row: row,
    title: String(sheet.getRange(row, 1).getDisplayValue()).trim(),
    year: String(sheet.getRange(row, 2).getValue() || ""),
    lang: String(sheet.getRange(row, 30).getValue() || ""),
    previous: String(sheet.getRange(row, 15).getValue() || "")
  })).filter(x => x.title);
  SpreadsheetApp.getActive().toast("Checking streaming for " + items.length + " movie(s)…", "GMDB", 10);

  const ask = list => {
    try {
      return UrlFetchApp.fetchAll(list.map(x => geminiStreamingRequest_(x.title, x.year, x.lang)))
        .map((r, k) => parseGeminiStreamingResponse_(r.getResponseCode(), r.getContentText(), list[k].title));
    } catch (err) { Logger.log("checkStreamingForHighlightedRows: " + err); return list.map(() => null); }
  };
  const results = [];
  for (let start = 0; start < items.length; start += 10) results.push(...ask(items.slice(start, start + 10)));
  const retry = results.map((r, k) => r === null ? k : -1).filter(k => k >= 0);
  if (retry.length) { Utilities.sleep(2000); ask(retry.map(k => items[k])).forEach((r, j) => { results[retry[j]] = r; }); }

  const lines = [];
  items.forEach((x, k) => {
    const confirmed = results[k], row = x.row;
    if (confirmed === null) { lines.push("⚠️ " + x.title + " — check failed, nothing changed"); return; }
    markStreamChecked_(streamCheckKey_("SCRECENT_", x.title, x.year));
    if (confirmed) {
      sheet.getRange(row, 15).setValue(confirmed);
      sheet.getRange(row, 16).setValue("Available on " + confirmed + " (US)");
      const sinceCell = sheet.getRange(row, 32);
      const relTime = new Date(sheet.getRange(row, 31).getValue() || "").getTime();
      const isRecent = !isNaN(relTime) && relTime <= Date.now() && relTime >= Date.now() - 5 * 30 * 24 * 60 * 60 * 1000;
      if (!String(sinceCell.getValue() || "").trim() && isRecent) sinceCell.setValue(new Date());
      clearOttExpected_(sheet, row);
      lines.push("✅ " + x.title + " — " + confirmed + (x.previous && x.previous !== confirmed ? " (was: " + x.previous + ")" : ""));
    } else {
      // Same as the single-row check: a genuine "not streaming" clears a stale value.
      sheet.getRange(row, 15).setValue("");
      sheet.getRange(row, 16).setValue("");
      const u = applyStreamUpcoming_(sheet, row, x.title);
      lines.push("— " + x.title + " — not streaming in the US yet" + (u ? " · announced: " + u.platform + " on " + u.date : "") + (x.previous ? " (cleared: " + x.previous + ")" : ""));
    }
  });
  showRunSummary_("Checked " + items.length + " movie(s):\n\n" + lines.join("\n") +
    (skipped ? "\n\n" + skipped + " more row(s) were highlighted — only the first " + MAX_ROWS + " are checked per run." : ""));
}

// Bulk version of checkStreamingOnlyForSelectedRow(): sweeps every movie
// released in the last 6 months that doesn't have a Streaming value yet,
// and does ONLY the cheap one-call Gemini streaming check on each — no
// re-scoring, no review/cast/IMDb/similar-movies regeneration. This is the
// highest-value window for this check: a film still in its first few weeks
// of a theatrical run is very unlikely to be streaming yet (see the
// skepticism guard added to the prompts above), but once it's a few months
// out — including past its theatrical run entirely — streaming newly
// becomes likely. Movies that already have a Streaming value are skipped
// entirely (no API call at all) since this pass exists to catch NEWLY
// available titles, not to re-confirm/re-verify existing ones — that's
// refreshStreamingStatus()'s job, which already runs daily.
// Batched to respect the 6-min Apps Script execution limit, same pattern as
// refreshStreamingStatus().
// Set by dailyOttListings: check only the films the OTT listings or an
// arrived OTT date say are due, not every recent film.
var STREAM_DUE_ONLY_ = false;

// Daily ~3am (part of auto-add): the Indian OTT listings sweep (saves
// "Coming to OTT" dates, queues US-service films that aren't in the sheet)
// plus a Gemini streaming check of just the films that are due: out now per
// the listings, or whose announced OTT date has arrived. The every-4-hours
// check of ALL recent films is optional now; TMDB's free daily streaming
// refresh covers the rest.
function dailyOttListings() {
  STREAM_DUE_ONLY_ = true;
  try {
    checkStreamingOnlyRecentReleases({ triggerUid: "dailyOttListings" });
  } finally {
    STREAM_DUE_ONLY_ = false;
  }
}

function checkStreamingOnlyRecentReleases(e) {
  // Run from the menu (no trigger event) = check now, ignoring the 24-hour
  // "already checked" rule. That rule is only for the automatic 4-hourly
  // runs; applying it to a hand-run meant a movie checked earlier that day
  // (before it landed on streaming) was silently skipped, while "check
  // selected movie" found it straight away.
  const manualRun = !(e && e.triggerUid);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const startTime = Date.now();
  const CUTOFF_MS = 3 * 60 * 1000; // see refreshStreamingStatus — leaves room for one slow last row
  const SIX_MONTHS_MS = 6 * 30 * 24 * 60 * 60 * 1000;

  // Display values: a title Sheets turned into a date still reads as typed.
  const titles = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
  const years = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  const streamingVals = sheet.getRange(2, 15, lastRow - 1, 1).getValues();
  const languages = sheet.getRange(2, 30, lastRow - 1, 1).getValues();
  const releaseDates = sheet.getRange(2, 31, lastRow - 1, 1).getValues();

  // FIRST PASS (no API calls): figure out the full set of eligible rows up
  // front, so we know the true total regardless of where the time cutoff
  // ends up landing. Without this, there was previously NO way to tell
  // "this row was checked and genuinely came back unconfirmed" apart from
  // "this row was never reached because the run stopped early" — both
  // looked identical from the outside (row just stays blank either way).
  const eligible = [];
  for (let i = 0; i < titles.length; i++) {
    const title = titles[i][0];
    if (!title) continue;
    if (streamingVals[i][0]) continue; // already has a Streaming value — not this pass's job
    const relTime = new Date(releaseDates[i][0] || "").getTime();
    if (isNaN(relTime) || relTime > Date.now()) continue; // unparsable/future — skip rather than guess
    if (Date.now() - relTime > SIX_MONTHS_MS) continue; // older than 6 months — out of scope
    eligible.push({ key: streamCheckKey_("SCRECENT_", title, years[i][0]), row: i + 2, i: i, relTime: relTime });
  }
  // Least-recently-checked first, so rows at the bottom (newest additions)
  // aren't starved by the same top rows every run — and only rows not
  // checked in the last RECHECK_HOURS, so each movie costs one Gemini call
  // a day. Six 4-hourly runs fit ~120 movies, so a backlog clears within a
  // day without anyone clicking.
  const RECHECK_HOURS = 24;
  // Within that, films 2-10 weeks after release go first — that's when
  // Indian films usually land on streaming. Then older ones, then brand-new
  // releases (rarely streaming in their first two weeks).
  // Daily (and on every hand-run): read this week's Indian OTT release
  // listings. Movies in the sheet that just dropped on a global service are
  // checked first in this run, whatever the 24-hour rule says; announced
  // future dates are saved for the site and the app's reminders.
  let sweep = { dueRows: {}, matched: 0, upcoming: 0, ran: false };
  try { sweep = runOttSweepIfDue_(sheet, titles, years, languages, streamingVals, manualRun); }
  catch (err) { Logger.log("OTT sweep failed: " + err); }

  const DAY = 24 * 60 * 60 * 1000;
  // Films whose announced OTT date (OTTExpectedDate) arrived in the last
  // 7 days: the site has stopped showing "Coming to OTT" for them, so check
  // them first (at most every 8 hours) until the check confirms them — even
  // when today's listings don't mention them again.
  try {
    const oc = ottExpectedCols_(sheet);
    const expDates = sheet.getRange(2, oc.d, lastRow - 1, 1).getValues();
    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const weekAgoStr = Utilities.formatDate(new Date(Date.now() - 7 * DAY), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const lastById = {};
    orderByLastStreamCheck_("SCRECENT_", eligible).forEach(it => { lastById[it.row] = it.lastChecked || 0; });
    eligible.forEach(it => {
      const v = expDates[it.row - 2][0];
      const d = v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), "yyyy-MM-dd") : String(v || "").slice(0, 10);
      if (/^\d{4}-\d{2}-\d{2}$/.test(d) && d <= todayStr && d >= weekAgoStr && Date.now() - (lastById[it.row] || 0) >= 8 * 60 * 60 * 1000) sweep.dueRows[it.row] = true;
    });
  } catch (err) { Logger.log("OTT date due-check failed: " + err); }
  const band = it => { const age = (Date.now() - it.relTime) / DAY; return age >= 14 && age <= 70 ? 0 : age > 70 ? 1 : 2; };
  const ordered = orderByLastStreamCheck_("SCRECENT_", eligible)
    // Daily only when a film is likely to land on streaming (2-10 weeks
    // after release); otherwise every 3 days. A hand-run from the menu
    // skips films already checked in the last 6 hours. Every check is a
    // paid Google search, so this keeps the bill down.
    .filter(it => Date.now() - it.lastChecked >= (manualRun ? 6 : band(it) === 0 ? RECHECK_HOURS : 72) * 60 * 60 * 1000)
    .sort((a, b) => band(a) - band(b)); // stable: keeps least-recently-checked order within each band
  // Just-released per the OTT listings, or their announced OTT date has
  // arrived: first in line, even if checked today.
  const dueFirst = eligible.filter(it => sweep.dueRows[it.row]);
  ordered.splice(0, ordered.length, ...dueFirst, ...ordered.filter(it => !sweep.dueRows[it.row]));
  // The once-a-day OTT run (dailyOttListings) checks ONLY those films —
  // a handful, instead of every recent film.
  if (STREAM_DUE_ONLY_) ordered.splice(dueFirst.length);

  let checked = 0, found = 0, failed = 0, upcomingSaved = 0;
  const foundTitles = [], upcomingTitles = [];
  const failedTitles = [];
  let stoppedEarly = false;

  // Ask Gemini about several movies at once (UrlFetchApp.fetchAll): one at a
  // time only ~20 fitted in the 3-minute budget, so most of a ~100-movie
  // queue waited a day or more between checks.
  const CHUNK = 10;
  for (let start = 0; start < ordered.length; start += CHUNK) {
    if (Date.now() - startTime > CUTOFF_MS) { stoppedEarly = true; break; }
    const chunk = ordered.slice(start, start + CHUNK);
    const info = chunk.map(it => ({ it: it, title: String(titles[it.i][0]), year: String(years[it.i][0] || ""), lang: String(languages[it.i][0] || "") }));
    let results;
    try {
      results = UrlFetchApp.fetchAll(info.map(x => geminiStreamingRequest_(x.title, x.year, x.lang)))
        .map((r, k) => parseGeminiStreamingResponse_(r.getResponseCode(), r.getContentText(), info[k].title));
    } catch (err) {
      Logger.log("checkStreamingOnlyRecentReleases: batch request failed: " + err);
      results = info.map(() => null);
    }
    // One quick retry for any that failed (rate limit / empty answer), if there's time.
    const retry = results.map((r, k) => r === null ? k : -1).filter(k => k >= 0);
    if (retry.length && Date.now() - startTime < CUTOFF_MS) {
      Utilities.sleep(2000);
      try {
        UrlFetchApp.fetchAll(retry.map(k => geminiStreamingRequest_(info[k].title, info[k].year, info[k].lang)))
          .forEach((r, j) => { results[retry[j]] = parseGeminiStreamingResponse_(r.getResponseCode(), r.getContentText(), info[retry[j]].title); });
      } catch (err) { Logger.log("checkStreamingOnlyRecentReleases: retry failed: " + err); }
    }

    info.forEach((x, k) => {
      const confirmed = results[k], row = x.it.row, title_s = x.title;
      checked++;
      // Counted as checked even on failure, so a row that keeps failing goes
      // to the back of the line instead of eating the start of every run.
      markStreamChecked_(x.it.key);
      if (confirmed === null) {
        failed++;
        failedTitles.push(title_s);
        Logger.log("checkStreamingOnlyRecentReleases: FAILED (network/API) for '" + title_s + "' (row " + row + ")");
        return; // genuine check failure — leave the row untouched, don't guess
      }
      if (confirmed) {
        sheet.getRange(row, 15).setValue(confirmed);
        // The site shows OTTInfo (col 16) ahead of col 15, so a stale label
        // left there would hide this find — same label checkStreamingOnlyForSelectedRow writes.
        sheet.getRange(row, 16).setValue("Available on " + confirmed + " (US)");
        const sinceCell = sheet.getRange(row, 32);
        if (!String(sinceCell.getValue() || "").trim()) sinceCell.setValue(new Date());
        clearOttExpected_(sheet, row); // it's out now — no "expected on" line any more
        found++;
        foundTitles.push(title_s + " (" + confirmed + ")");
        Logger.log("checkStreamingOnlyRecentReleases: FOUND '" + title_s + "' (row " + row + ") -> " + confirmed);
      } else {
        // confirmed === "" — genuinely checked, not streaming anywhere right now.
        const u = applyStreamUpcoming_(sheet, row, title_s);
        if (u) { upcomingSaved++; upcomingTitles.push(title_s + " (" + u.platform + ", " + u.date + ")"); }
        Logger.log("checkStreamingOnlyRecentReleases: not confirmed for '" + title_s + "' (row " + row + ")" + (u ? " — announced " + u.platform + " " + u.date : ""));
      }
    });
  }

  let summary = manualRun
    ? "Checked " + checked + " of " + eligible.length + " recent movie(s) with no Streaming value (least recently checked first).\n"
    : "Checked " + checked + " of " + ordered.length + " movie(s) due (" + eligible.length +
      " recent movie(s) with no Streaming value; each is re-checked every " + RECHECK_HOURS + " hours).\n";
  if (stoppedEarly) {
    summary += (ordered.length - checked) + (manualRun
      ? " not reached in this run's 3-minute limit — run it again to continue with those.\n\n"
      : " still due — the automatic run continues with those, no need to run this again.\n\n");
  }
  if (sweep.ran) summary += "OTT release listings: " + sweep.found + " film(s) found online; " + sweep.matched + " of them in your sheet without streaming yet" +
    (sweep.matched ? " (" + Object.keys(sweep.dueRows).length + " out now, checked first; " + sweep.upcoming + " upcoming date(s) saved)" : "") + ".\n";
  summary += found > 0 ? "Newly found streaming:\n" + foundTitles.join("\n") : "No new streaming found this run.";
  if (upcomingSaved) summary += "\n\nAnnounced OTT dates saved:\n" + upcomingTitles.join("\n");
  if (failedTitles.length) summary += "\n\nCheck failed (left unchanged) for:\n" + failedTitles.join("\n");
  summary += "\n\n(Full per-title results, including genuinely-unconfirmed ones, are in Extensions > Apps Script > Executions > this run's log.)";
  showRunSummary_(summary);
}

// Re-score 5 movies: if you HIGHLIGHT multiple rows first, re-scores exactly
// those (capped at 5). If you just click a single cell (or nothing), it
// falls back to sweeping sequentially through the catalog, remembering
// where it left off via PropertiesService between clicks. Either way, if a
// quota error hits mid-batch it stops immediately — nothing lost or skipped.
function rescoreFiveMovies() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const activeRange = SpreadsheetApp.getActiveRange();
  const props = PropertiesService.getScriptProperties();
  let rows = [];
  let usingSelection = false;

  // Only treat this as a deliberate "re-score exactly these rows" selection
  // if it's a genuinely small range (2-5 rows). A broad selection — like
  // clicking the column A header to select the whole Title column while
  // just browsing — would otherwise get misread as "please re-score these,"
  // silently hijacking the sequential pointer and always grabbing the same
  // first few rows instead of continuing where the last run left off.
  const isDeliberateSelection = activeRange && activeRange.getNumRows() > 1 && activeRange.getNumRows() <= 5;

  if (isDeliberateSelection) {
    usingSelection = true;
    const startRow = activeRange.getRow();
    const numRows = activeRange.getNumRows();
    for (let r = startRow; r < startRow + numRows && r <= lastRow; r++) {
      if (r >= 2 && sheet.getRange(r, 1).getValue()) rows.push(r);
    }
    rows = rows.slice(0, 5);
    if (!rows.length) {
      SpreadsheetApp.getUi().alert("No movies with a title found in the highlighted rows.");
      return;
    }
  } else {
    let startRow = parseInt(props.getProperty("RESCORE_NEXT_ROW") || "2", 10);
    if (startRow > lastRow) startRow = 2;
    let row = startRow;
    while (rows.length < 5 && row <= lastRow) {
      if (sheet.getRange(row, 1).getValue()) rows.push(row);
      row++;
    }
    props.setProperty("RESCORE_NEXT_ROW", String(row > lastRow ? 2 : row));
  }

  let done = 0;
  const results = [];

  for (const row of rows) {
    const title = sheet.getRange(row, 1).getValue();
    try {
      fillMovieData({ range: sheet.getRange(row, 1), forceRescore: true });
      results.push(title + " ✓");
      done++;
    } catch (err) {
      const msg = String(err);
      if (msg.indexOf("GEMINI_QUOTA") !== -1 || msg.indexOf("urlfetch") !== -1 || msg.indexOf("too many times") !== -1) {
        if (!usingSelection) props.setProperty("RESCORE_NEXT_ROW", String(row));
        SpreadsheetApp.getUi().alert(
          "Stopped early — hit a quota limit after re-scoring " + done + " movie(s):\n\n" +
          results.join("\n") + "\n\nError: " + err +
          (usingSelection ? "\n\nRe-highlight the remaining rows and try again later." : "\n\nTry again later; it'll resume from '" + title + "'.")
        );
        return;
      }
      results.push(title + " ✗ (" + err + ")");
      done++;
    }
    Utilities.sleep(1000);
  }

  SpreadsheetApp.getUi().alert(
    "Re-scored " + done + " movie(s):\n\n" + results.join("\n")
  );
}

// Re-score WHATEVER rows are currently highlighted — no size cap, since
// clicking this specific menu item is itself the explicit "yes, these
// exact rows" signal (unlike rescoreFiveMovies, which has to guess whether
// a selection was deliberate or just incidental browsing). Still has a
// time-based safety stop so a very large selection can't run past the
// 6-min Apps Script limit and leave something mid-write.
function rescoreHighlightedRows() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const activeRange = SpreadsheetApp.getActiveRange();

  if (!activeRange || activeRange.getRow() < 2) {
    SpreadsheetApp.getUi().alert("Highlight one or more movie rows first, then run this again.");
    return;
  }

  const startRow = activeRange.getRow();
  const numRows = activeRange.getNumRows();
  const lastRow = sheet.getLastRow();
  const rows = [];
  for (let r = startRow; r < startRow + numRows && r <= lastRow; r++) {
    if (r >= 2 && sheet.getRange(r, 1).getValue()) rows.push(r);
  }

  if (!rows.length) {
    SpreadsheetApp.getUi().alert("No movies with a title found in the highlighted rows.");
    return;
  }

  const startTime = Date.now();
  const MAX_RUNTIME = 4.5 * 60 * 1000; // stop well before the 6-min hard limit
  let done = 0;
  const results = [];
  let stoppedEarly = false;

  for (const row of rows) {
    if (Date.now() - startTime > MAX_RUNTIME) {
      stoppedEarly = true;
      break; // don't start another row — nothing left half-written
    }
    const title = sheet.getRange(row, 1).getValue();
    try {
      fillMovieData({ range: sheet.getRange(row, 1), forceRescore: true });
      results.push(title + " ✓");
      done++;
    } catch (err) {
      const msg = String(err);
      if (msg.indexOf("GEMINI_QUOTA") !== -1 || msg.indexOf("urlfetch") !== -1 || msg.indexOf("too many times") !== -1) {
        SpreadsheetApp.getUi().alert(
          "Stopped early — hit a quota limit after re-scoring " + done + " movie(s):\n\n" +
          results.join("\n") + "\n\nError: " + err +
          "\n\nRe-highlight the remaining rows and try again later."
        );
        return;
      }
      results.push(title + " ✗ (" + err + ")");
      done++;
    }
    Utilities.sleep(1000);
  }

  SpreadsheetApp.getUi().alert(
    "Re-scored " + done + " movie(s):\n\n" + results.join("\n") +
    (stoppedEarly ? "\n\n(Stopped early to stay under the time limit — re-highlight the rest and run again.)" : "")
  );
}


// =============================================
// WEB APP — POST endpoint (called by the website's "Add Movie" feature)
// =============================================
// =============================================
// ASK MASALA METER — the website's "✨ Ask Masala Meter" box.
// A visitor describes what they feel like watching; Gemini picks from
// THIS catalog only (title/year/language/score, plus the one-line
// takeaway for recent films Gemini may not know yet) and every pick is
// checked against the catalog before it's returned, so nothing outside
// the site is ever suggested. Simple "what's on Netflix" questions are
// answered in the browser without calling this at all.
// Cost control: no search grounding, no thinking, and a hard daily cap
// across all visitors.
// =============================================
// Each AI question sends the whole catalog (~1,000 films) to Gemini, about
// 2¢ a question. 40 a day caps Ask at under $1/day; past that the site
// answers from the catalog itself (free).
const ASK_DAILY_LIMIT = 40;
const ASK_MAX_QUESTION_CHARS = 200;
// Same model the reviews and streaming checks use (Flash-Lite came back
// "busy" on this account). ~half a cent a question; the daily cap bounds it.
const ASK_MODEL = GEMINI_LITE_MODEL;

// Profanity / adult-content filter, checked on the question (before any
// Gemini call, so a blocked question costs nothing) and again on Gemini's
// wording. Whole words only, after undoing common disguises (f*ck, s3x,
// sh!t), so innocent words that merely contain one aren't caught. English
// plus common Hindi/Tamil terms written in English letters. Kept in sync
// by hand with ASK_BLOCKED_RE in index.html.
const ASK_BLOCKED_RE = new RegExp("\\b(" + "motherfuckers|masturbation|motherfucker|pornographic|bhosdiwale|madarchodd|masturbate|behenchod|bhenchodd|haramkhor|madarchod|maderchod|thevidiya|thevudiya|arsehole|assholes|bastards|bhenchod|bhosdike|bullshit|onlyfans|stripper|thevdiya|asshole|bastard|bitches|blowjob|chutiya|chutiye|erotica|fuckers|fucking|handjob|jerkoff|pussies|titties|bhosdi|biatch|chutia|erotic|fucked|fucker|harami|hentai|incest|koodhi|koothi|nudity|ommala|orgasm|pundai|rapist|sexual|shitty|wanker|whores|baadu|bitch|boobs|cocks|cunts|dicks|fucks|gandu|horny|lauda|lavda|naked|nudes|oombu|phuck|porno|punda|pussy|randi|shits|sluts|sunni|whore|arse|boob|bsdk|btch|cock|cunt|dick|fcuk|fuck|loda|lodu|lund|milf|nsfw|nude|porn|rape|sexy|shit|slut|stfu|tits|twat|fck|fuk|fuq|sex|sht|wtf|xxx" + ")s?\\b", "i");
function askNormalizeForFilter_(text) {
  return String(text || "").toLowerCase()
    .replace(/[@4]/g, "a").replace(/3/g, "e").replace(/[1!|]/g, "i").replace(/0/g, "o").replace(/[$5]/g, "s").replace(/7/g, "t")
    .replace(/(\w)[*.\-_]+(?=\w)/g, "$1") // f*ck, s.e.x, s-h-i-t
    .replace(/(\w)\1{2,}/g, "$1$1");     // fuuuuck -> fuuck
}
function askIsBlocked_(text) {
  const n = askNormalizeForFilter_(text);
  return ASK_BLOCKED_RE.test(String(text || "").toLowerCase()) || ASK_BLOCKED_RE.test(n) || ASK_BLOCKED_RE.test(n.replace(/(\w)\1+/g, "$1"));
}

// "Semma", "Vera Level", "score above 70", "80+" → the lowest Masala Meter
// score the visitor will accept (0 = no limit). Enforced in code, so the AI
// can't slip in a lower-scoring film.
const ASK_TIERS = [["vera level", 85], ["semma", 75], ["paakkalam", 65], ["pakkalam", 65], ["parava illa", 50], ["paravala", 50]];
function askMinScore_(question) {
  const t = String(question || "").toLowerCase();
  let min = 0;
  ASK_TIERS.forEach(([name, score]) => { if (t.indexOf(name) !== -1) min = Math.max(min, score); });
  let m = t.match(/(?:at least|minimum|min|>=|no less than)\s*(?:a\s+)?(?:score\s+(?:of\s+)?)?(\d{2})\b/) ||
          t.match(/\b(\d{2})\s*(?:\+|plus\b|and above|and up\b|or more|or above|or higher)/);
  if (m) min = Math.max(min, Number(m[1]));
  else if ((m = t.match(/(?:above|over|more than|greater than|higher than|>)\s*(?:a\s+)?(?:score\s+(?:of\s+)?)?(\d{2})\b/))) min = Math.max(min, Number(m[1]) + 1);
  return min >= 10 && min <= 99 ? min : 0;
}

// Same question (and same "show more" list) within 6 hours = the saved
// answer, free — no Gemini call and it doesn't count toward the daily cap.
function askMasalaMeter_(rawQuestion, rawExclude) {
  const key = "ASKC_" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
    String(rawQuestion || "").toLowerCase().replace(/\s+/g, " ").trim() + "||" + String(rawExclude || "")));
  let cache = null;
  try { cache = CacheService.getScriptCache(); const hit = cache.get(key); if (hit) return JSON.parse(hit); } catch (e) { /* cache unavailable */ }
  const result = askMasalaMeterUncached_(rawQuestion, rawExclude);
  if (result && result.ok) { try { cache.put(key, JSON.stringify(result), 6 * 3600); } catch (e) { /* too big or unavailable */ } }
  return result;
}

// Menu: how many AI questions visitors asked each day (last 14 days).
function showAskUsage() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const rdays = Object.keys(props).filter(k => k.indexOf("REVIEW_COUNT_") === 0).sort().reverse();
  const rlines = rdays.map(k => k.slice(13, 17) + "-" + k.slice(17, 19) + "-" + k.slice(19) + ":  " + props[k] + " film reviews");
  const days = Object.keys(props).filter(k => k.indexOf("ASK_COUNT_") === 0).sort().reverse();
  const lines = days.map(k => k.slice(10, 14) + "-" + k.slice(14, 16) + "-" + k.slice(16) + ":  " + props[k] + " questions  (~$" + (Number(props[k]) * 0.025).toFixed(2) + ")");
  SpreadsheetApp.getUi().alert("Gemini usage — Ask questions and film reviews per day",
    (lines.length ? lines.join("\n") : "No questions recorded yet (counts are kept from this update on).") +
    "\n\nDaily cap: " + ASK_DAILY_LIMIT + ". Repeated questions and simple ones (a language, genre, service, year or a name) are answered free." +
    "\n\nFILM REVIEWS per day (the main cost, ~5-15¢ each; automatic jobs stop at " + AUTO_REVIEW_DAILY_MAX + "):\n" +
    (rlines.length ? rlines.join("\n") : "None recorded yet (counts are kept from this update on)."),
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function askMasalaMeterUncached_(rawQuestion, rawExclude) {
  const question = String(rawQuestion || "").replace(/\s+/g, " ").trim();
  // "Show more picks": titles already shown for this question, so the
  // next batch is different.
  const exclude = String(rawExclude || "").split("|").map(t => t.trim()).filter(Boolean).slice(0, 40);
  const excluded = {};
  exclude.forEach(t => { excluded[t.toLowerCase()] = true; });
  if (!question) return { ok: false, error: "empty" };
  if (question.length > ASK_MAX_QUESTION_CHARS) return { ok: false, error: "too_long" };
  if (askIsBlocked_(question)) return { ok: false, error: "blocked" };

  // Daily cap, counted per calendar day in the script's time zone. The
  // lock keeps two simultaneous questions from both reading the same count.
  const props = PropertiesService.getScriptProperties();
  const dayKey = "ASK_COUNT_" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd");
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(5000);
    const used = Number(props.getProperty(dayKey) || 0);
    if (used >= ASK_DAILY_LIMIT) return { ok: false, error: "limit" };
    props.setProperty(dayKey, String(used + 1));
    // Keep the last 14 days so "Ask usage" in the menu can show them.
    const oldest = "ASK_COUNT_" + Utilities.formatDate(new Date(Date.now() - 14 * 86400000), Session.getScriptTimeZone(), "yyyyMMdd");
    props.getKeys().forEach(k => { if (k.indexOf("ASK_COUNT_") === 0 && k < oldest) props.deleteProperty(k); });
  } catch (lockErr) {
    return { ok: false, error: "busy" };
  } finally {
    try { lock.releaseLock(); } catch (e) { /* not held */ }
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const col = name => headers.indexOf(name);
  const cell = (row, c, max) => c < 0 ? "" : String(row[c] || "").replace(/\s+/g, " ").replace(/\|/g, "/").trim().slice(0, max || 2000);
  const cTitle = col("Title"), cYear = col("Year"), cLang = col("Language"), cScore = col("GauthamScore"),
        cTake = col("Takeaway"), cGenre = col("Genre"), cReview = col("ReviewSummary"), cStory = col("Storyline"),
        cDir = col("Director"), cCast = col("Cast"), cMusic = col("MusicDirector"), cRel = col("ReleaseDate"),
        cStream = col("Streaming") >= 0 ? col("Streaming") : col("OTTInfo");
  // Lead cast only (first 4 names) keeps the catalog small enough to send whole.
  const leads = row => cell(row, cCast, 400).split(",").map(x => x.trim()).filter(Boolean).slice(0, 4).join(", ");
  const minScore = askMinScore_(question);
  const catalog = [];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const title = String(row[cTitle] || "").trim();
    const score = Number(row[cScore]);
    if (!title || !(score > 0) || score < minScore) continue;
    const id = catalog.length;
    const rel = row[cRel] instanceof Date ? Utilities.formatDate(row[cRel], Session.getScriptTimeZone(), "yyyy-MM-dd") : cell(row, cRel, 10);
    const base = id + "|" + title.replace(/\|/g, "/") + "|" + cell(row, cYear) + "|" + rel + "|" + cell(row, cLang) + "|" + cell(row, cGenre, 80) + "|" + score +
      "|" + cell(row, cDir, 60) + "|" + leads(row) + "|" + cell(row, cMusic, 40) + "|" + cell(row, cStream, 60);
    catalog.push({
      title: title,
      year: String(row[cYear] || "").trim(),
      // Step 1 sees the one-line takeaway; step 2 reads the actual review.
      line: base + "|" + cell(row, cTake, 90),
      full: base + "\nREVIEW: " + cell(row, cReview, 900) + "\nSTORY: " + cell(row, cStory, 600)
    });
  }

  if (!catalog.length) return { ok: true, intro: "No films in Masala Meter score that high yet — try a lower score.", picks: [] };

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMMM d, yyyy");
  const thisYear = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy");
  const q = question.replace(/"""/g, "'");
  const shared = `A visitor to Masala Meter (an Indian-cinema review site) asked:
"""${q}"""

TODAY'S DATE is ${today}. "This year" means ${thisYear}, "last year" the year before, and "new", "recent" or "latest" means released in roughly the last few months. Use the catalog's year column for this, not your own sense of what's recent.

FIRST, UNDERSTAND THE QUESTION. Visitors type fast on phones, in English, Tanglish or Hinglish, with spelling mistakes, missing letters, no spaces and shorthand. Work out what they mean before choosing anything:
- Fix typos and transliteration variants of names and titles: "radika" = Radhika, "fahad fasil" = Fahadh Faasil, "vijay setupathi" = Vijay Sethupathi, "rahman" = A. R. Rahman, "kumbalangi nigts" = Kumbalangi Nights, "superdeluxe" = Super Deluxe. Match against the names and titles in the catalog below.
- Shorthand and nicknames: "VJS" = Vijay Sethupathi, "SK" = Sivakarthikeyan, "Thalapathy" = Vijay, "Thala" = Ajith Kumar, "Superstar"/"Thalaivar" = Rajinikanth, "Ulaganayagan" = Kamal Haasan, "Lalettan" = Mohanlal, "Mammukka" = Mammootty, "SRK" = Shah Rukh Khan, "ARR" = A. R. Rahman, "Ilayaraja"/"Raja sir" = Ilaiyaraaja, "LCU" = Lokesh Kanagaraj's films, "Kollywood/Mollywood/Tollywood/Bollywood/Sandalwood" = Tamil/Malayalam/Telugu/Hindi/Kannada.
- Moods and occasions: "something light", "date night", "with parents", "time pass", "mind-bending", "tearjerker", "mass entertainer", "slow burn", "for kids", "weekend binge". Translate them into what the film should be.
- Words like "good", "best", "must watch", "underrated", "hidden gem" (well-scored but less famous), "new"/"latest" (released in the last few months by the date column), "old"/"classic" (before 2000), a year or decade, a streaming service (match the streaming column), or a Masala Meter tier name.
- A person's name alone ("radika movies", "mani ratnam") means films with that actor or by that director or composer; match the director, cast and music columns.
- A film title alone (even misspelt) means that film; return it as the first pick. "Like <film>" or "similar to <film>" means films similar to it, and then don't include that film.
- If the question mixes several of these ("new tamil thriller on netflix with VJS"), every part must fit.

Masala Meter tiers by score: Vera Level 85+, Semma 75-84, Paakkalam 65-74, Parava illa 50-64, Mokkai below 50.${minScore ? " The catalog below already contains only films scoring " + minScore + " or more, as the visitor asked." : ""}

Be strict about fit. When the visitor asks for a genre or mood (romance, comedy, horror, thriller, family, feel-good...), a film counts only if that is what the film mainly IS, not if it merely has a love track, a funny scene or a "journey". If they name a language, year, person or streaming service, it must match those columns.
Keep every word you write family-friendly: no profanity, slurs or sexual language, and never repeat crude words from the question. If the visitor asks for sexual, explicit or adult content, or the question isn't about choosing a film to watch, return no films and a polite one-line "intro" suggesting they ask about a mood, genre or language instead. Mature but mainstream requests (a dark, violent or intense thriller) are fine.
${exclude.length ? "\nThe visitor already saw these, so leave them out: " + exclude.join("; ") + "\n" : ""}`;

  try {
    // STEP 1 — shortlist from the whole catalog using genres + takeaway (cheap).
    const step1 = askGeminiJson_(shared + `
STEP 1 of 2: shortlist. Each line below is: id|title|year|release date|language|genres|Masala Meter score (0-100)|director|lead cast|music|streaming (US)|one-line takeaway.
Use every column, the takeaway and your own knowledge of the film. Don't rely on the genres column alone; it can be incomplete. Return up to 15 ids that MIGHT fit, best first (prefer higher scores when fits are similar, and newest first when they asked for new films). Return none only if nothing in the catalog could fit.
"understood" is how you read the question, corrected and spelled out in a few plain words (e.g. "Films with Radhika Sarathkumar", "New Tamil thrillers on Netflix", "Films like Kumbalangi Nights").
Reply with JSON only: {"understood": "...", "intro": "only if returning no ids: one short friendly sentence saying so", "ids": [12, 40]}

CATALOG:
${catalog.map(c => c.line).join("\n")}`, 600);
    if (step1.error) return step1.error;
    const understood = askIsBlocked_(String(step1.answer.understood || "")) ? "" : String(step1.answer.understood || "").slice(0, 120);
    const shortlist = [];
    (step1.answer.ids || []).forEach(n => {
      const c = catalog[Number(n)];
      if (c && shortlist.indexOf(c) === -1 && !excluded[c.title.toLowerCase()]) shortlist.push(c);
    });
    if (!shortlist.length) {
      const intro = String(step1.answer.intro || "").slice(0, 300);
      return { ok: true, understood: understood, intro: askIsBlocked_(intro) ? "" : intro, picks: [] };
    }

    // STEP 2 — read the actual Masala Meter review of each shortlisted film and decide.
    const step2 = askGeminiJson_(shared + `
STEP 2 of 2: decide from our reviews. Below are the shortlisted films, each with Masala Meter's own REVIEW and STORY. Judge each film by what the review and story actually say it is, not by its title or genre tag. Keep only films that truly fit; drop the rest. 2 right picks beat 5 loose ones, and none is fine.
For each pick, "why" is one short sentence on why it fits, based on the review. If the visitor named a specific film (not "like" it), keep that film first.
Reply with JSON only: {"intro": "one short friendly sentence that matches the picks (don't introduce yourself; don't say there are none if you list some)", "picks": [{"id": 12, "why": "..."}]}
Give at most 5 picks, best first.

FILMS:
${shortlist.map(c => c.full).join("\n\n")}`, 1200);
    if (step2.error) return step2.error;
    const answer = step2.answer;
    // Only ever return shortlisted films that are really in the catalog.
    const seen = {};
    const picks = (answer.picks || []).map(p => {
      const c = catalog[Number(p && p.id)];
      if (!c || shortlist.indexOf(c) === -1 || seen[c.title + "|" + c.year]) return null;
      seen[c.title + "|" + c.year] = true;
      const why = String(p.why || "").slice(0, 220);
      return { title: c.title, year: c.year, why: askIsBlocked_(why) ? "" : why }; // drop wording that slipped past
    }).filter(Boolean).slice(0, 5);
    const intro = String(answer.intro || "").slice(0, 300);
    return { ok: true, understood: understood, intro: askIsBlocked_(intro) ? "" : intro, picks: picks };
  } catch (err) {
    Logger.log("askMasalaMeter_ failed: " + err);
    return { ok: false, error: "busy", detail: String(err).slice(0, 200) };
  }
}

// One Gemini call for Ask Masala Meter, returning {answer} or {error: <reply for the site>}.
// Retries up to 3 times when Gemini is briefly overloaded (429/5xx) or cuts its JSON short.
function askGeminiJson_(prompt, maxTokens) {
  let lastDetail = "";
  for (let attempt = 0; attempt < 3; attempt++) {
    if (attempt) Utilities.sleep(1200 * attempt);
    const res = UrlFetchApp.fetch(geminiUrl_(ASK_MODEL), {
      method: "post",
      contentType: "application/json",
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { temperature: 0.3, maxOutputTokens: maxTokens, responseMimeType: "application/json", thinkingConfig: { thinkingLevel: "LOW" } },
        // Google's own content filters at their strictest.
        safetySettings: ["HARM_CATEGORY_HARASSMENT", "HARM_CATEGORY_HATE_SPEECH", "HARM_CATEGORY_SEXUALLY_EXPLICIT", "HARM_CATEGORY_DANGEROUS_CONTENT"]
          .map(category => ({ category: category, threshold: "BLOCK_LOW_AND_ABOVE" }))
      })
    });
    const code = res.getResponseCode();
    if (code !== 200) {
      Logger.log("askGeminiJson_ HTTP " + code + ": " + res.getContentText().slice(0, 300));
      // "detail" isn't shown on the site; it's there so opening the
      // ?action=ask link directly says why it failed (e.g. 402 = out of credit).
      let reason = "";
      try { reason = (JSON.parse(res.getContentText()).error || {}).message || ""; } catch (e) { /* not JSON */ }
      lastDetail = "HTTP " + code + (reason ? ": " + reason.slice(0, 200) : "");
      if ([429, 500, 502, 503, 504].indexOf(code) !== -1) continue;
      return { error: { ok: false, error: "busy", detail: lastDetail } };
    }
    const body = JSON.parse(res.getContentText());
    const cand = (body.candidates || [])[0] || {};
    if ((body.promptFeedback && body.promptFeedback.blockReason) || cand.finishReason === "SAFETY" || cand.finishReason === "PROHIBITED_CONTENT") {
      return { error: { ok: false, error: "blocked" } };
    }
    const text = ((cand.content || {}).parts || []).map(p => p.text || "").join("");
    try { return { answer: parseGeminiJsonObject_(text) || {} }; }
    catch (e) { lastDetail = "Unreadable reply (" + (cand.finishReason || "no reason") + "): " + String(e).slice(0, 120); }
  }
  return { error: { ok: false, error: "busy", detail: lastDetail } };
}

// Visitors can no longer add movies or songs: the site is curated now that
// it's public on its own domain. The website no longer shows any add
// buttons, but this endpoint is public, so it refuses adds itself too.
// Add films from the sheet instead (type a title in column A, or use the
// GMDB menu). Set to true to turn visitor adds back on.
const VISITOR_ADDS_ENABLED = false;

function doPost(e) {
  const raw = e && e.postData ? e.postData.contents : "{}";
  Logger.log(raw);
  if (!VISITOR_ADDS_ENABLED) {
    return ContentService.createTextOutput("Adding is turned off.");
  }

  const data = JSON.parse(raw);

  // Song-add request (from the Songs section's "Add a Song" fallback) —
  // routed separately from the movie-add flow below since a bare song
  // title can't be resolved via TMDB search at all (TMDB only indexes
  // films), so it needs its own Gemini-only identification pipeline.
  if (data.SongTitle) {
    addSongEntry_(
      String(data.SongTitle).trim(),
      String(data.SongMovieHint || "").trim(),
      String(data.SongPosterHint || "").trim()
    );
    return ContentService.createTextOutput("OK");
  }

  const title = String(data.Title || "").trim();
  if (!title) {
    return ContentService.createTextOutput("Missing Title");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  const values = lastRow >= 2
    ? sheet.getRange(2, 1, lastRow - 1, 1).getValues()
    : [];

  // Check if title already exists (case-insensitive)
  let rowIndex = -1;
  const titleLower = title.toLowerCase();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim().toLowerCase() === titleLower) {
      rowIndex = i + 2;
      break;
    }
  }

  // If not found, add it to a new row
  const isNewMovie = rowIndex === -1;
  if (isNewMovie) {
    rowIndex = sheet.getLastRow() + 1;
    sheet.getRange(rowIndex, 1).setValue(title);
  }

  fillMovieData({ range: sheet.getRange(rowIndex, 1) });

  // Only a brand-new row needs a share page it doesn't already have — a
  // re-fill of an existing title (rowIndex already found above) already has
  // one from a previous run, so don't spend a workflow run on it here.
  if (isNewMovie) triggerShareGeneration_();

  return ContentService.createTextOutput("OK");
}

// Fires the "Generate movie share pages" GitHub Action (workflow_dispatch)
// right after a new movie is added, instead of leaving the new title
// without a shareable poster/thumbnail until the next scheduled run (every
// 6 hours — see .github/workflows/generate-movie-pages.yml). The workflow
// itself still takes roughly a minute to check out, run, and push, but that
// beats waiting up to 6 hours to be able to share the new movie.
//
// Requires a GitHub Personal Access Token with permission to trigger
// workflow runs on this repo (a fine-grained token scoped to gvgfr/GMDB
// with "Actions: read and write" is enough), stored as a Script Property
// named GITHUB_PAT (Apps Script editor → Project Settings → Script
// Properties). Never hardcode the token in this file — Script Properties
// keep it out of anything that gets copied/shared/committed. If the
// property isn't set, this just logs and does nothing — adding a movie
// still works exactly as before, it just falls back to waiting for the
// next scheduled run.
function triggerShareGeneration_() {
  const token = PropertiesService.getScriptProperties().getProperty("GITHUB_PAT");
  if (!token) {
    Logger.log("triggerShareGeneration_: no GITHUB_PAT script property set — skipping on-demand share-page generation, will pick up at the next scheduled run instead.");
    return;
  }
  try {
    const url = "https://api.github.com/repos/gvgfr/GMDB/actions/workflows/generate-movie-pages.yml/dispatches";
    const res = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      headers: {
        Authorization: "Bearer " + token,
        Accept: "application/vnd.github+json"
      },
      payload: JSON.stringify({ ref: "main" }),
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    // GitHub returns 204 No Content on a successful dispatch.
    if (code !== 204) {
      Logger.log("triggerShareGeneration_ failed: HTTP " + code + " " + res.getContentText());
    }
  } catch (err) {
    Logger.log("triggerShareGeneration_ error: " + err);
  }
}

// =============================================
// SONGS — standalone song reviews, independent of the movie needing to
// already be in the Movies sheet. Lives in its own "Songs" tab (columns:
// Title | Movie | Year | MusicDirector | Singers | Language | Score |
// WhyHit | DateAdded | PosterURL) since a bare song title can't be resolved
// via TMDB (it only indexes films) — this uses a dedicated Gemini-only
// identification + scoring pipeline instead of reusing fillMovieData's
// TMDB-based flow. The poster is fetched separately via a plain TMDB title
// search once Gemini has resolved which film the song is from.
// =============================================

// Gemini fills the Movie field with a placeholder like "N/A" for a song
// that genuinely isn't from any film (a standalone instrumental album
// track, say) — searching TMDB for a movie literally titled "N/A" can
// spuriously match some unrelated real film and hand back a completely
// wrong poster. Treat these placeholders as "no movie" rather than a
// searchable title.
function isRealMovieTitle_(movie) {
  const m = String(movie || "").trim();
  if (!m) return false;
  const stripped = m.toLowerCase().replace(/[^a-z]/g, "");
  return ["na", "none", "unknown", "null", "nomovie", "notapplicable"].indexOf(stripped) === -1;
}

// Best-effort poster lookup for a song's parent film — a plain TMDB title
// search (not an exact-ID lookup like the main movie-add flow, since all we
// have here is Gemini's free-text movie/year guess). Returns "" on any miss
// so a poster-less song still gets its review saved rather than being lost.
function tmdbPosterForMovie_(title, year) {
  if (!title) return "";
  try {
    const base = "https://api.themoviedb.org/3/search/movie?api_key=" + TMDB_API_KEY +
      "&query=" + encodeURIComponent(title) + "&include_adult=false";

    // BUG FIX: this used to just take results[0] — TMDB's top hit by
    // popularity, not necessarily the right film. For anything but a
    // distinctive title (a generic phrase like "Cola Cola", say), an
    // unrelated same-named entry with NO poster can rank ahead of the real
    // film, which DOES have one — so a real, long-established movie (a
    // 1985 release, not just a too-new one) could still come back blank.
    // Scan every result instead: prefer one that both has a poster and
    // matches the given year, falling back to any poster'd result.
    const pickBest = (results) => {
      const withPoster = (results || []).filter(r => r.poster_path);
      if (!withPoster.length) return null;
      if (year) {
        const yearMatch = withPoster.find(r => (r.release_date || "").slice(0, 4) === String(year).trim());
        if (yearMatch) return yearMatch;
      }
      return withPoster[0];
    };

    let json = JSON.parse(UrlFetchApp.fetch(base + (year ? "&year=" + encodeURIComponent(year) : "")).getContentText());
    let match = pickBest(json.results);
    // A year-scoped search can come up empty for a very new/upcoming title
    // whose TMDB release date isn't finalized yet — retry unscoped rather
    // than giving up on the poster entirely.
    if (!match && year) {
      json = JSON.parse(UrlFetchApp.fetch(base).getContentText());
      match = pickBest(json.results);
    }
    return match ? "https://image.tmdb.org/t/p/w500" + match.poster_path : "";
  } catch (err) {
    return "";
  }
}

// Backfill for songs whose poster lookup missed (added before the
// PosterURL column existed, or TMDB had nothing at the time) — run it from
// the 🎬 GMDB menu ("♪ Backfill song posters") on the spreadsheet, or from
// the Apps Script editor's function dropdown. Safe to re-run any time;
// only touches rows still blank.
function backfillSongPosters() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No 'Songs' sheet tab found.");
    return;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    SpreadsheetApp.getActive().toast("No songs to backfill.", "GMDB", 5);
    return;
  }
  const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues(); // Title..PosterURL
  let updated = 0;
  for (let i = 0; i < data.length; i++) {
    const title = data[i][0], movie = data[i][1], year = data[i][2], posterUrl = data[i][9];
    if (!title || posterUrl) continue;
    // Movie poster first; songs with no movie (singles) or no TMDB poster
    // get their Spotify album cover instead (columns: 4 MusicDirector, 5 Singers).
    const poster = (isRealMovieTitle_(movie) ? tmdbPosterForMovie_(movie, year) : "") ||
      spotifyCoverForSong_(title, data[i][4] || data[i][3]);
    if (poster) {
      sheet.getRange(i + 2, 10).setValue(poster);
      updated++;
    }
  }
  Logger.log("Backfilled posters for " + updated + " song(s).");
  SpreadsheetApp.getActive().toast("Backfilled posters for " + updated + " song(s).", "GMDB", 6);
}

// Backfill Raaga + Trivia for songs added before those columns existed —
// covers BOTH places a song lives: standalone rows on the Songs sheet, and
// the HitSongsDetails JSON embedded in each Movies row (songs Gemini
// discovered as part of reviewing the film itself, never added to Songs
// separately). Unlike backfillSongPosters() (a cheap TMDB title search),
// this re-runs the full grounded Gemini review per song — much slower, so
// the two sources share one combined per-run budget to stay well under
// Apps Script's execution time limit. Re-run the menu item (or let the
// auto-backfill trigger below keep going) to pick up where it left off.
//
// Trivia (not "raaga && trivia") is what marks a song as already handled
// in both sources — a real raaga is genuinely rare (most film songs aren't
// based on one), so gating on both fields would re-run Gemini forever on
// every song that legitimately has no raaga. Trivia almost always comes
// back with something for a real song, so it's the more reliable
// "already tried" signal.
function backfillSongRaagaTrivia() {
  const MAX_PER_RUN = 15;
  const standalone = backfillStandaloneSongsRaagaTrivia_(MAX_PER_RUN);
  const movieLinked = backfillMovieHitSongsRaagaTrivia_(MAX_PER_RUN - standalone.used);

  const updated = standalone.used + movieLinked.used;
  const remaining = standalone.remaining + movieLinked.remaining;
  const msg = remaining > 0
    ? "Filled raaga/trivia for " + updated + " song(s) (" + standalone.used + " standalone, " + movieLinked.used + " movie-linked). " + remaining + " more remain — run this again to continue."
    : "Filled raaga/trivia for " + updated + " song(s). Every song — standalone and movie-linked — now has this data.";
  SpreadsheetApp.getActive().toast(msg, "GMDB", 8);
  return remaining; // used by the auto-backfill trigger below to know when to stop
}

// Standalone-song half of backfillSongRaagaTrivia() — the Songs sheet.
// Processes at most `budget` songs; returns how many it actually updated
// and how many (across the whole sheet, not just this run) still remain.
function backfillStandaloneSongsRaagaTrivia_(budget) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
  if (!sheet) return { used: 0, remaining: 0 };
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { used: 0, remaining: 0 };

  const data = sheet.getRange(2, 1, lastRow - 1, 13).getValues(); // Title..Arrangement
  const eligible = [];
  data.forEach((row, i) => {
    const title = row[0], score = row[6], trivia = row[11], arrangement = row[12];
    // Both fields present = fully done. A song with trivia but no
    // arrangement (added before this field existed) is still eligible, so
    // it gets picked up on the next run — which also refreshes its trivia
    // to the shorter 1-2 fact version as a side effect.
    if (title && score && !(trivia && arrangement)) eligible.push(i);
  });

  let updated = 0;
  for (let k = 0; k < eligible.length && updated < budget; k++) {
    const i = eligible[k];
    const row = i + 2;
    const title = data[i][0], movie = data[i][1], raaga = data[i][10], existingWhyHit = data[i][7];
    try {
      const review = getGeminiSongReview_(String(title), movie ? String(movie) : "", existingWhyHit ? String(existingWhyHit) : "");
      if (review && review.found) {
        if (!raaga && review.raaga) sheet.getRange(row, 11).setValue(review.raaga);
        // A real song's trivia/arrangement coming back genuinely empty is
        // rare enough that leaving the cell blank (and letting a future
        // run retry it) is a better tradeoff than writing a placeholder
        // value into a field the site displays verbatim.
        if (review.trivia) sheet.getRange(row, 12).setValue(stripCitationMarkers_(review.trivia));
        if (review.arrangement) sheet.getRange(row, 13).setValue(stripCitationMarkers_(review.arrangement));
        updated++;
      }
    } catch (err) {
      Logger.log("Raaga/trivia backfill failed for '" + title + "': " + err);
    }
    Utilities.sleep(500);
  }
  return { used: updated, remaining: eligible.length - updated };
}

// Movie-linked half of backfillSongRaagaTrivia() — songs that only exist
// inside a movie's own HitSongsDetails JSON (column 42), never added to
// the Songs sheet separately. Same budget/eligibility pattern as the
// standalone half above, just reading/writing a JSON blob per row instead
// of dedicated columns.
function backfillMovieHitSongsRaagaTrivia_(budget) {
  if (budget <= 0) return { used: 0, remaining: countEligibleMovieHitSongs_() };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  if (!sheet) return { used: 0, remaining: 0 };
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return { used: 0, remaining: 0 };

  const titles = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const hitSongsRaw = sheet.getRange(2, 42, lastRow - 1, 1).getValues();
  const parsed = hitSongsRaw.map(r => {
    try {
      const arr = JSON.parse(r[0] || "[]");
      return Array.isArray(arr) ? arr : [];
    } catch (e) { return []; }
  });

  const eligible = [];
  parsed.forEach((details, rowIdx) => {
    details.forEach((d, songIdx) => {
      // Same "both fields present = done" rule as the standalone half —
      // a song with trivia but no arrangement (added before that field
      // existed) is still eligible.
      if (d && d.title && !(d.trivia && d.arrangement)) eligible.push({ rowIdx, songIdx });
    });
  });

  let updated = 0;
  const touchedRows = new Set();
  for (let k = 0; k < eligible.length && updated < budget; k++) {
    const { rowIdx, songIdx } = eligible[k];
    const d = parsed[rowIdx][songIdx];
    const movieTitle = titles[rowIdx][0];
    try {
      const review = getGeminiSongReview_(String(d.title), String(movieTitle), d.whyHit ? String(d.whyHit) : "");
      if (review && review.found) {
        if (!d.raaga && review.raaga) d.raaga = review.raaga;
        if (review.trivia) d.trivia = stripCitationMarkers_(review.trivia);
        if (review.arrangement) d.arrangement = stripCitationMarkers_(review.arrangement);
        touchedRows.add(rowIdx);
        updated++;
      }
    } catch (err) {
      Logger.log("Movie hit-song raaga/trivia backfill failed for '" + d.title + "' (" + movieTitle + "): " + err);
    }
    Utilities.sleep(500);
  }
  touchedRows.forEach(rowIdx => {
    sheet.getRange(rowIdx + 2, 42).setValue(JSON.stringify(parsed[rowIdx]));
  });
  return { used: updated, remaining: eligible.length - updated };
}

// Cheap count-only pass (no API calls) used when the standalone backfill
// already used up the whole per-run budget — still need an accurate
// "remaining" total so the auto-backfill trigger doesn't stop early.
function countEligibleMovieHitSongs_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  if (!sheet) return 0;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const hitSongsRaw = sheet.getRange(2, 42, lastRow - 1, 1).getValues();
  let count = 0;
  hitSongsRaw.forEach(r => {
    try {
      const arr = JSON.parse(r[0] || "[]");
      if (Array.isArray(arr)) count += arr.filter(d => d && d.title && !(d.trivia && d.arrangement)).length;
    } catch (e) { /* skip unparsable */ }
  });
  return count;
}

// Flags songs whose Raaga/Trivia LOOK like they may have been
// contaminated by an unrelated, similarly-titled classical composition —
// the exact failure mode confirmed on "Ninnukori Varnam" (Raaga said
// "Kalyani" while its own Why It's a Hit said "Mohanam raga" in passing,
// and Trivia falsely credited it to Swathi Thirunal, an unrelated
// composer). Doesn't touch or overwrite any existing data — a cheap
// ungrounded Gemini call per song checks for an internal contradiction or
// an implausible attribution, and anything flagged gets written to a
// "Raaga Audit" sheet tab (created if missing) for a human to review and
// correct by hand, since there's no reliable way to know which of two
// conflicting claims (if either) is actually right from here.
//
// Both clean and flagged results get logged to that tab so a song is
// never re-checked twice — run the menu item again to keep working
// through whatever's left (capped per run since these are individually
// fast/cheap, but the catalog can still be large).
function auditSongRaagaTriviaConsistency() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let auditSheet = ss.getSheetByName("Raaga Audit");
  if (!auditSheet) {
    auditSheet = ss.insertSheet("Raaga Audit");
    auditSheet.getRange(1, 1, 1, 6).setValues([["Title", "Movie", "Raaga", "Trivia", "Status", "Reason"]]);
  }
  const auditLastRow = auditSheet.getLastRow();
  const alreadyChecked = new Set();
  if (auditLastRow >= 2) {
    const norm = s => String(s || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, "");
    auditSheet.getRange(2, 1, auditLastRow - 1, 1).getValues().forEach(r => alreadyChecked.add(norm(r[0])));
  }
  const norm = s => String(s || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, "");

  const candidates = []; // {title, movie, whyHit, raaga, trivia}
  const songsSheet = ss.getSheetByName("Songs");
  if (songsSheet) {
    const lastRow = songsSheet.getLastRow();
    if (lastRow >= 2) {
      songsSheet.getRange(2, 1, lastRow - 1, 13).getValues().forEach(row => {
        const title = row[0], movie = row[1], whyHit = row[7], raaga = row[10], trivia = row[11];
        if (title && whyHit && (raaga || trivia) && !alreadyChecked.has(norm(title))) {
          candidates.push({ title: String(title), movie: movie ? String(movie) : "", whyHit: String(whyHit), raaga: raaga ? String(raaga) : "", trivia: trivia ? String(trivia) : "" });
        }
      });
    }
  }
  const moviesSheet = ss.getSheetByName("Movies");
  if (moviesSheet) {
    const lastRow = moviesSheet.getLastRow();
    if (lastRow >= 2) {
      const titles = moviesSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const hitSongsRaw = moviesSheet.getRange(2, 42, lastRow - 1, 1).getValues();
      titles.forEach((t, i) => {
        let details;
        try { details = JSON.parse(hitSongsRaw[i][0] || "[]"); } catch (e) { return; }
        if (!Array.isArray(details)) return;
        details.forEach(d => {
          if (d && d.title && d.whyHit && (d.raaga || d.trivia) && !alreadyChecked.has(norm(d.title))) {
            candidates.push({ title: String(d.title), movie: String(t[0] || ""), whyHit: String(d.whyHit), raaga: d.raaga ? String(d.raaga) : "", trivia: d.trivia ? String(d.trivia) : "" });
          }
        });
      });
    }
  }

  const MAX_PER_RUN = 30;
  const rowsToAppend = [];
  let flagged = 0, checked = 0;
  for (let i = 0; i < candidates.length && checked < MAX_PER_RUN; i++) {
    const c = candidates[i];
    let result;
    try {
      result = checkSongDataConsistency_(c.title, c.movie, c.whyHit, c.raaga, c.trivia);
    } catch (err) {
      Logger.log("Consistency check failed for '" + c.title + "': " + err);
      continue;
    }
    checked++;
    const suspicious = !!(result && result.suspicious);
    if (suspicious) flagged++;
    rowsToAppend.push([c.title, c.movie, c.raaga, c.trivia, suspicious ? "FLAGGED" : "clean", suspicious ? (result.reason || "") : ""]);
  }

  if (rowsToAppend.length) {
    auditSheet.getRange(auditSheet.getLastRow() + 1, 1, rowsToAppend.length, 6).setValues(rowsToAppend);
  }

  const remaining = candidates.length - checked;
  const msg = remaining > 0
    ? "Checked " + checked + " song(s), flagged " + flagged + ". " + remaining + " more remain — run this again to continue. See the 'Raaga Audit' tab."
    : "Checked " + checked + " song(s), flagged " + flagged + ". Every song with a raaga/trivia has now been audited — see the 'Raaga Audit' tab.";
  SpreadsheetApp.getActive().toast(msg, "GMDB", 10);
}

// Cheap, ungrounded consistency check for one song's already-written
// Raaga/Trivia against its own Why It's a Hit text — used only by the
// audit above, never to generate or overwrite data itself.
function checkSongDataConsistency_(title, movie, whyHit, raaga, trivia) {
  const movieClause = movie ? ` (from the film "${movie}")` : "";
  const prompt = `You are fact-checking data already written about the real Indian film song "${title}"${movieClause} for internal contradictions or contamination from a DIFFERENT, unrelated composition that happens to share a similar title (common with Carnatic-influenced film songs, which can share a title with an older classical kriti/varnam/devotional piece by someone like Swathi Thirunal or Tyagaraja).

Why it's a hit (already established): "${whyHit}"
Raaga on file: "${raaga || "(none)"}"
Trivia on file: "${trivia || "(none)"}"

Check for:
- The Raaga on file contradicting a different raga name mentioned in the "Why it's a hit" text.
- The Trivia making a claim (composer, era, origin) that sounds like it belongs to an unrelated older classical piece rather than this specific film song.
- Any other obvious internal contradiction between these fields.

Return ONLY valid JSON, no markdown, no backticks:
{
  "suspicious": true or false,
  "reason": "if suspicious, ONE short sentence naming the specific contradiction. Empty string if not suspicious."
}`;

  const url = geminiUrl_(GEMINI_LITE_MODEL);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.1, thinkingConfig: { thinkingLevel: "LOW" } }
  };
  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = response.getResponseCode();
  const bodyText = response.getContentText();
  if (code !== 200) throw new Error("Consistency check HTTP " + code + ": " + bodyText.slice(0, 200));
  const data = JSON.parse(bodyText);
  const cand = data.candidates && data.candidates[0];
  if (!cand || !cand.content || !cand.content.parts || !cand.content.parts[0]) {
    throw new Error("Consistency check: empty/filtered response for '" + title + "'");
  }
  return parseGeminiJsonObject_(cand.content.parts[0].text || "");
}

// On-demand single-song version of the two backfill halves above — finds
// ONE song by title (Songs sheet first, then every movie's HitSongsDetails)
// and fills in whatever's still blank via a single Gemini call, instead of
// waiting for the batch job's turn. Called from the frontend the moment a
// song detail page opens and notices it's missing this data (see
// openSongDetailObj() / patchSongExtras() in index.html).
//
// Already-complete (raaga isn't required — it's often legitimately blank)
// returns immediately with no API call. A song not found anywhere, or one
// Gemini can't confidently re-identify, returns {found:false}.
function refreshSongExtras_(title, movieHint) {
  if (!title) return { found: false };
  const norm = s => String(s || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, "");
  const wanted = norm(title);

  const songsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
  if (songsSheet) {
    const lastRow = songsSheet.getLastRow();
    if (lastRow >= 2) {
      const data = songsSheet.getRange(2, 1, lastRow - 1, 13).getValues();
      for (let i = 0; i < data.length; i++) {
        if (norm(data[i][0]) !== wanted) continue;
        const row = i + 2;
        const raaga = data[i][10], trivia = data[i][11], arrangement = data[i][12];
        if (trivia && arrangement) return { found: true, raaga: raaga || "", trivia, arrangement };
        const movie = data[i][1] ? String(data[i][1]) : (movieHint || "");
        const review = getGeminiSongExtras_(String(data[i][0]), movie, data[i][7] ? String(data[i][7]) : "");
        if (!review || !review.found) return { found: false };
        const newTrivia = trivia || stripCitationMarkers_(review.trivia || "");
        const newArrangement = arrangement || stripCitationMarkers_(review.arrangement || "");
        const newRaaga = raaga || review.raaga || "";
        if (!raaga && newRaaga) songsSheet.getRange(row, 11).setValue(newRaaga);
        if (!trivia && newTrivia) songsSheet.getRange(row, 12).setValue(newTrivia);
        if (!arrangement && newArrangement) songsSheet.getRange(row, 13).setValue(newArrangement);
        return { found: true, raaga: newRaaga, trivia: newTrivia, arrangement: newArrangement };
      }
    }
  }

  const moviesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  if (moviesSheet) {
    const lastRow = moviesSheet.getLastRow();
    if (lastRow >= 2) {
      const titles = moviesSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const hitSongsRaw = moviesSheet.getRange(2, 42, lastRow - 1, 1).getValues();
      for (let i = 0; i < titles.length; i++) {
        let details;
        try { details = JSON.parse(hitSongsRaw[i][0] || "[]"); } catch (e) { continue; }
        if (!Array.isArray(details)) continue;
        for (let j = 0; j < details.length; j++) {
          const d = details[j];
          if (!d || norm(d.title) !== wanted) continue;
          if (d.trivia && d.arrangement) return { found: true, raaga: d.raaga || "", trivia: d.trivia, arrangement: d.arrangement };
          const movieTitle = String(titles[i][0]);
          const review = getGeminiSongExtras_(String(d.title), movieTitle, d.whyHit ? String(d.whyHit) : "");
          if (!review || !review.found) return { found: false };
          if (!d.raaga && review.raaga) d.raaga = review.raaga;
          if (!d.trivia && review.trivia) d.trivia = stripCitationMarkers_(review.trivia);
          if (!d.arrangement && review.arrangement) d.arrangement = stripCitationMarkers_(review.arrangement);
          moviesSheet.getRange(i + 2, 42).setValue(JSON.stringify(details));
          return { found: true, raaga: d.raaga || "", trivia: d.trivia || "", arrangement: d.arrangement || "" };
        }
      }
    }
  }

  return { found: false };
}

const AUTO_BACKFILL_TRIGGER_HANDLER = "autoBackfillSongRaagaTriviaTick_";

// One-click way to backfill EVERY existing song instead of manually
// re-clicking "Backfill song raaga & trivia" over and over — sets up a
// recurring time-based trigger that runs one batch every 10 minutes
// (spaced out since each batch can itself take a few minutes) until
// backfillSongRaagaTrivia() reports nothing left, then removes itself.
// Safe to click again later — it just picks up any newly-added songs.
function startAutoBackfillSongRaagaTrivia() {
  stopAutoBackfillSongRaagaTrivia();
  ScriptApp.newTrigger(AUTO_BACKFILL_TRIGGER_HANDLER).timeBased().everyMinutes(10).create();
  SpreadsheetApp.getActive().toast("Started — backfilling every song's raaga/trivia in the background, a batch every ~10 min. This will keep making Gemini calls until it's done, so it may take a while for a large catalog. Runs even if you close this sheet.", "GMDB", 10);
  autoBackfillSongRaagaTriviaTick_(); // kick off the first batch now instead of waiting 10 min
}

// Removes the recurring trigger without touching any data already filled
// in — use this to cancel an in-progress auto-backfill early.
function stopAutoBackfillSongRaagaTrivia() {
  const triggers = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === AUTO_BACKFILL_TRIGGER_HANDLER);
  triggers.forEach(t => ScriptApp.deleteTrigger(t));
  return triggers.length;
}

function autoBackfillSongRaagaTriviaTick_() {
  const remaining = backfillSongRaagaTrivia();
  if (remaining <= 0) {
    stopAutoBackfillSongRaagaTrivia();
    SpreadsheetApp.getActive().toast("Auto-backfill complete — every song now has raaga/trivia data (where available). The background job has stopped itself.", "GMDB", 10);
  }
}

// =============================================
// SPOTIFY — real, searchable song index for the Add-a-Song suggestions
// dropdown (mirrors how TMDB backs the Add-Movie dropdown). Gemini
// identify (below) can only confirm one exact, complete title from its own
// memory — it has no index to search, so a few letters gets nothing. This
// is what actually lets someone type a few letters and see several real
// candidate songs, the way movie search already works.
// =============================================

// Client-Credentials OAuth (app-only, no user login) — cached in
// CacheService so we're not re-authenticating on every keystroke. Spotify
// tokens last ~1hr; refreshed a minute early to avoid edge-of-expiry 401s.
function getSpotifyToken_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("spotify_token");
  if (cached) return cached;

  const creds = Utilities.base64Encode(SPOTIFY_CLIENT_ID + ":" + SPOTIFY_CLIENT_SECRET);
  const response = UrlFetchApp.fetch("https://accounts.spotify.com/api/token", {
    method: "post",
    headers: { "Authorization": "Basic " + creds },
    contentType: "application/x-www-form-urlencoded",
    payload: "grant_type=client_credentials",
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) {
    throw new Error("Spotify auth HTTP " + response.getResponseCode() + ": " + response.getContentText().slice(0, 200));
  }
  const data = JSON.parse(response.getContentText());
  const ttl = Math.max(60, Number(data.expires_in || 3600) - 60);
  cache.put("spotify_token", data.access_token, ttl);
  return data.access_token;
}

// Real track search — returns several candidates, same shape purpose as
// the TMDB suggestions list for movies. market=IN just controls stream
// availability, not language/origin, so results aren't filtered to Indian
// film songs specifically — same philosophy as manual Add Movie already
// allowing any language and trusting the person to pick the right result.
function searchSpotifySongs_(query) {
  const token = getSpotifyToken_();
  const url = "https://api.spotify.com/v1/search?type=track&market=IN&limit=10&q=" + encodeURIComponent(query);
  const response = UrlFetchApp.fetch(url, {
    headers: { "Authorization": "Bearer " + token },
    muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) {
    throw new Error("Spotify search HTTP " + response.getResponseCode() + ": " + response.getContentText().slice(0, 200));
  }
  const data = JSON.parse(response.getContentText());
  const tracks = (data.tracks && data.tracks.items) || [];
  return tracks.map(t => ({
    title: t.name,
    // Indian film soundtrack albums on Spotify are almost always named
    // after the film itself, and the album cover is very often literally
    // the movie poster — this doubles as a poster source, not just a
    // movie-name guess (see SongPosterHint in doPost).
    movie: (t.album && t.album.name) || "",
    year: (t.album && t.album.release_date) ? t.album.release_date.slice(0, 4) : "",
    artists: (t.artists || []).map(a => a.name).join(", "),
    poster: (t.album && t.album.images && t.album.images[0]) ? t.album.images[0].url : "",
    spotifyUrl: (t.external_urls && t.external_urls.spotify) || ""
  }));
}

// Album cover from Spotify for a song with no movie poster (independent
// singles, albums, indie tracks — e.g. "Kalyani"). Picks the result whose
// track name matches the song and, when artists are known, shares one of
// them. Returns "" if nothing fits or Spotify isn't reachable.
function spotifyCoverForSong_(songTitle, artists) {
  const norm = x => String(x || "").toLowerCase().replace(/\(.*?\)|\[.*?\]/g, "").replace(/[^a-z0-9]+/g, "");
  const want = norm(songTitle);
  if (!want) return "";
  const artistList = String(artists || "").split(/,|&| and /i).map(a => norm(a)).filter(a => a.length >= 3);
  try {
    const q = "track:" + songTitle + (artistList.length ? " " + String(artists).split(/,|&/)[0].trim() : "");
    let results = searchSpotifySongs_(q);
    if (!results.length) results = searchSpotifySongs_(songTitle);
    const titleOk = r => { const t = norm(r.title); return t === want || t.indexOf(want) === 0 || want.indexOf(t) === 0; };
    const artistOk = r => !artistList.length || artistList.some(a => norm(r.artists).indexOf(a) !== -1);
    // Prefer the original: exact title, most shared artists; remixes, lo-fi,
    // slowed/reverb, covers, karaoke and instrumentals go to the back.
    const rawNorm = x => String(x || "").toLowerCase().replace(/[^a-z0-9]+/g, "");
    const scoreOf = r => (rawNorm(r.title) === rawNorm(songTitle) ? 3 : 0) +
      artistList.filter(a => norm(r.artists).indexOf(a) !== -1).length -
      (/remix|lo-?fi|slowed|reverb|cover|karaoke|instrumental|version|mashup/i.test(r.title) ? 5 : 0);
    const best = results.filter(r => r.poster && titleOk(r) && artistOk(r))
      .sort((a, b) => scoreOf(b) - scoreOf(a))[0];
    return best ? best.poster : "";
  } catch (err) {
    Logger.log("spotifyCoverForSong_ failed for '" + songTitle + "': " + err);
    return "";
  }
}

function addSongEntry_(songTitle, movieHint, posterHint) {
  if (!songTitle) return;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
  if (!sheet) {
    Logger.log("No 'Songs' sheet tab found — skipping song add for '" + songTitle + "'.");
    return;
  }

  const lastRow = sheet.getLastRow();
  const existingTitles = lastRow >= 2
    ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(r => String(r[0]).trim().toLowerCase())
    : [];
  if (existingTitles.indexOf(songTitle.toLowerCase()) !== -1) return; // already have it

  let review;
  try {
    review = getGeminiSongReview_(songTitle, movieHint);
  } catch (err) {
    Logger.log("Song review failed for '" + songTitle + "': " + err);
    return;
  }
  // Only write a row when Gemini could confidently identify a real song
  // (film or devotional/classical) with a real score — an inconclusive
  // result silently produces nothing rather than a broken/empty entry, same
  // philosophy as a below-threshold movie candidate getting dropped instead
  // of kept.
  if (!review || !review.found || !(Number(review.score) > 0)) {
    Logger.log("Song review inconclusive for '" + songTitle + "': " + JSON.stringify(review));
    return;
  }

  // Real film poster (TMDB) preferred when it's actually found; otherwise
  // fall back to the Spotify album art carried through from the
  // suggestions dropdown, which for a film soundtrack is very often
  // literally the movie poster anyway. Skip the TMDB lookup entirely when
  // there's no real movie to search for (see isRealMovieTitle_) — searching
  // for "N/A" can return an unrelated film's poster instead of nothing.
  const poster = (isRealMovieTitle_(review.movie) ? tmdbPosterForMovie_(review.movie, review.year) : "") || posterHint ||
    spotifyCoverForSong_(review.title || songTitle, review.singers || review.musicDirector) || "";

  const newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, 1, 1, 13).setValues([[
    review.title || songTitle,
    review.movie || "",
    review.year || "",
    review.musicDirector || "",
    stripCitationMarkers_(review.singers || ""),
    review.language || "",
    Number(review.score).toFixed(1),
    stripCitationMarkers_(review.whyHit || ""),
    new Date(),
    poster,
    review.raaga || "",
    stripCitationMarkers_(review.trivia || ""),
    stripCitationMarkers_(review.arrangement || "")
  ]]);
}

// =============================================
// Triggered on cell edit — mirrors fillMovieData for the Movies sheet, so
// typing a song title into column A of the Songs sheet works the same way
// as typing a movie title does: runs it through the review pipeline and
// fills the rest of that same row in place, instead of only working
// through the website's "Get It Reviewed" flow.
//
// SETUP (one-time, in the Apps Script editor): Triggers (clock icon) →
// Add Trigger → function: fillSongData → event source: From spreadsheet →
// event type: On edit → Save. This is separate from the existing Movies
// trigger — both fire on every edit anywhere in the workbook, which is why
// each checks e.range.getSheet().getName() before doing anything.
// =============================================
function fillSongData(e) {
  if (!e || !e.range) return;
  if (e.range.getSheet().getName() !== "Songs") return;

  const sheet = e.range.getSheet();

  // Pasting several song titles at once fires one edit event spanning all
  // the pasted rows — process each row separately, same as fillMovieData.
  if (e.range.getNumRows() > 1 && e.range.getColumn() === 1) {
    const startRow = e.range.getRow();
    const numRows = e.range.getNumRows();
    for (let r = startRow; r < startRow + numRows; r++) {
      if (r === 1) continue; // header
      const rowTitle = sheet.getRange(r, 1).getValue();
      if (rowTitle) {
        try {
          fillSongData({ range: sheet.getRange(r, 1) });
        } catch (err) {
          Logger.log("Song paste-fill failed for row " + r + ": " + err);
        }
        Utilities.sleep(500);
      }
    }
    return;
  }

  if (e.range.getColumn() !== 1) return;
  if (e.range.getRow() === 1) return;

  const row = e.range.getRow();
  const title = String(sheet.getRange(row, 1).getValue()).trim();
  if (!title) return;

  // addSongEntry_() (the website's add flow) writes all 10 columns of a row
  // in one setValues() call, which ALSO fires this same installable trigger
  // — by the time it fires the row already has a score, so this correctly
  // no-ops instead of double-reviewing it. Also skip a title that's already
  // scored on some OTHER row, so retyping the same song twice doesn't burn
  // a second Gemini call. forceRescore (set by the "Re-score selected song"
  // menu item) bypasses both — someone explicitly asking to re-score a row
  // should always run, not get silently skipped.
  const forceRescore = !!(e && e.forceRescore);
  const existingScore = sheet.getRange(row, 7).getValue();
  if (existingScore && !forceRescore) return;
  if (!forceRescore) {
    const lastRow = sheet.getLastRow();
    const otherTitles = lastRow >= 2
      ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().map((r, i) => ({ t: String(r[0]).trim().toLowerCase(), row: i + 2 }))
      : [];
    const dupe = otherTitles.find(o => o.row !== row && o.t === title.toLowerCase());
    if (dupe && sheet.getRange(dupe.row, 7).getValue()) {
      SpreadsheetApp.getActive().toast("\"" + title + "\" is already scored on row " + dupe.row + ".", "GMDB", 6);
      return;
    }
  }

  SpreadsheetApp.getActive().toast("Reviewing song: " + title, "GMDB", 6);

  let review;
  try {
    review = getGeminiSongReview_(title);
  } catch (err) {
    Logger.log("Song review failed for '" + title + "': " + err);
    return;
  }
  if (!review || !review.found || !(Number(review.score) > 0)) {
    Logger.log("Song review inconclusive for '" + title + "': " + JSON.stringify(review));
    SpreadsheetApp.getActive().toast("Couldn't confidently identify/score \"" + title + "\".", "GMDB", 6);
    return;
  }

  // Same placeholder-movie guard as addSongEntry_ — searching TMDB for a
  // movie literally titled "N/A" can return a wrong, unrelated poster.
  // No movie poster (independent single, or TMDB has none) → Spotify album cover.
  const poster = (isRealMovieTitle_(review.movie) ? tmdbPosterForMovie_(review.movie, review.year) : "") ||
    spotifyCoverForSong_(review.title || title, stripCitationMarkers_(review.singers || "") || review.musicDirector);

  sheet.getRange(row, 1, 1, 13).setValues([[
    review.title || title,
    review.movie || "",
    review.year || "",
    review.musicDirector || "",
    stripCitationMarkers_(review.singers || ""),
    review.language || "",
    Number(review.score).toFixed(1),
    stripCitationMarkers_(review.whyHit || ""),
    new Date(),
    poster,
    review.raaga || "",
    stripCitationMarkers_(review.trivia || ""),
    stripCitationMarkers_(review.arrangement || "")
  ]]);
}

// Fill the next song row that has a title but no score yet — same "next
// blank" pattern as refreshOneBlankMovie, for the 🎬 GMDB menu.
function refreshOneBlankSong() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No 'Songs' sheet tab found.");
    return;
  }
  const lastRow = sheet.getLastRow();
  for (let row = 2; row <= lastRow; row++) {
    const title = sheet.getRange(row, 1).getValue();
    const score = sheet.getRange(row, 7).getValue();
    if (title && !score) {
      fillSongData({ range: sheet.getRange(row, 1) });
      SpreadsheetApp.getActive().toast("Filled: " + title, "GMDB", 5);
      return;
    }
  }
  SpreadsheetApp.getActive().toast("No blank songs found!", "GMDB", 5);
}

// Re-score ONE song: click any cell in that song's row first, then run
// this — same pattern as rescoreOneMovie, for the 🎬 GMDB menu.
function rescoreOneSong() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
  if (!sheet) {
    SpreadsheetApp.getUi().alert("No 'Songs' sheet tab found.");
    return;
  }
  const activeRange = SpreadsheetApp.getActiveRange();
  const row = activeRange ? activeRange.getRow() : 0;

  if (row < 2 || activeRange.getSheet().getName() !== "Songs") {
    SpreadsheetApp.getUi().alert("Click a cell in the song's row (on the Songs tab) first, then run this again.");
    return;
  }

  const title = sheet.getRange(row, 1).getValue();
  if (!title) {
    SpreadsheetApp.getUi().alert("Row " + row + " has no title.");
    return;
  }

  try {
    fillSongData({ range: sheet.getRange(row, 1), forceRescore: true });
    SpreadsheetApp.getActive().toast("Re-scored: " + title, "GMDB", 6);
  } catch (err) {
    SpreadsheetApp.getUi().alert("Re-score failed for row " + row + ":\n\n" + err);
  }
}

// Lightweight, dedicated Gemini call for a standalone song review — same
// weighted scoring methodology as hitSongsDetails in getGeminiMovieReview
// (melody 40%, vocals 25%, lyrics 20%, replay value 15%), but resolves the
// song's own movie/album via live search first instead of assuming one's
// already known, since this is invoked with just a bare song title.
//
// movieHint is optional — set when this request came via the frontend's
// identify-confirm step (identifyGeminiSong_ found a match and the person
// confirmed it). identifyGeminiSong_ doesn't use Google Search grounding
// (see its own comment for why), so it can occasionally confirm a song
// this GROUNDED call then can't independently verify on a bare, ambiguous
// title — passing along which film identify found narrows the search onto
// the same song instead of leaving this call to re-search cold.
function getGeminiSongReview_(songTitle, movieHint, existingWhyHit) {
  const hintClause = movieHint ? ` (likely from the film "${movieHint}")` : "";
  // Only passed by the raaga/trivia/arrangement backfill re-running this
  // on an ALREADY-reviewed song — a fresh call here can otherwise name a
  // different raga than what the song's existing "why it's a hit" already
  // mentioned in passing, producing a visible contradiction on the same
  // page. A brand-new song has no existing text to be consistent with, so
  // this is empty for that case.
  const consistencyClause = existingWhyHit
    ? `\n\nFor context, here is what was already established about this song: "${existingWhyHit}"\nIf that already names a specific raga, use EXACTLY that same name for raaga below — do not contradict it with a different one. If it doesn't mention one, only name a raga if you are independently confident.`
    : "";
  const prompt = `Using Google Search, identify the real Indian song titled "${songTitle}"${hintClause} and review it. This can be either a film song, OR a well-known Indian devotional/classical composition (a bhajan, kriti, shloka, or Carnatic/Hindustani classical piece) that isn't from any film.${consistencyClause}

STRICT RULES:
- Only proceed if you can confidently identify a REAL song from an Indian film, OR a real, well-known Indian devotional/classical composition (Tamil, Telugu, Hindi, Malayalam, Kannada, Bengali, Marathi, Punjabi, Sanskrit, etc.) — not a generic/non-Indian song, not a guess.
- If you cannot confidently identify it, return exactly {"found": false} and nothing else.
- Many Carnatic-influenced film songs share a title, or a near-identical title, with an older, unrelated traditional composition (a kriti, varnam, or devotional piece by a classical composer like Swathi Thirunal, Tyagaraja, etc.) that has nothing to do with the film — and the reverse also happens, where a devotional/classical piece shares a title with an unrelated film song. Every field below must describe THIS SPECIFIC SONG (the one actually named above, film or devotional) — never a composer attribution, raga claim, or fact that actually belongs to that other, similarly-titled piece. If you can't clearly separate the two, leave the relevant field (especially raaga and trivia) blank rather than mixing them.

If found, return ONLY valid JSON, no markdown, no backticks:
{
  "found": true,
  "title": "official song title",
  "movie": "the film it's from — leave this blank if it's a devotional/classical piece not tied to any film",
  "year": "YYYY",
  "musicDirector": "composer/music director name (or the composer of a devotional/classical piece)",
  "singers": "the actual playback singer(s) or performer(s) who performed it, comma-separated if more than one — not the music director and not the on-screen actor unless they genuinely sang it themselves. Leave blank if you genuinely can't find this, don't guess.",
  "language": "Tamil/Telugu/Hindi/Malayalam/Kannada/Bengali/Marathi/Punjabi/Sanskrit/etc.",
  "score": "a single number 0.0-10.0 with one decimal place, computed as a weighted blend of melody (40%), vocals/rendition (25%), lyrics (20%), and replay value (15%) — judge each dimension using whatever's actually known about the song (chart/streaming performance, critic or audience commentary, its role in the film, or its standing as a devotional/classical rendition)",
  "whyHit": "ONE sentence, MAXIMUM 20 WORDS, explaining this song's specific appeal — be specific to THIS song, not a generic 'catchy tune, great vibes' description",
  "raaga": "the specific Carnatic or Hindustani raga this song is genuinely composed in or based on, if one is actually documented/known (common for Tamil, Telugu, Kannada, and classical-influenced Hindi film music) — e.g. 'Shanmukhapriya', 'Kalyani', 'Yaman'. Leave completely blank if the song isn't known to be based on a specific named raga — do NOT guess or name one just because the song sounds classical.",
  "trivia": "1-2 short, factual, interesting facts about THIS song specifically — ONE short sentence each, under 15 words — separated by ' | ' (pipe). Pick the single most interesting angle: recording, chart performance, awards, notable covers/remixes, picturization, or cultural impact. Only include facts you're reasonably confident are true; leave blank rather than inventing any.",
  "arrangement": "2 sentences, MAXIMUM 40 WORDS TOTAL, describing THIS song's actual musical arrangement and sound — the specific instruments audibly featured (e.g. mridangam, santoor, electric guitar, synth strings, tabla), the genre/production style, and rhythm or tempo character. Be specific to what's actually in THIS song, not a generic 'lush orchestration' description. Leave blank if you're not confident about the actual instrumentation rather than guessing."
}`;

  const url = geminiUrl_(GEMINI_MODEL);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    tools: [{ google_search: {} }],
    generationConfig: { temperature: 0.3 }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = response.getResponseCode();
  const bodyText = response.getContentText();
  if (code !== 200) throw new Error("Gemini song review HTTP " + code + ": " + bodyText.slice(0, 200));
  const data = JSON.parse(bodyText);
  const cand = data.candidates && data.candidates[0];
  if (!cand || !cand.content || !cand.content.parts || !cand.content.parts[0]) {
    throw new Error("Gemini song review: empty/filtered response for '" + songTitle + "'");
  }
  return parseGeminiJsonObject_(cand.content.parts[0].text || "");
}

// Lightweight identify-only counterpart to getGeminiSongReview_ — meant to
// be the FAST live-preview lookup (the frontend calls it on every
// keystroke), so unlike the full review this deliberately does NOT use
// Google Search grounding: the grounded round-trip itself (not the model's
// "thinking", which thinkingLevel LOW keeps short) is what made this
// reliably take 20-30s and look hung. Answering from the model's own
// knowledge instead is a few seconds at most. The tradeoff is it can miss a
// song released after the model's knowledge cutoff or too obscure to know
// off the top of its head — that's fine, since this is just a "does this
// look right?" preview: "Add It Anyway" falls through to the full,
// still-grounded getGeminiSongReview_, which can still resolve it.
function identifyGeminiSong_(songTitle) {
  const prompt = `Identify the real Indian song titled "${songTitle}", using only what you already know. This can be either a film song, OR a well-known Indian devotional/classical composition (a bhajan, kriti, shloka, or Carnatic/Hindustani classical piece) that isn't from any film.

STRICT RULES:
- Only answer if you're confident you know this specific song from memory — a real song from an Indian film, or a real, well-known devotional/classical composition (Tamil, Telugu, Hindi, Malayalam, Kannada, Bengali, Marathi, Punjabi, Sanskrit, etc.), not a generic/non-Indian song, not a guess, not a plausible-sounding fabrication.
- If the title is ambiguous, could match multiple different songs, sounds like it might be a recent release you're not certain about, or you're not genuinely confident — return exactly {"found": false} and nothing else. A missed real song is fine here; a wrong or hallucinated match is not — false positives are far worse than saying you don't know.

If found, return ONLY valid JSON, no markdown, no backticks:
{
  "found": true,
  "title": "official song title",
  "movie": "the film it's from — leave this blank if it's a devotional/classical piece not tied to any film",
  "year": "YYYY",
  "musicDirector": "composer/music director name",
  "singers": "the actual playback singer(s) or performer(s) who performed it, comma-separated if more than one. Leave blank if you genuinely can't recall this, don't guess.",
  "language": "Tamil/Telugu/Hindi/Malayalam/Kannada/Bengali/Marathi/Punjabi/Sanskrit/etc."
}`;

  const url = geminiUrl_(GEMINI_LITE_MODEL);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    // thinkingLevel LOW — no grounding tool here to begin with (see comment
    // above), and disabling thinking too keeps this call as fast as
    // possible since it fires on every keystroke.
    generationConfig: { temperature: 0.2, thinkingConfig: { thinkingLevel: "LOW" } }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = response.getResponseCode();
  const bodyText = response.getContentText();
  if (code !== 200) throw new Error("Gemini song identify HTTP " + code + ": " + bodyText.slice(0, 200));
  const data = JSON.parse(bodyText);
  const cand = data.candidates && data.candidates[0];
  if (!cand || !cand.content || !cand.content.parts || !cand.content.parts[0]) {
    throw new Error("Gemini song identify: empty/filtered response for '" + songTitle + "'");
  }
  return parseGeminiJsonObject_(cand.content.parts[0].text || "");
}

// Lightweight raaga/trivia/arrangement-only counterpart to
// getGeminiSongReview_, for refreshSongExtras_'s on-demand lookup — a
// song already has its score/singers/etc, so re-running the full grounded
// review (search grounding is what makes that call reliably take 10-30s,
// same lesson as identifyGeminiSong_ above) just to fetch 3 extra fields
// was pure waste. Answers from the model's own knowledge instead — a few
// seconds at most — accepting the same tradeoff identify does: it can
// come back empty for something too obscure or recent for the model to
// know off the top of its head. That's fine here specifically because
// it's opportunistic UI polish for an already-scored song, not something
// blocking the review itself — the batch backfill (which DOES use the
// full grounded review, since nothing there is time-sensitive) still
// eventually fills in anything this misses.
function getGeminiSongExtras_(songTitle, movieHint, existingWhyHit) {
  const hintClause = movieHint ? ` (from the film "${movieHint}")` : "";
  // This song was already reviewed once — that earlier pass (a separate
  // Gemini call, possibly grounded, possibly a while ago) may have already
  // named a raga or instrument in passing as part of its "why it's a hit"
  // line. Without seeing that, this call has no way to know it and can
  // independently guess a DIFFERENT raga for the same song — exactly the
  // kind of visible contradiction ("Mohanam" in one place, "Kalyani" in
  // another) that undermines trust in the whole page. Passing it as
  // context and requiring consistency, rather than a fresh independent
  // guess, is cheap insurance against that.
  const consistencyClause = existingWhyHit
    ? `\n\nFor context, here is what was already established about this song: "${existingWhyHit}"\nIf that already names a specific raga, use EXACTLY that same name for raaga below — do not contradict it with a different one. If it doesn't mention one, only name a raga if you are independently confident.`
    : "";
  const prompt = `Using only what you already know (no search), give background details on the real Indian song "${songTitle}"${hintClause}. This may be either a film song, or a devotional/classical composition not from any film.${consistencyClause}

STRICT RULES:
- Only answer if you're confident you know this specific song from memory. If you're not confident, or the title is ambiguous, return exactly {"found": false} and nothing else.
- Many Carnatic-influenced film songs share a title, or a near-identical title, with an older, unrelated traditional composition (a kriti, varnam, or devotional piece by a classical composer like Swathi Thirunal, Tyagaraja, etc.) that is NOT connected to this film at all — and the reverse also happens, where a devotional/classical piece shares a title with an unrelated film song. Every field below must describe THIS SPECIFIC SONG named above (its actual recording/rendition, performers, and context) — never facts, composer attributions, or raga claims that actually belong to that other, similarly-titled piece. If you cannot clearly separate the two, leave the relevant field blank rather than mixing them.

If found, return ONLY valid JSON, no markdown, no backticks:
{
  "found": true,
  "raaga": "the specific Carnatic or Hindustani raga this song is genuinely composed in or based on, if one is actually documented/known — e.g. 'Shanmukhapriya', 'Kalyani', 'Yaman'. Leave completely blank if the song isn't known to be based on a specific named raga, or if you're not certain this is THIS song's raga rather than a different, similarly-titled piece's — do NOT guess.",
  "trivia": "1-2 short, factual, interesting facts about THIS SPECIFIC SONG (its recording/rendition, chart performance, awards, notable covers/remixes, picturization, or cultural/devotional significance) — ONE short sentence each, under 15 words — separated by ' | ' (pipe). Never state a composer or origin that belongs to a different, similarly-titled piece. Only include facts you're reasonably confident are true of THIS song; leave blank rather than inventing or borrowing any.",
  "arrangement": "2 sentences, MAXIMUM 40 WORDS TOTAL, describing THIS song's actual musical arrangement and sound — the specific instruments audibly featured (e.g. mridangam, santoor, electric guitar, synth strings, tabla), the genre/production style, and rhythm or tempo character. Be specific to what's actually in THIS song, not a generic 'lush orchestration' description. Leave blank if you're not confident about the actual instrumentation rather than guessing."
}`;

  const url = geminiUrl_(GEMINI_LITE_MODEL);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.3, thinkingConfig: { thinkingLevel: "LOW" } }
  };

  const response = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = response.getResponseCode();
  const bodyText = response.getContentText();
  if (code !== 200) throw new Error("Gemini song extras HTTP " + code + ": " + bodyText.slice(0, 200));
  const data = JSON.parse(bodyText);
  const cand = data.candidates && data.candidates[0];
  if (!cand || !cand.content || !cand.content.parts || !cand.content.parts[0]) {
    throw new Error("Gemini song extras: empty/filtered response for '" + songTitle + "'");
  }
  return parseGeminiJsonObject_(cand.content.parts[0].text || "");
}


// =============================================
// WEB APP — GET endpoint (health check)
// =============================================
// Escapes text for safe embedding into raw HTML/attributes — needed since
// the share preview page builds HTML directly from sheet data (movie
// titles, takeaways), and an unescaped quote or angle bracket in that text
// could otherwise break the page's markup.
function escapeHtml_(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

// encodeURIComponent deliberately leaves !'()* unescaped, but most chat
// apps' link auto-detection treats a trailing "!" (or similar) as sentence
// punctuation and silently drops it from the clickable link — so a shared
// "?movie=Hi!" URL can arrive as "?movie=Hi" once pasted into
// iMessage/WhatsApp/SMS/etc. Escape those characters too so they survive
// intact. Kept in sync by hand with the identical helper in index.html and
// generate-movie-pages.js.
function encodeURIComponentStrict_(str) {
  return encodeURIComponent(str).replace(/[!'()*]/g, function(c) {
    return "%" + c.charCodeAt(0).toString(16).toUpperCase();
  });
}

function doGet(e) {
  // Server-side poster proxy for the website's Share feature. TMDB's image
  // CDN inconsistently includes the CORS header browsers need to actually
  // READ image bytes via fetch() (a known, longstanding issue on TMDB's
  // end — some cached images have it, some don't). A server-to-server
  // request from Apps Script has no such restriction (CORS is a browser-only
  // rule), so fetching it here and handing back the bytes as base64 is
  // 100% reliable instead of depending on TMDB's luck-of-the-draw caching.
  if (e && e.parameter && e.parameter.action === "posterProxy" && e.parameter.url) {
    try {
      const imgUrl = e.parameter.url;
      // Safety: only allow proxying TMDB's own image domain, never an
      // arbitrary URL someone might pass in.
      if (!/^https:\/\/image\.tmdb\.org\//.test(imgUrl)) {
        return ContentService.createTextOutput(JSON.stringify({ error: "Invalid image URL" }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const resp = UrlFetchApp.fetch(imgUrl, { muteHttpExceptions: true });
      const blob = resp.getBlob();
      const base64 = Utilities.base64Encode(blob.getBytes());
      const mimeType = blob.getContentType() || "image/jpeg";
      return ContentService
        .createTextOutput(JSON.stringify({ data: base64, mimeType: mimeType }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ error: String(err) }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Generates a small, movie-specific HTML page with dynamic Open Graph tags
  // (correct poster + title for THAT film), then redirects a human visitor
  // into the real interactive site. Link-preview bots (iMessage, WhatsApp,
  // etc.) only read the raw <head> tags and don't execute JavaScript or
  // follow the redirect, so they see the correct per-movie preview instead
  // of the site's generic branded card. This replaces manually attaching
  // the poster as a separate file — the link preview itself now carries it.
  if (e && e.parameter && e.parameter.action === "share" && e.parameter.title) {
    try {
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
      const data = sheet.getDataRange().getValues();
      const headers = data[0];
      const titleCol = headers.indexOf("Title");
      const posterCol = headers.indexOf("PosterURL");
      const yearCol = headers.indexOf("Year");
      const takeawayCol = headers.indexOf("Takeaway");
      const wantTitle = String(e.parameter.title).trim().toLowerCase();

      let match = null;
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][titleCol] || "").trim().toLowerCase() === wantTitle) {
          match = data[i];
          break;
        }
      }

      const SITE = "https://masalameterratings.com/";
      const redirectUrl = SITE + "?movie=" + encodeURIComponentStrict_(e.parameter.title);

      // Movie not found — redirect straight through, no special preview.
      if (!match) {
        return HtmlService.createHtmlOutput(
          `<!DOCTYPE html><html><head><meta http-equiv="refresh" content="0;url=${redirectUrl}">
          <script>window.location.href="${redirectUrl}";</script></head><body></body></html>`
        );
      }

      const mTitle = match[titleCol] || "";
      const mYear = match[yearCol] || "";
      const mPoster = match[posterCol] || "";
      const mTakeaway = match[takeawayCol] || "Read the review on Masala Meter.";
      const pageTitle = mTitle + (mYear ? " (" + mYear + ")" : "") + " — Masala Meter";

      const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <title>${escapeHtml_(pageTitle)}</title>
  <meta property="og:title" content="${escapeHtml_(pageTitle)}"/>
  <meta property="og:description" content="${escapeHtml_(mTakeaway)}"/>
  ${mPoster ? `<meta property="og:image" content="${escapeHtml_(mPoster)}"/>` : ""}
  <meta property="og:url" content="${redirectUrl}"/>
  <meta property="og:type" content="website"/>
  <meta name="twitter:card" content="summary_large_image"/>
  <meta name="twitter:title" content="${escapeHtml_(pageTitle)}"/>
  <meta name="twitter:description" content="${escapeHtml_(mTakeaway)}"/>
  ${mPoster ? `<meta name="twitter:image" content="${escapeHtml_(mPoster)}"/>` : ""}
  <meta http-equiv="refresh" content="0;url=${redirectUrl}">
  <script>window.location.href="${redirectUrl}";</script>
</head>
<body>
  <p>Redirecting to <a href="${redirectUrl}">${escapeHtml_(pageTitle)}</a> on Masala Meter…</p>
</body>
</html>`;

      return HtmlService.createHtmlOutput(html);
    } catch (err) {
      // Something went wrong generating the preview — still get the person
      // to the real site rather than showing them a broken page.
      const SITE = "https://masalameterratings.com/";
      const fallbackUrl = SITE + "?movie=" + encodeURIComponentStrict_(e.parameter.title);
      return HtmlService.createHtmlOutput(
        `<!DOCTYPE html><html><head><meta http-equiv="refresh" content="0;url=${fallbackUrl}"></head><body></body></html>`
      );
    }
  }

  // Return movies as JSON for the website
  if (e && e.parameter && e.parameter.action === "ask") {
    return ContentService
      .createTextOutput(JSON.stringify(askMasalaMeter_(e.parameter.q, e.parameter.exclude)))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (e && e.parameter && e.parameter.action === "movies") {
    // This is the single most-hit endpoint on the site — every page load
    // AND every 15-second background poll from every open tab rebuild the
    // exact same JSON from a full Sheet read, even when nothing has
    // changed. CacheService absorbs that duplicate work for a short window.
    // 10s is deliberately shorter than the frontend's 15s poll interval, so
    // a genuine change (a movie added/re-scored) is guaranteed to surface
    // within one polling cycle rather than sitting on stale cache longer
    // than the poll itself would have waited anyway. CacheService values
    // are capped at 100KB each, so the JSON is split across chunk keys
    // (the full catalog is well over that as one string) and reassembled
    // on a cache hit. Any cache read/write failure falls straight through
    // to the original always-live-read behavior — this can only make
    // responses faster, never less correct.
    const CACHE_CHUNK_PREFIX = "MOVIES_JSON_";
    const CACHE_META_KEY = "MOVIES_JSON_META";
    const CACHE_TTL_SECONDS = 10;
    const cache = CacheService.getScriptCache();

    try {
      const metaRaw = cache.get(CACHE_META_KEY);
      if (metaRaw) {
        const meta = JSON.parse(metaRaw);
        const keys = [];
        for (let i = 0; i < meta.count; i++) keys.push(CACHE_CHUNK_PREFIX + i);
        const chunks = cache.getAll(keys);
        if (keys.every(k => chunks[k] != null)) {
          const cachedJson = keys.map(k => chunks[k]).join("");
          return ContentService
            .createTextOutput(cachedJson)
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
    } catch (cacheErr) {
      Logger.log("Movies cache read failed, falling back to a live Sheet read: " + cacheErr);
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    // Exclude internal-only caching columns (SimilarCache / SimilarCacheDate)
    // from the public feed — they're large and not meant for the frontend.
    const internalCols = [SIMILAR_CACHE_COL - 1, SIMILAR_CACHE_DATE_COL - 1];
    const movies = data.slice(1).map(row => {
      const movie = {};
      headers.forEach((h, i) => {
        if (internalCols.indexOf(i) !== -1) return;
        movie[h] = row[i];
      });
      return movie;
    }).filter(m => m.Title);
    const json = JSON.stringify(movies);

    try {
      const CHUNK_SIZE = 90000; // margin under CacheService's 100KB-per-value cap
      const chunkMap = {};
      let count = 0;
      for (let i = 0; i < json.length; i += CHUNK_SIZE) {
        chunkMap[CACHE_CHUNK_PREFIX + count] = json.substring(i, i + CHUNK_SIZE);
        count++;
      }
      cache.putAll(chunkMap, CACHE_TTL_SECONDS);
      cache.put(CACHE_META_KEY, JSON.stringify({ count: count }), CACHE_TTL_SECONDS);
    } catch (cacheErr) {
      Logger.log("Movies cache write failed (non-fatal — this request's own response is unaffected): " + cacheErr);
    }

    return ContentService
      .createTextOutput(json)
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Return standalone song reviews as JSON for the website's Songs section.
  // Lives in its own "Songs" sheet tab — separate from Movies since a song
  // isn't tied to any movie already being in the catalog. Tab may not exist
  // yet on a fresh copy of the sheet, so tolerate that and return [].
  if (e && e.parameter && e.parameter.action === "songs") {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Songs");
    if (!sheet) {
      return ContentService.createTextOutput("[]").setMimeType(ContentService.MimeType.JSON);
    }
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const songs = data.slice(1).map(row => {
      const song = {};
      headers.forEach((h, i) => { song[h] = row[i]; });
      return song;
    }).filter(s => s.Title);
    return ContentService
      .createTextOutput(JSON.stringify(songs))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Real, searchable song suggestions (Spotify) for the Add-a-Song
  // dropdown — several candidates for a few typed letters, the same way
  // action=search backs the Add-Movie dropdown via TMDB. Primary path;
  // identifySong below is the fallback for anything not on Spotify.
  if (e && e.parameter && e.parameter.action === "searchSongs" && e.parameter.q) {
    try {
      const results = searchSpotifySongs_(String(e.parameter.q).trim());
      return ContentService
        .createTextOutput(JSON.stringify(results))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      Logger.log("searchSongs failed for '" + e.parameter.q + "': " + err);
      return ContentService
        .createTextOutput("[]")
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Identify (not score) a song for the Add-a-Song confirm step — fallback
  // for when Spotify's search (above) comes up empty: lets Gemini try to
  // recognize it from memory before falling all the way through to
  // "Add It Anyway" with no confirmation at all.
  if (e && e.parameter && e.parameter.action === "identifySong" && e.parameter.q) {
    try {
      const result = identifyGeminiSong_(String(e.parameter.q).trim());
      if (result && result.found) {
        result.poster = tmdbPosterForMovie_(result.movie, result.year);
      }
      return ContentService
        .createTextOutput(JSON.stringify(result || { found: false }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      Logger.log("identifySong failed for '" + e.parameter.q + "': " + err);
      return ContentService
        .createTextOutput(JSON.stringify({ found: false }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // On-demand raaga/trivia/arrangement lookup for a song already in the
  // catalog — called when the song detail page opens and those fields are
  // still blank, instead of making someone wait for the batch backfill to
  // eventually reach that particular song. See refreshSongExtras_ below.
  if (e && e.parameter && e.parameter.action === "refreshSongExtras" && e.parameter.title) {
    try {
      const result = refreshSongExtras_(String(e.parameter.title).trim(), e.parameter.movie ? String(e.parameter.movie).trim() : "");
      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      Logger.log("refreshSongExtras failed for '" + e.parameter.title + "': " + err);
      return ContentService
        .createTextOutput(JSON.stringify({ found: false }))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Search TMDB for movie suggestions (for Add Movie autocomplete)
  if (e && e.parameter && e.parameter.action === "search" && e.parameter.q) {
    const query = e.parameter.q;
    try {
      const indianLangs = ["ta", "hi", "te", "ml", "kn", "bn", "mr"];

      // 1) Search movies by title
      const movieUrl = "https://api.themoviedb.org/3/search/movie?api_key=" +
        TMDB_API_KEY + "&query=" + encodeURIComponent(query) + "&include_adult=false";
      const movieJson = JSON.parse(UrlFetchApp.fetch(movieUrl).getContentText());
      let movieHits = (movieJson.results || []);

      // 2) Search people (actors / directors) — if found, pull their films
      let personHits = [];
      try {
        const personUrl = "https://api.themoviedb.org/3/search/person?api_key=" +
          TMDB_API_KEY + "&query=" + encodeURIComponent(query) + "&include_adult=false";
        const personJson = JSON.parse(UrlFetchApp.fetch(personUrl).getContentText());
        const topPerson = (personJson.results || [])[0];
        if (topPerson && topPerson.id) {
          const creditsUrl = "https://api.themoviedb.org/3/person/" + topPerson.id +
            "/movie_credits?api_key=" + TMDB_API_KEY;
          const credits = JSON.parse(UrlFetchApp.fetch(creditsUrl).getContentText());
          // Combine acting roles + directing/crew jobs
          const cast = credits.cast || [];
          const crew = (credits.crew || []).filter(c => c.job === "Director");
          personHits = cast.concat(crew);
        }
      } catch (pErr) {
        Logger.log("Person search failed: " + pErr);
      }

      // Merge, dedupe by movie id, prefer Indian-language + popularity.
      // (Manual Add Movie allows any language — friends can add English films
      //  too. Only the AUTO-ADD feature is restricted to Indian cinema.)
      const combined = movieHits.concat(personHits);
      const seen = {};
      const deduped = combined.filter(m => {
        if (!m.id || seen[m.id]) return false;
        seen[m.id] = true;
        return true;
      });

      const results = deduped
        .sort((a, b) => {
          const aIndian = indianLangs.includes(a.original_language) ? 1 : 0;
          const bIndian = indianLangs.includes(b.original_language) ? 1 : 0;
          if (aIndian !== bIndian) return bIndian - aIndian;
          // Within the same group, newer + more popular first
          const aYear = a.release_date ? parseInt(a.release_date.substring(0,4)) : 0;
          const bYear = b.release_date ? parseInt(b.release_date.substring(0,4)) : 0;
          const popDiff = (b.popularity || 0) - (a.popularity || 0);
          if (Math.abs(popDiff) > 1) return popDiff;
          return bYear - aYear;
        })
        .slice(0, 20)
        .map(m => ({
          title: m.title,
          year: m.release_date ? m.release_date.substring(0, 4) : "",
          poster: m.poster_path ? "https://image.tmdb.org/t/p/w92" + m.poster_path : "",
          lang: m.original_language
        }));
      return ContentService
        .createTextOutput(JSON.stringify(results))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }
  }

  // TMDB recommendations for a given movie title (for "Discover More")
  if (e && e.parameter && e.parameter.action === "recommend" && e.parameter.title) {
    try {
      const t = e.parameter.title;
      const yr = e.parameter.year || "";
      const lang = e.parameter.lang || "";
      const director = e.parameter.director || "";
      const genre = e.parameter.genre || "";

      // CACHE CHECK: "Discover More" fires on every single page view with no
      // rate limiting, making it the single biggest source of Gemini calls.
      // Cache the result per-movie in the sheet and reuse it for CACHE_DAYS
      // instead of asking Gemini fresh every time.
      const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
      const CACHE_DAYS = 30;
      const cacheRow = findMovieRow_(sheet, t, yr);
      if (cacheRow) {
        const cachedJson = sheet.getRange(cacheRow, SIMILAR_CACHE_COL).getValue();
        const cachedDate = sheet.getRange(cacheRow, SIMILAR_CACHE_DATE_COL).getValue();
        if (cachedJson && cachedDate) {
          const ageMs = Date.now() - new Date(cachedDate).getTime();
          if (ageMs < CACHE_DAYS * 24 * 60 * 60 * 1000) {
            return ContentService.createTextOutput(cachedJson).setMimeType(ContentService.MimeType.JSON);
          }
        }
      }

      // STEP 1: Ask Gemini for similar Indian films (it knows Indian cinema deeply)
      let geminiRecs = [];
      try {
        geminiRecs = getGeminiSimilarMovies(t, yr, lang, director, genre);
      } catch (gErr) {
        // Gemini unavailable (out of credit / quota). TMDB alone is weak for
        // Indian films, so tell the site it's a temporary service issue.
        if (String(gErr).indexOf("GEMINI_QUOTA") !== -1) {
          return ContentService
            .createTextOutput(JSON.stringify({ status: "unavailable" }))
            .setMimeType(ContentService.MimeType.JSON);
        }
        geminiRecs = [];
      }

      // STEP 2: Enrich each with a TMDB poster where possible, but DON'T drop a
      // suggestion just because TMDB lookup fails — keep Gemini's pick regardless.
      const verified = [];
      const seen = {};
      geminiRecs.forEach(g => {
        if (verified.length >= 6) return;
        if (!g || !g.title) return;
        if (g.title.toLowerCase() === t.toLowerCase()) return; // skip the film itself
        let entry = {
          title: g.title,
          year: g.year || "",
          poster: "",
          lang: lang || "",
          reason: g.reason || ""
        };
        try {
          const sUrl = "https://api.themoviedb.org/3/search/movie?api_key=" +
            TMDB_API_KEY + "&include_adult=false&query=" + encodeURIComponent(g.title);
          const sRes = JSON.parse(UrlFetchApp.fetch(sUrl).getContentText());
          let match = null;
          if (g.year) match = (sRes.results || []).filter(m => m.release_date && m.release_date.substring(0,4) === String(g.year))[0];
          if (!match) match = (sRes.results || []).sort((a,b)=>b.popularity-a.popularity)[0];
          if (match) {
            if (seen[match.id]) return; // dedupe
            seen[match.id] = true;
            entry.title = match.title;
            entry.year = match.release_date ? match.release_date.substring(0,4) : (g.year || "");
            entry.poster = match.poster_path ? "https://image.tmdb.org/t/p/w185" + match.poster_path : "";
            entry.lang = match.original_language;
          }
        } catch (verr) { /* keep the Gemini entry without a poster */ }
        verified.push(entry);
      });

      if (verified.length > 0) {
        const verifiedJson = JSON.stringify(verified);
        if (cacheRow) {
          sheet.getRange(cacheRow, SIMILAR_CACHE_COL).setValue(verifiedJson);
          sheet.getRange(cacheRow, SIMILAR_CACHE_DATE_COL).setValue(new Date());
        }
        return ContentService.createTextOutput(verifiedJson).setMimeType(ContentService.MimeType.JSON);
      }

      // STEP 3: Fallback to TMDB recommendations if Gemini gave nothing usable
      const sUrl = "https://api.themoviedb.org/3/search/movie?api_key=" +
        TMDB_API_KEY + "&include_adult=false&query=" + encodeURIComponent(t);
      const sRes = JSON.parse(UrlFetchApp.fetch(sUrl).getContentText());
      let base = null;
      if (yr) base = (sRes.results || []).filter(m => m.release_date && m.release_date.substring(0,4) === yr)[0];
      if (!base) base = (sRes.results || []).sort((a,b)=>b.popularity-a.popularity)[0];
      if (!base) return ContentService.createTextOutput("[]").setMimeType(ContentService.MimeType.JSON);

      const indianLangs = ["ta","hi","te","ml","kn","bn","mr","pa"];
      let pool = [];
      try {
        const recRes = JSON.parse(UrlFetchApp.fetch("https://api.themoviedb.org/3/movie/" + base.id + "/recommendations?api_key=" + TMDB_API_KEY).getContentText());
        pool = pool.concat(recRes.results || []);
      } catch (e1) {}
      try {
        const simRes = JSON.parse(UrlFetchApp.fetch("https://api.themoviedb.org/3/movie/" + base.id + "/similar?api_key=" + TMDB_API_KEY).getContentText());
        pool = pool.concat(simRes.results || []);
      } catch (e2) {}

      const seen2 = {};
      const recs = pool
        .filter(m => indianLangs.includes(m.original_language) && m.id !== base.id)
        .filter(m => { if (seen2[m.id]) return false; seen2[m.id] = true; return true; })
        .sort((a,b) => b.popularity - a.popularity)
        .slice(0, 8)
        .map(m => ({
          title: m.title,
          year: m.release_date ? m.release_date.substring(0,4) : "",
          poster: m.poster_path ? "https://image.tmdb.org/t/p/w185" + m.poster_path : "",
          lang: m.original_language
        }));
      const recsJson = JSON.stringify(recs);
      if (cacheRow) {
        sheet.getRange(cacheRow, SIMILAR_CACHE_COL).setValue(recsJson);
        sheet.getRange(cacheRow, SIMILAR_CACHE_DATE_COL).setValue(new Date());
      }
      return ContentService.createTextOutput(recsJson).setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput("[]").setMimeType(ContentService.MimeType.JSON);
    }
  }

  // Health check
  Logger.log("DOGET HIT");
  return ContentService.createTextOutput("WEB APP WORKS");
}


// =============================================
// AUTO-ADD NEW INDIAN RELEASES (weekly)
// Discovers recent Indian-language films from TMDB,
// scores them, and keeps only those scoring 65+.
// Set up a weekly time-based trigger on this function.
// =============================================
function autoAddNewReleases() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("BULK_RUNNING", String(Date.now()));
  try {
    autoAddNewReleasesCore();
  } finally {
    props.deleteProperty("BULK_RUNNING");
  }
}

function autoAddNewReleasesCore() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const indianLangs = ["ta", "hi", "te", "ml", "kn"];
  const SCORE_THRESHOLD = 50;

  // Date window: movies released in the last 14 days (sized for an every-3-days run,
  // with buffer so nothing slips through between runs).
  const today = new Date();
  const past = new Date();
  past.setDate(today.getDate() - 14);
  const fmt = d => d.toISOString().substring(0, 10);
  const dateFrom = fmt(past);
  const dateTo = fmt(today);

  // Existing titles (lowercased) to avoid duplicates
  const existing = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]).trim().toLowerCase());
  // BUG FIX: title-only matching missed a movie already in the sheet if
  // TMDB's returned title for it changed slightly since it was added (e.g.
  // a subtitle added closer to release) — this function's own discover
  // call would then see it as a "new" candidate under the new title string
  // and add a second row, fully reviewed and scored independently from the
  // first (see removeDuplicateMovies for the exact case this caused).
  // TMDB ID (col 35) is stable regardless of title text, so check that too.
  const existingIds = sheet.getRange(2, 35, Math.max(sheet.getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]).trim()).filter(id => /^\d+$/.test(id));

  // REJECTED-TITLE MEMORY: without this, a movie that scored below 65 gets
  // its row deleted with no trace, so the NEXT run re-discovers and
  // re-evaluates the SAME rejected movie again — wasting quota and never
  // reaching other, unscreened candidates further down the list. Remember
  // rejections for 20 days (a bit longer than the 14-day discovery window)
  // so repeat runs make real progress instead of re-checking known rejects.
  const props = PropertiesService.getScriptProperties();
  const REJECT_TTL_DAYS = 60; // a rejected film isn't paid for again for 2 months
  let rejectedCache = {};
  try {
    rejectedCache = JSON.parse(props.getProperty("AUTOADD_REJECTED") || "{}");
  } catch (e) { rejectedCache = {}; }
  const cutoff = Date.now() - REJECT_TTL_DAYS * 24 * 60 * 60 * 1000;
  Object.keys(rejectedCache).forEach(k => {
    if (rejectedCache[k] < cutoff) delete rejectedCache[k]; // prune old entries
  });
  const recentlyRejected = Object.keys(rejectedCache);

  // Gather candidate movies from TMDB Discover, one request per Indian language
  let candidates = [];
  indianLangs.forEach(lang => {
    try {
      // No vote_count filter — brand-new Indian releases rarely accumulate
      // 5+ TMDB votes within their first two weeks, so that filter was
      // excluding nearly everything. Quality control happens downstream:
      // a candidate only gets kept if Gemini scores it 65+ AND confirms
      // the correct language, so low-quality/junk entries get filtered
      // there instead, after we actually have real data on them.
      // without_genres=99 excludes TMDB's Documentary genre — stand-up
      // comedy specials are almost always tagged under it too (TMDB has no
      // separate "stand-up" category), so this is the one filter worth
      // applying at discovery time rather than leaving to Gemini's
      // downstream scoring: a documentary/special isn't a quality problem,
      // it's the wrong TYPE of content for a narrative-film site entirely,
      // and there's no reason to burn a full review on one.
      const url = "https://api.themoviedb.org/3/discover/movie?api_key=" + TMDB_API_KEY +
        "&include_adult=false&with_original_language=" + lang +
        "&without_genres=99" +
        "&primary_release_date.gte=" + dateFrom +
        "&primary_release_date.lte=" + dateTo +
        "&sort_by=popularity.desc";
      const res = JSON.parse(UrlFetchApp.fetch(url).getContentText());
      (res.results || []).forEach(m => {
        candidates.push({
          id: m.id,
          title: m.title,
          year: m.release_date ? m.release_date.substring(0, 4) : "",
          releaseDate: m.release_date || "",
          popularity: m.popularity,
          lang: lang
        });
      });
    } catch (err) {
      Logger.log("Discover failed for " + lang + ": " + err);
    }
  });

  // Sort by release date (NEWEST first), dedupe by title, drop ones already
  // in the sheet.
  // BUG FIX: this used to sort by TMDB popularity instead. A same-day,
  // small regional/OTT-only release has near-zero popularity compared to
  // anything already trending within the same 14-day window, so it
  // consistently lost the MAX_PER_RUN cut below — EVERY run, for its
  // entire 14-day eligibility window — and was silently never added at
  // all, no matter how many times this was run manually. Sorting by
  // release date instead guarantees the newest releases are always
  // attempted first, regardless of how popular/unpopular they are yet.
  candidates.sort((a, b) => {
    const at = new Date(a.releaseDate || 0).getTime();
    const bt = new Date(b.releaseDate || 0).getTime();
    return bt - at; // newest first
  });
  const seen = {};
  candidates = candidates.filter(c => {
    const key = c.title.toLowerCase().trim();
    const idKey = String(c.id);
    if (seen[key] || seen["id:" + idKey]) return false;
    seen[key] = true;
    seen["id:" + idKey] = true;
    if (existing.indexOf(key) !== -1) return false;
    if (existingIds.indexOf(idKey) !== -1) return false; // same film, title text just changed since it was added
    if (recentlyRejected.indexOf(key) !== -1) return false;
    return true;
  });

  // MAX_PER_RUN is a soft cap; the REAL safety net is the time check below.
  // A hard Apps Script execution kill (6-min limit) is NOT a catchable JS
  // exception — try/catch cannot clean up after it. The only way to avoid
  // an orphaned half-filled row is to stop BEFORE starting a new candidate
  // whenever we're getting close to the limit, so nothing is ever mid-write
  // when the platform forcibly terminates the script.
  // Raised from 10 — now that candidates are sorted newest-first (see
  // above), a busy day across all 5 languages could still have more than
  // 10 genuinely new releases; the runtime cutoff below is what actually
  // keeps this safe, not this count.
  // Each candidate gets a full paid review even if it's then rejected (most
  // obscure new TMDB films are), so only the 5 newest per night.
  const MAX_PER_RUN = 5;
  candidates = candidates.slice(0, 30); // free TMDB pre-screen on up to 30; at most 5 get reviewed
  let reviewedThisRun = 0;
  const freeSkipped = [];

  const added = [];
  const skipped = [];
  const startTime = Date.now();
  // 3 min, not 4.5: the check only runs before each film, and one film
  // (full TMDB + Gemini review) can take 30-90s+ — 4.5 left too little
  // room before Apps Script's hard 6-min kill, which also skips the
  // finally that clears BULK_RUNNING.
  const MAX_RUNTIME = 3 * 60 * 1000;
  let stoppedEarly = false;

  for (const c of candidates) {
    if (Date.now() - startTime > MAX_RUNTIME || !autoReviewAllowed_()) {
      stoppedEarly = true;
      break; // do NOT start another candidate — leaves nothing half-written
    }
    if (reviewedThisRun >= MAX_PER_RUN) break;
    const pre = tmdbPrescreen_(c.id);
    if (pre) {
      freeSkipped.push(c.title + " (" + pre.reason + ")");
      if (pre.sure) {
        rejectedCache[c.title.toLowerCase().trim()] = Date.now();
        try { props.setProperty("AUTOADD_REJECTED", JSON.stringify(rejectedCache)); } catch (e) {}
      }
      continue;
    }
    reviewedThisRun++;
    let newRow = null;
    try {
      // Map language code to keyword so fillMovieData's re-search stays in-language
      // (prevents grabbing a same-titled foreign film).
      const langWord = { ta:"Tamil", hi:"Hindi", te:"Telugu", ml:"Malayalam", kn:"Kannada", bn:"Bengali", mr:"Marathi" }[c.lang] || "";
      const indianLangNames = ["tamil","hindi","telugu","malayalam","kannada","bengali","marathi"];

      newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 1).setValue(c.title + (langWord ? " " + langWord : "") + " " + c.year);
      SpreadsheetApp.flush();

      // Process the row (fetch TMDB details, OMDB, Gemini score)
      fillMovieData({ range: sheet.getRange(newRow, 1) });
      SpreadsheetApp.flush();
      Utilities.sleep(1000); // pace Gemini calls between candidates in this loop

      // Read the resulting score (column 10) and language (column 30).
      // Re-read the actual row in case fillMovieData shifted anything.
      SpreadsheetApp.flush();
      const score = Number(sheet.getRange(newRow, 10).getValue());
      const storedLang = String(sheet.getRange(newRow, 30).getValue()).toLowerCase();
      const finalTitle = sheet.getRange(newRow, 1).getValue();
      const langOk = storedLang === "" || indianLangNames.indexOf(storedLang) !== -1;

      // Keep ONLY if it genuinely meets the threshold AND is Indian.
      // A missing/zero score also fails (don't keep unscored rows).
      const keep = (score >= SCORE_THRESHOLD) && langOk && score > 0;
      Logger.log("Auto-add candidate '" + finalTitle + "' score=" + score + " lang=" + storedLang + " keep=" + keep);

      if (keep) {
        added.push(finalTitle + " (" + score + ")");
      } else {
        // Below threshold, wrong language, or unscored — remove the row,
        // and remember the rejection so future runs don't re-check it.
        sheet.deleteRow(newRow);
        SpreadsheetApp.flush();
        rejectedCache[c.title.toLowerCase().trim()] = Date.now();
        // Save IMMEDIATELY, not just once at the end — if this run later
        // gets cut off by Apps Script's 6-min hard kill, everything rejected
        // BEFORE that point is still safely recorded, not lost.
        try {
          props.setProperty("AUTOADD_REJECTED", JSON.stringify(rejectedCache));
        } catch (cacheErr) {
          Logger.log("Could not save rejected-title cache: " + cacheErr);
        }
        skipped.push(c.title + " (" + (score || "no score") + ")");
      }
    } catch (err) {
      Logger.log("Auto-add failed for " + c.title + ": " + err);
      // Do not leave a half-filled candidate row behind.
      if (newRow && newRow <= sheet.getLastRow()) {
        try { sheet.deleteRow(newRow); } catch (delErr) { Logger.log("Auto-add cleanup failed: " + delErr); }
      }
    }
  }

  // Email a summary — only when something was actually added (avoids daily noise)
  const email = "gauthamv77@gmail.com";
  if (added.length) {
    let body = "Masala Meter — Auto-Add Report\n\n";
    body += "Window: " + dateFrom + " to " + dateTo + "\n\n";
    body += "ADDED (scored " + SCORE_THRESHOLD + "+):\n" + added.map(a => "  ✓ " + a).join("\n") + "\n\n";
    if (skipped.length) {
      body += "Checked but skipped (below " + SCORE_THRESHOLD + "):\n" + skipped.map(s => "  ✗ " + s).join("\n") + "\n\n";
    }
    if (freeSkipped.length) {
      body += "Skipped without a review (free TMDB check):\n" + freeSkipped.map(s => "  – " + s).join("\n") + "\n\n";
    }
    body += "Candidates this run: " + candidates.length + " (max " + MAX_PER_RUN + " per run).\n";
    try {
      MailApp.sendEmail(email, "Masala Meter — " + added.length + " new movie(s) added", body);
    } catch (err) {
      Logger.log("Email failed: " + err);
    }
  }

  // Persist the pruned + updated rejected-title cache for next run
  try {
    props.setProperty("AUTOADD_REJECTED", JSON.stringify(rejectedCache));
  } catch (e) {
    Logger.log("Could not save rejected-title cache: " + e);
  }

  SpreadsheetApp.getActive().toast(
    "Auto-add done: " + added.length + " added, " + skipped.length + " skipped, " + freeSkipped.length + " skipped free (YouTube-only, short or low-rated)." +
    (stoppedEarly ? " (Stopped early to stay under the time limit — run again to screen more.)" : "")
  );
}

// =============================================
// AUTO-ADD UPCOMING RELEASES (not out yet)
// Discovers Indian-language films with a CONFIRMED release date in the next
// 7 days and adds them with metadata only — title, year, director, genre,
// poster, ReleaseDate, TMDbID. No Gemini call: there's nothing to review
// yet for a film that hasn't released. The website shows these under its
// "Coming Soon" filter (any row with a future ReleaseDate).
//
// GauthamScore is deliberately left blank. refreshOneBlankMovie() already
// treats "title but no score" as unfinished, so once the film actually
// releases, running that (or a normal re-score) picks the row back up and
// completes it into a real review — at which point it naturally starts
// showing under "Now in Theaters" too, since that's purely ReleaseDate-based.
// =============================================
function autoAddUpcomingReleases() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("BULK_RUNNING", String(Date.now()));
  try {
    autoAddUpcomingReleasesCore();
  } finally {
    props.deleteProperty("BULK_RUNNING");
  }
}

function autoAddUpcomingReleasesCore() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const indianLangs = ["ta", "hi", "te", "ml", "kn"];
  const WINDOW_DAYS = 7;

  const today = new Date();
  const future = new Date();
  future.setDate(today.getDate() + WINDOW_DAYS);
  const fmt = d => d.toISOString().substring(0, 10);
  const dateFrom = fmt(today);
  const dateTo = fmt(future);

  const existing = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]).trim().toLowerCase());
  // BUG FIX: title-only matching missed a movie already tracked if TMDB's
  // returned title for it changed since it was added (e.g. a subtitle
  // added closer to release) — see removeDuplicateMovies for the exact
  // case this caused. TMDB ID (col 35) is stable regardless of title text.
  const existingIds = sheet.getRange(2, 35, Math.max(sheet.getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]).trim()).filter(id => /^\d+$/.test(id));

  let candidates = [];
  indianLangs.forEach(lang => {
    try {
      // without_genres=99 excludes TMDB's Documentary genre — stand-up
      // comedy specials are almost always tagged under it too (TMDB has no
      // separate "stand-up" category), so this is the one filter worth
      // applying at discovery time rather than leaving to Gemini's
      // downstream scoring: a documentary/special isn't a quality problem,
      // it's the wrong TYPE of content for a narrative-film site entirely,
      // and there's no reason to burn a full review on one.
      const url = "https://api.themoviedb.org/3/discover/movie?api_key=" + TMDB_API_KEY +
        "&include_adult=false&with_original_language=" + lang +
        "&without_genres=99" +
        "&primary_release_date.gte=" + dateFrom +
        "&primary_release_date.lte=" + dateTo +
        "&sort_by=popularity.desc";
      const res = JSON.parse(UrlFetchApp.fetch(url).getContentText());
      (res.results || []).forEach(m => {
        candidates.push({ id: m.id, title: m.title, lang: lang });
      });
    } catch (err) {
      Logger.log("Upcoming discover failed for " + lang + ": " + err);
    }
  });

  const seen = {};
  candidates = candidates.filter(c => {
    const key = c.title.toLowerCase().trim();
    const idKey = String(c.id);
    if (seen[key] || seen["id:" + idKey]) return false;
    seen[key] = true;
    seen["id:" + idKey] = true;
    if (existing.indexOf(key) !== -1) return false; // already tracked (Coming Soon or otherwise)
    if (existingIds.indexOf(idKey) !== -1) return false;
    return true;
  });

  const MAX_PER_RUN = 15;
  candidates = candidates.slice(0, MAX_PER_RUN);

  const added = [];
  const startTime = Date.now();
  const MAX_RUNTIME = 3 * 60 * 1000; // see autoAddNewReleasesCore
  let stoppedEarly = false;

  // Same adult-content guard as fillMovieData — an upcoming title shouldn't
  // slip in unreviewed just because this path skips the usual full pipeline.
  const adultTitlePatterns = /\b(xxx|porn|erotic|erotica|adult film|hardcore|softcore|bhabhi\s*hot|uncut\s*adult|18\+|nsfw)\b/i;

  for (const c of candidates) {
    if (Date.now() - startTime > MAX_RUNTIME) {
      stoppedEarly = true;
      break; // don't start another candidate — leaves nothing half-written
    }
    try {
      const detailsUrl = "https://api.themoviedb.org/3/movie/" + c.id + "?api_key=" + TMDB_API_KEY;
      const details = JSON.parse(UrlFetchApp.fetch(detailsUrl).getContentText());

      if (details.adult === true ||
          adultTitlePatterns.test(String(details.title || "")) ||
          adultTitlePatterns.test(String(details.original_title || ""))) {
        continue;
      }
      // Same short-film guard as fillMovieData (see there for why) — only
      // on a CONFIRMED runtime below the line, never on missing data (an
      // upcoming title very often has no runtime yet on TMDB).
      if (details.runtime > 0 && details.runtime < SHORT_FILM_MAX_MINUTES) {
        continue;
      }

      const creditsUrl = "https://api.themoviedb.org/3/movie/" + c.id + "/credits?api_key=" + TMDB_API_KEY;
      const credits = JSON.parse(UrlFetchApp.fetch(creditsUrl).getContentText());
      const director = (credits.crew || []).find(p => p.job === "Director")?.name || "";
      const genre = (details.genres || []).map(g => g.name).join(", ");
      const posterUrl = details.poster_path ? "https://image.tmdb.org/t/p/w500" + details.poster_path : "";
      const releaseDate = details.release_date || "";
      const releaseYear = releaseDate ? releaseDate.substring(0, 4) : "";
      const officialTitle = details.title || c.title;

      const newRow = sheet.getLastRow() + 1;
      // Write everything in one pass — the BULK_RUNNING flag (set by the
      // wrapper above) keeps the onEdit trigger from also firing a full
      // fillMovieData pass on this same row while we do this lighter one.
      sheet.getRange(newRow, 1).setValue(officialTitle);
      sheet.getRange(newRow, 2).setValue(releaseYear);
      if (director) sheet.getRange(newRow, 3).setValue(director);
      if (genre) sheet.getRange(newRow, 4).setValue(genre);
      if (posterUrl) sheet.getRange(newRow, 5).setValue(posterUrl);
      sheet.getRange(newRow, 31).setValue(releaseDate); // ReleaseDate — drives "Coming Soon" on the site
      sheet.getRange(newRow, 35).setValue(c.id); // TMDbID, so the eventual fill/re-score uses the exact-ID fast path
      SpreadsheetApp.flush();

      added.push(officialTitle + " (" + releaseDate + ")");
    } catch (err) {
      Logger.log("Upcoming auto-add failed for " + c.title + ": " + err);
    }
  }

  const summary =
    "Upcoming-releases sweep done.\n\n" +
    "Added " + added.length + " movie(s) releasing in the next " + WINDOW_DAYS + " days:\n" +
    (added.length ? added.map(a => "  " + a).join("\n") : "  (none)") +
    (stoppedEarly ? "\n\n(Stopped early to stay under the time limit — run again to screen more.)" : "") +
    "\n\nThese rows have no review yet — they're reviewed automatically once they've released (6am / 6pm run).";
  showRunSummary_(summary);
}

// =============================================
// AUTO-ADD: movies released in the last 5 months that HAVE NOW
// BECOME AVAILABLE ON STREAMING (regardless of when exactly they
// released, unlike autoAddNewReleasesCore's narrow 14-day window).
// Catches the case where a film released theatrically, wasn't caught
// by the 14-day scan, and only becomes streamable weeks/months later
// (e.g. a festival premiere that hits Prime/Netflix long after its
// theatrical run) — it would otherwise require a manual add forever.
//
// Two-stage design for efficiency: a 5-month window surfaces far more
// candidates than 14 days, so first do a CHEAP "is this streaming yet"
// check (1 TMDB call) before committing to the EXPENSIVE full add+score
// cycle (7-8 calls + Gemini). Candidates confirmed not-yet-streaming are
// cached for a few days so repeat runs don't keep re-checking them.
// =============================================
function autoAddNewlyStreaming() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("BULK_RUNNING", String(Date.now()));
  try {
    autoAddNewlyStreamingCore();
  } finally {
    props.deleteProperty("BULK_RUNNING");
  }
}

function autoAddNewlyStreamingCore() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const indianLangs = ["ta", "hi", "te", "ml", "kn"];
  const SCORE_THRESHOLD = 50;
  const WINDOW_DAYS = 5 * 30;

  const today = new Date();
  const past = new Date();
  past.setDate(today.getDate() - WINDOW_DAYS);
  const fmt = d => d.toISOString().substring(0, 10);
  const dateFrom = fmt(past);
  const dateTo = fmt(today);

  const existing = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]).trim().toLowerCase());
  // BUG FIX: title-only matching missed a movie already tracked if TMDB's
  // returned title for it changed since it was added (e.g. a subtitle
  // added closer to release) — see removeDuplicateMovies for the exact
  // case this caused. TMDB ID (col 35) is stable regardless of title text.
  const existingIds = sheet.getRange(2, 35, Math.max(sheet.getLastRow() - 1, 1), 1)
    .getValues().map(r => String(r[0]).trim()).filter(id => /^\d+$/.test(id));

  const props = PropertiesService.getScriptProperties();

  const REJECT_TTL_DAYS = 60; // a rejected film isn't paid for again for 2 months
  let rejectedCache = {};
  try { rejectedCache = JSON.parse(props.getProperty("AUTOADD_REJECTED") || "{}"); } catch (e) { rejectedCache = {}; }
  const rejectCutoff = Date.now() - REJECT_TTL_DAYS * 24 * 60 * 60 * 1000;
  Object.keys(rejectedCache).forEach(k => { if (rejectedCache[k] < rejectCutoff) delete rejectedCache[k]; });

  const NOT_STREAMING_TTL_DAYS = 5;
  let notStreamingCache = {};
  try { notStreamingCache = JSON.parse(props.getProperty("AUTOADD_NOT_STREAMING_YET") || "{}"); } catch (e) { notStreamingCache = {}; }
  const nsCutoff = Date.now() - NOT_STREAMING_TTL_DAYS * 24 * 60 * 60 * 1000;
  Object.keys(notStreamingCache).forEach(k => { if (notStreamingCache[k] < nsCutoff) delete notStreamingCache[k]; });

  let candidates = [];
  indianLangs.forEach(lang => {
    try {
      // without_genres=99 excludes TMDB's Documentary genre — stand-up
      // comedy specials are almost always tagged under it too (TMDB has no
      // separate "stand-up" category), so this is the one filter worth
      // applying at discovery time rather than leaving to Gemini's
      // downstream scoring: a documentary/special isn't a quality problem,
      // it's the wrong TYPE of content for a narrative-film site entirely,
      // and there's no reason to burn a full review on one.
      const url = "https://api.themoviedb.org/3/discover/movie?api_key=" + TMDB_API_KEY +
        "&include_adult=false&with_original_language=" + lang +
        "&without_genres=99" +
        "&primary_release_date.gte=" + dateFrom +
        "&primary_release_date.lte=" + dateTo +
        "&sort_by=popularity.desc";
      const res = JSON.parse(UrlFetchApp.fetch(url).getContentText());
      (res.results || []).forEach(m => {
        candidates.push({ id: m.id, title: m.title, year: m.release_date ? m.release_date.substring(0, 4) : "", popularity: m.popularity, lang: lang });
      });
    } catch (err) {
      Logger.log("Discover failed for " + lang + ": " + err);
    }
  });

  candidates.sort((a, b) => b.popularity - a.popularity);
  const seen = {};
  // Diagnostic counters — surfaced in the summary alert below so it's
  // possible to tell "nothing new to find" apart from "found candidates
  // but they're all pre-filtered for a specific reason" without having to
  // dig through the execution log.
  let skippedAlreadyTracked = 0;
  let skippedRejected = 0;
  let skippedRecentlyCheckedNotStreaming = 0;
  const totalDiscovered = candidates.length;
  candidates = candidates.filter(c => {
    const key = c.title.toLowerCase().trim();
    const idKey = String(c.id);
    if (seen[key] || seen["id:" + idKey]) return false; // duplicate within this run's own TMDB results
    seen[key] = true;
    seen["id:" + idKey] = true;
    if (existing.indexOf(key) !== -1 || existingIds.indexOf(idKey) !== -1) { skippedAlreadyTracked++; return false; }
    if (rejectedCache[key]) { skippedRejected++; return false; }
    if (notStreamingCache[key]) { skippedRecentlyCheckedNotStreaming++; return false; }
    return true;
  });

  const startTime = Date.now();
  const MAX_RUNTIME = 3 * 60 * 1000; // see autoAddNewReleasesCore
  // Lower than before (was 40) — each check can now also involve a Gemini
  // call when TMDB finds nothing, which takes several seconds instead of
  // under 1. Fewer checks per run, but each one is more accurate.
  const MAX_STREAMING_CHECKS = 15;
  const MAX_ADDS_PER_RUN = 10;
  let stoppedEarly = false;
  let streamingChecked = 0;
  const added = [];
  const skipped = [];
  const stillWaiting = [];

  for (const c of candidates) {
    if (Date.now() - startTime > MAX_RUNTIME || !autoReviewAllowed_()) { stoppedEarly = true; break; }
    if (streamingChecked >= MAX_STREAMING_CHECKS) break;
    if (added.length >= MAX_ADDS_PER_RUN) break;

    const key = c.title.toLowerCase().trim();
    // Free TMDB pre-screen before any paid check or review.
    const pre = tmdbPrescreen_(c.id);
    if (pre) {
      skipped.push(c.title + " (skipped free: " + pre.reason + ")");
      if (pre.sure) {
        rejectedCache[key] = Date.now();
        try { props.setProperty("AUTOADD_REJECTED", JSON.stringify(rejectedCache)); } catch (e) {}
      }
      continue;
    }
    streamingChecked++;

    let isStreaming = false;
    try {
      const provUrl = "https://api.themoviedb.org/3/movie/" + c.id + "/watch/providers?api_key=" + TMDB_API_KEY;
      const provData = JSON.parse(UrlFetchApp.fetch(provUrl).getContentText());
      if (provData.results && provData.results.US) {
        const us = provData.results.US;
        isStreaming = !!((us.flatrate && us.flatrate.length) || (us.free && us.free.length) ||
          (us.ads && us.ads.length) || (us.rent && us.rent.length) || (us.buy && us.buy.length));
      }
    } catch (provErr) {
      Logger.log("Provider check failed for " + c.title + ": " + provErr);
    }

    // For a brand-new candidate, there's no "previously had data" to compare
    // against like refreshStreamingStatus has — every candidate starts from
    // zero, so we can't cheaply tell "genuinely not streaming yet" apart
    // from "TMDB just hasn't synced." Ask Gemini's lightweight check as a
    // second opinion whenever TMDB alone comes back empty.
    if (!isStreaming) {
      const langNameForCheck = { ta:"Tamil", hi:"Hindi", te:"Telugu", ml:"Malayalam", kn:"Kannada", bn:"Bengali", mr:"Marathi" }[c.lang] || "";
      const confirmed = checkStreamingViaGemini_(c.title, c.year, langNameForCheck);
      Utilities.sleep(1000); // pace Gemini calls — a tight loop of these was the likely cause of the July 2 rate-limit burst
      if (confirmed) isStreaming = true;
    }

    if (!isStreaming) {
      notStreamingCache[key] = Date.now();
      stillWaiting.push(c.title);
      continue;
    }

    let newRow = null;
    try {
      const langWord = { ta:"Tamil", hi:"Hindi", te:"Telugu", ml:"Malayalam", kn:"Kannada", bn:"Bengali", mr:"Marathi" }[c.lang] || "";
      const indianLangNames = ["tamil","hindi","telugu","malayalam","kannada","bengali","marathi"];

      newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 1).setValue(c.title + (langWord ? " " + langWord : "") + " " + c.year);
      SpreadsheetApp.flush();

      fillMovieData({ range: sheet.getRange(newRow, 1) });
      SpreadsheetApp.flush();
      Utilities.sleep(1000); // pace Gemini calls between candidates in this loop

      const score = Number(sheet.getRange(newRow, 10).getValue());
      const storedLang = String(sheet.getRange(newRow, 30).getValue()).toLowerCase();
      const finalTitle = sheet.getRange(newRow, 1).getValue();
      const langOk = storedLang === "" || indianLangNames.indexOf(storedLang) !== -1;
      // Free YouTube releases aren't what the site covers (YouTube rent/buy
      // alongside other stores is fine) — TMDB often doesn't list them, so
      // the free pre-screen can't catch them; check what the review found.
      const youTubeOnly = /^\s*youtube(\s*\(free\))?\s*$/i.test(String(sheet.getRange(newRow, 15).getValue()));
      const keep = (score >= SCORE_THRESHOLD) && langOk && score > 0 && !youTubeOnly;

      if (keep) {
        added.push(finalTitle + " (" + score + ")");
      } else {
        sheet.deleteRow(newRow);
        SpreadsheetApp.flush();
        rejectedCache[key] = Date.now();
        try { props.setProperty("AUTOADD_REJECTED", JSON.stringify(rejectedCache)); } catch (e) {}
        skipped.push(c.title + " (" + (youTubeOnly ? "only on YouTube" : (score || "no score")) + ")");
      }
    } catch (err) {
      Logger.log("Auto-add (newly streaming) failed for " + c.title + ": " + err);
      if (newRow && newRow <= sheet.getLastRow()) {
        try { sheet.deleteRow(newRow); } catch (delErr) {}
      }
    }
  }

  try { props.setProperty("AUTOADD_NOT_STREAMING_YET", JSON.stringify(notStreamingCache)); } catch (e) {}

  const summary =
    "Newly-streaming sweep done.\n\n" +
    "Discovered " + totalDiscovered + " Indian release(s) from the last 5 months.\n" +
    "  Already in your sheet: " + skippedAlreadyTracked + "\n" +
    "  Rejected in a past run (low score/wrong language, 20-day memory): " + skippedRejected + "\n" +
    "  Checked recently, not streaming yet (5-day memory): " + skippedRecentlyCheckedNotStreaming + "\n" +
    "  Actually checked this run: " + streamingChecked + "\n\n" +
    "Added: " + added.length + (added.length ? "\n  " + added.join("\n  ") : "") + "\n\n" +
    "Not yet streaming (will re-check in a few days): " + stillWaiting.length +
    (skipped.length ? "\n\nSkipped (scored below " + SCORE_THRESHOLD + "): " + skipped.length : "") +
    (stoppedEarly ? "\n\n(Stopped early to stay under the time limit — run again to screen more.)" : "");
  showRunSummary_(summary);
}


// =============================================
// GEMINI: "If you liked this, you may also like..."
// Returns similar Indian films with reasons.
// Priority: balanced (theme + quality + language),
// same language first then other Indian languages.
// =============================================
// Lightweight, DEDICATED Gemini check — much smaller/cheaper than the full
// scoring prompt (getGeminiMovieReview) since this only needs a yes/no plus
// platform name, not a full review. Used by refreshStreamingStatus ONLY as
// a confirmation step right before it's about to conclude a movie left
// streaming — TMDB's own data can lag, and this catches the case where
// TMDB briefly reports nothing but the movie genuinely never left.
// =============================================
// OTT RELEASE LISTINGS SWEEP — once a day (and on every hand-run of the
// "last 6 months" streaming check), Gemini reads the Indian "OTT releases
// this week / this month" lists (FilmiBeat, OTTplay, 91mobiles,
// TrackTollywood, Cinebuds) and returns dated film releases. For movies
// already in the sheet with no streaming yet:
//  • released on a global service (today or earlier) → checked first in
//    this run, so a Friday drop is caught the same day;
//  • announced for a future date → saved in OTTExpected / OTTExpectedDate,
//    shown on the site ("Coming to Netflix on Dec 18") and used by the
//    app's Remind Me.
// Titles that aren't in the sheet are ignored (not added, not listed).
// =============================================
const OTT_GLOBAL_PLATFORM_RE = /netflix|sony ?liv|zee ?5|sun ?nxt|\baha\b/i; // same US-available five as streamingDateAndPlatformRules_
function ottPlatformName_(p) {
  const s = String(p || "");
  if (/netflix/i.test(s)) return "Netflix";
  if (/sony ?liv/i.test(s)) return "SonyLIV";
  if (/zee ?5/i.test(s)) return "ZEE5";
  if (/sun ?nxt/i.test(s)) return "Sun NXT";
  if (/\baha\b/i.test(s)) return "Aha";
  return "";
}
function ottNorm_(t) { return String(t || "").toLowerCase().replace(/[^a-z0-9]+/g, ""); }

// Column numbers for OTTExpected / OTTExpectedDate, adding the headers at
// the end of row 1 the first time.
function ottExpectedCols_(sheet) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h).trim());
  let p = headers.indexOf("OTTExpected") + 1, d = headers.indexOf("OTTExpectedDate") + 1;
  if (!p) { p = sheet.getLastColumn() + 1; sheet.getRange(1, p).setValue("OTTExpected"); }
  if (!d) { d = sheet.getLastColumn() + 1; sheet.getRange(1, d).setValue("OTTExpectedDate"); }
  return { p: p, d: d };
}
function clearOttExpected_(sheet, row) {
  try {
    const c = ottExpectedCols_(sheet);
    if (sheet.getRange(row, c.p).getValue() || sheet.getRange(row, c.d).getValue()) {
      sheet.getRange(row, c.p).setValue("");
      sheet.getRange(row, c.d).setValue("");
    }
  } catch (e) { /* non-fatal */ }
}

// One focused request per language, sent together (fetchAll): asking for
// "every Indian OTT release" in a single request came back empty.
const OTT_SWEEP_LANGS = ["Tamil", "Telugu", "Malayalam", "Hindi", "Kannada"];
function fetchOttListings_() {
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const from = new Date(today.getTime() - 4 * 864e5), to = new Date(today.getTime() + 35 * 864e5);
  const f = d => Utilities.formatDate(d, tz, "yyyy-MM-dd");
  const reqs = OTT_SWEEP_LANGS.map(lang => {
    const prompt = `Using Google Search, find ${lang} FILMS releasing on OTT / streaming between ${f(from)} and ${f(to)}. TODAY is ${Utilities.formatDate(today, tz, "MMMM d, yyyy")}.

Search these listings first: "${lang} OTT releases this week", "new ${lang} OTT release ${Utilities.formatDate(today, tz, "MMMM yyyy")}", "${lang} movies OTT release date" on FilmiBeat, OTTplay, 91mobiles, TrackTollywood and Cinebuds, plus the platforms' own announcements.

Include only films (no web series, TV shows, new seasons or documentaries) with a specific premiere date. If sources disagree, use the most recent report; if a date was postponed, use the new date. List every film you find — it's fine to return many.

Reply with JSON only, no other text:
{"releases":[{"title":"","platform":"","date":"YYYY-MM-DD"}]}`;
    return {
      url: geminiUrl_(GEMINI_LITE_MODEL),
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], tools: [{ google_search: {} }], generationConfig: { temperature: 0.1, maxOutputTokens: 8000 } })
    };
  });
  const all = [];
  let answered = 0;
  UrlFetchApp.fetchAll(reqs).forEach((res, k) => {
    const lang = OTT_SWEEP_LANGS[k];
    if (res.getResponseCode() !== 200) { Logger.log("fetchOttListings_ " + lang + " HTTP " + res.getResponseCode() + ": " + res.getContentText().slice(0, 200)); return; }
    try {
      const cand = (JSON.parse(res.getContentText()).candidates || [])[0] || {};
      const text = ((cand.content || {}).parts || []).map(x => x.text || "").join("");
      const parsed = parseGeminiJsonObject_(text);
      const list = Array.isArray(parsed && parsed.releases) ? parsed.releases : [];
      answered++;
      Logger.log("OTT listings (" + lang + "): " + list.length + " — " + list.map(r => r.title + " [" + r.platform + " " + r.date + "]").join("; "));
      list.forEach(r => all.push(Object.assign({ language: lang }, r)));
    } catch (e) {
      Logger.log("fetchOttListings_ " + lang + ": unreadable reply (" + e + ")");
    }
  });
  return answered ? all : null;
}

// Menu: run just the listings search and show everything it found, with
// whether each title is in the sheet (and its streaming value) — no changes made.
function showOttListings() {
  SpreadsheetApp.getActive().toast("Searching OTT listings (about 30–60 seconds)…", "GMDB", 30);
  const list = fetchOttListings_();
  if (!list) { showRunSummary_("The OTT listings search failed (no readable reply from Gemini). See Extensions > Apps Script > Executions for the error."); return; }
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const n = sheet.getLastRow() - 1;
  const titles = sheet.getRange(2, 1, n, 1).getDisplayValues(), streams = sheet.getRange(2, 15, n, 1).getValues();
  const idx = {};
  titles.forEach((t, i) => { const k = ottNorm_(t[0]); if (k) idx[k] = i; });
  const lines = list.map(r => {
    const i = idx[ottNorm_(r.title)];
    const where = i === undefined ? "not in sheet" : (streams[i][0] ? "in sheet — streaming: " + streams[i][0] : "in sheet — no streaming yet (row " + (i + 2) + ")");
    return "• " + r.title + " (" + (r.language || "?") + ") — " + (r.platform || "?") + ", " + (r.date || "no date") + " → " + where;
  });
  showRunSummary_("Gemini found " + list.length + " film(s) in the OTT listings:\n\n" + (lines.join("\n") || "(none)"));
}

function runOttSweepIfDue_(sheet, titles, years, languages, streamingVals, force) {
  const props = PropertiesService.getScriptProperties();
  const last = Number(props.getProperty("OTT_SWEEP_LAST") || 0);
  const out = { dueRows: {}, matched: 0, upcoming: 0, ran: false, found: 0 };
  if (!force && Date.now() - last < 20 * 60 * 60 * 1000) return out; // once a day for the automatic runs
  const releases = fetchOttListings_();
  props.setProperty("OTT_SWEEP_LAST", String(Date.now()));
  if (!releases) return out;
  out.ran = true;
  out.found = releases.length;

  // Index the sheet's movies that have no streaming yet.
  const byNorm = {};
  for (let i = 0; i < titles.length; i++) {
    if (!titles[i][0] || streamingVals[i][0]) continue;
    const n = ottNorm_(titles[i][0]);
    if (n) (byNorm[n] = byNorm[n] || []).push(i);
  }
  const findRow = (title, lang) => {
    const n = ottNorm_(title); if (!n) return -1;
    let hits = byNorm[n] || [];
    if (!hits.length && n.length >= 6) // "Mookuthi Amman 2: X" vs "Mookuthi Amman 2"
      hits = [].concat(...Object.keys(byNorm).filter(k => k.length >= 6 && (k.indexOf(n) === 0 || n.indexOf(k) === 0)).map(k => byNorm[k]));
    if (lang) { const same = hits.filter(i => String(languages[i][0]).toLowerCase() === String(lang).toLowerCase()); if (same.length) hits = same; }
    return hits.length === 1 ? hits[0] : -1; // ambiguous → leave it
  };

  const cols = ottExpectedCols_(sheet);
  const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  // Every title in the sheet (streaming or not), to tell "not in the sheet
  // at all" apart from "in the sheet but already streaming".
  const anyNorm = {};
  titles.forEach(t => { const n = ottNorm_(t[0]); if (n) anyNorm[n] = true; });
  const inSheetAtAll = title => {
    const n = ottNorm_(title); if (!n) return true;
    if (anyNorm[n]) return true;
    return n.length >= 6 && Object.keys(anyNorm).some(k => k.length >= 6 && (k.indexOf(n) === 0 || n.indexOf(k) === 0));
  };
  const toAdd = [];
  releases.forEach(r => {
    const i = findRow(r.title, r.language);
    if (i < 0) {
      // Not in the sheet. Films on a service US viewers can use (not
      // JioHotstar, not Prime Video India) go in a queue; the 5am auto-add
      // job (processOttAddQueue_) looks each up, scores it and keeps it
      // only if it scores 50+.
      const platform = ottPlatformName_(r.platform);
      const date = String(r.date || "").slice(0, 10);
      if (platform && /^\d{4}-\d{2}-\d{2}$/.test(date) && !inSheetAtAll(r.title)) toAdd.push({ title: String(r.title), language: String(r.language || ""), platform: platform, date: date });
      return;
    }
    const date = String(r.date || "").slice(0, 10);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return;
    out.matched++;
    const platform = ottPlatformName_(r.platform);
    if (date <= todayStr) {
      // Out now: check it first this run. Prime Video India too — its US
      // catalog is separate, but the check itself still demands a US
      // source, so this can only catch a same-day US release sooner. No
      // "expected" date is ever saved for Prime (below), for the same reason.
      if (platform || /prime ?video|amazon/i.test(String(r.platform || ""))) out.dueRows[i + 2] = true;
    } else if (platform) {
      sheet.getRange(i + 2, cols.p).setValue(platform);
      sheet.getRange(i + 2, cols.d).setValue(date);
      out.upcoming++;
    }
    Logger.log("OTT listing: '" + r.title + "' -> row " + (i + 2) + " " + (r.platform || "?") + " " + date);
  });
  out.queued = queueOttAdds_(toAdd);
  return out;
}

// ---- Films announced on US services that aren't in the sheet yet ----
// Kept in a small queue (script property) so the listings sweep, which runs
// inside the streaming check's 3-minute budget, never spends time scoring.
function queueOttAdds_(list) {
  if (!list || !list.length) return 0;
  const props = PropertiesService.getScriptProperties();
  let q = [];
  try { q = JSON.parse(props.getProperty("OTT_ADD_QUEUE") || "[]"); } catch (e) { q = []; }
  let rejected = {};
  try { rejected = JSON.parse(props.getProperty("OTT_ADD_REJECTED") || "{}"); } catch (e) { rejected = {}; }
  let added = 0;
  list.forEach(x => {
    const n = ottNorm_(x.title);
    if (!n || rejected[n] || q.some(y => ottNorm_(y.title) === n)) return; // one entry per film (Bouma, Malayalam + Kannada)
    q.push({ title: x.title, language: x.language, platform: x.platform, date: x.date, queued: Date.now() });
    added++;
  });
  // Nothing waits more than 3 weeks; keep the property small.
  const cutoff = Date.now() - 21 * 24 * 60 * 60 * 1000;
  q = q.filter(y => y.queued >= cutoff).slice(-40);
  props.setProperty("OTT_ADD_QUEUE", JSON.stringify(q));
  if (added) Logger.log("OTT listings: queued " + added + " film(s) not in the sheet: " + list.map(x => x.title).join(", "));
  return added;
}

// Adds up to `max` queued films: TMDB lookup (an Indian-language film with
// this title that's already released; unreleased ones are left to the
// upcoming-releases job), then the normal fill + score, keeping only 50+.
// Called by its own daily 4am run (autoAddOttListedFilms) and from the menu.
function processOttAddQueue_(max, budgetMs) {
  const props = PropertiesService.getScriptProperties();
  let q = [];
  try { q = JSON.parse(props.getProperty("OTT_ADD_QUEUE") || "[]"); } catch (e) { q = []; }
  if (!q.length) return { added: [], skipped: [], left: 0 };
  let rejected = {};
  try { rejected = JSON.parse(props.getProperty("OTT_ADD_REJECTED") || "{}"); } catch (e) { rejected = {}; }
  const rejCutoff = Date.now() - 20 * 24 * 60 * 60 * 1000;
  Object.keys(rejected).forEach(k => { if (rejected[k] < rejCutoff) delete rejected[k]; });

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const start = Date.now();
  const langCode = { tamil: "ta", hindi: "hi", telugu: "te", malayalam: "ml", kannada: "kn", bengali: "bn", marathi: "mr" };
  const indianCodes = ["ta", "hi", "te", "ml", "kn", "bn", "mr"];
  const added = [], skipped = [];
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  let done = 0;
  const retry = []; // not on TMDB yet: try again tomorrow (until the 3-week expiry in queueOttAdds_)
  while (q.length && done < max && Date.now() - start < budgetMs && autoReviewAllowed_()) {
    const item = q.shift();
    done++;
    const n = ottNorm_(item.title);
    const lastRow = sheet.getLastRow();
    const sheetTitles = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues().map(r => ottNorm_(r[0])) : [];
    if (sheetTitles.indexOf(n) !== -1) { skipped.push(item.title + " (already in sheet)"); continue; }

    // Find it on TMDB.
    let hit = null;
    try {
      const res = JSON.parse(UrlFetchApp.fetch("https://api.themoviedb.org/3/search/movie?api_key=" + TMDB_API_KEY +
        "&include_adult=false&query=" + encodeURIComponent(item.title), { muteHttpExceptions: true }).getContentText());
      const want = langCode[String(item.language).toLowerCase()];
      const cands = (res.results || []).filter(m => indianCodes.indexOf(m.original_language) !== -1 &&
        (ottNorm_(m.title) === n || ottNorm_(m.original_title) === n));
      hit = cands.find(m => m.original_language === want) || cands[0] || null;
    } catch (err) { Logger.log("processOttAddQueue_: TMDB search failed for " + item.title + ": " + err); }
    if (!hit) {
      // TMDB often lists new Indian films a few days late: keep it queued and
      // look again tomorrow rather than shutting it out for 20 days.
      if (Date.now() - (item.queued || 0) < 21 * 24 * 60 * 60 * 1000) retry.push(item);
      skipped.push(item.title + " (not on TMDB yet, will retry)");
      continue;
    }
    const rel = String(hit.release_date || "");
    if (!rel || rel > today) { skipped.push(item.title + " (not released yet)"); continue; }
    const existingIds = lastRow > 1 ? sheet.getRange(2, 35, lastRow - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
    if (existingIds.indexOf(String(hit.id)) !== -1) { skipped.push(item.title + " (already in sheet)"); continue; }

    let newRow = null;
    try {
      const langWord = (Object.keys(langCode).find(k => langCode[k] === hit.original_language) || "");
      newRow = sheet.getLastRow() + 1;
      sheet.getRange(newRow, 1).setValue(hit.title + (langWord ? " " + langWord[0].toUpperCase() + langWord.slice(1) : "") + " " + rel.slice(0, 4));
      SpreadsheetApp.flush();
      fillMovieData({ range: sheet.getRange(newRow, 1) });
      SpreadsheetApp.flush();
      const score = Number(sheet.getRange(newRow, 10).getValue());
      if (score >= 50) {
        if (item.date > today) { // arriving later: show it under "Coming to OTT"
          const cols = ottExpectedCols_(sheet);
          sheet.getRange(newRow, cols.p).setValue(item.platform);
          sheet.getRange(newRow, cols.d).setValue(item.date);
        }
        added.push(sheet.getRange(newRow, 1).getValue() + " (" + score + ", " + item.platform + ")");
      } else {
        sheet.deleteRow(newRow);
        SpreadsheetApp.flush();
        rejected[n] = Date.now();
        skipped.push(item.title + " (scored " + (score || "nothing") + ")");
      }
    } catch (err) {
      Logger.log("processOttAddQueue_ failed for " + item.title + ": " + err);
      if (newRow && newRow <= sheet.getLastRow() && !String(sheet.getRange(newRow, 10).getValue())) { try { sheet.deleteRow(newRow); } catch (e) {} }
      skipped.push(item.title + " (error)");
    }
  }
  q = q.concat(retry);
  props.setProperty("OTT_ADD_QUEUE", JSON.stringify(q));
  props.setProperty("OTT_ADD_REJECTED", JSON.stringify(rejected));
  Logger.log("processOttAddQueue_: added " + added.length + ", skipped " + skipped.length + ", left " + q.length);
  return { added: added, skipped: skipped, left: q.length };
}

// Daily ~8am (part of auto-add): re-scores, ONCE, a film that has just
// landed on streaming after a theater run. Its first score was given around
// release, before reviews and word of mouth had settled (the Scene problem);
// by the time it streams they have. Only films that:
//   • landed on streaming in the last 7 days (StreamingSince, col 32),
//   • were released 3+ weeks before that (a theater run first, not a
//     straight-to-OTT film), and
//   • weren't scored in the week before landing (films added once already
//     streaming were scored late enough).
// Up to 5 a day; each film only ever once. Below 50 after the re-score →
// removed, like every other job.
function rescoreNewlyStreaming() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("BULK_RUNNING", String(Date.now()));
  const changed = [], removed = [], failed = [];
  let stoppedEarly = false;
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const n = lastRow - 1;
    const titles = sheet.getRange(2, 1, n, 1).getDisplayValues();
    const scores = sheet.getRange(2, 10, n, 1).getValues();
    const streams = sheet.getRange(2, 15, n, 1).getValues();
    const rels = sheet.getRange(2, 31, n, 1).getValues();
    const sinces = sheet.getRange(2, 32, n, 1).getValues();
    const ids = sheet.getRange(2, 35, n, 1).getValues();
    const DAY = 864e5, now = Date.now();
    const toTime = v => {
      if (v && typeof v.getTime === "function") return v.getTime(); // a date cell
      const m = String(v || "").match(/^(\d{4}-\d{2}-\d{2})/);
      return m ? new Date(m[1] + "T12:00:00").getTime() : NaN;
    };
    const due = [];
    for (let i = 0; i < n; i++) {
      const id = String(ids[i][0]).trim();
      if (!String(titles[i][0]).trim() || !(Number(scores[i][0]) > 0) || !String(streams[i][0]).trim() || !/^\d+$/.test(id)) continue;
      if (props.getProperty("RESTREAM_" + id)) continue; // already re-scored once
      const since = toTime(sinces[i][0]), rel = toTime(rels[i][0]);
      if (isNaN(since) || isNaN(rel) || now - since > 7 * DAY || since - rel < 21 * DAY) continue;
      const scoredAt = Number(props.getProperty("SCORED_" + id) || 0);
      if (scoredAt && scoredAt >= since - 7 * DAY) { props.setProperty("RESTREAM_" + id, String(now)); continue; } // scored late enough already
      due.push({ row: i + 2, id: id, title: String(titles[i][0]), old: Number(scores[i][0]) });
    }
    due.sort((a, b) => b.row - a.row); // bottom-up, so a removal doesn't shift the rest
    let done = 0;
    for (const it of due) {
      if (done >= 5) break;
      if (Date.now() - now > 3.5 * 60 * 1000 || !autoReviewAllowed_()) { stoppedEarly = true; break; }
      props.setProperty("RESTREAM_" + it.id, String(Date.now())); // once, even if it fails
      done++;
      try {
        fillMovieData({ range: sheet.getRange(it.row, 1), forceRescore: true });
        SpreadsheetApp.flush();
        const score = Number(sheet.getRange(it.row, 10).getValue());
        const name = sheet.getRange(it.row, 1).getValue();
        if (score > 0 && score < 50) { sheet.deleteRow(it.row); SpreadsheetApp.flush(); removed.push(name + " (" + it.old + " → " + score + ")"); }
        else changed.push(name + " (" + it.old + " → " + (score || "?") + ")");
      } catch (err) {
        const msg = String(err).replace(/^Error:\s*/, "");
        Logger.log("rescoreNewlyStreaming: failed for " + it.title + ": " + msg);
        failed.push(it.title + " (" + msg.slice(0, 120) + ")");
        if (msg.indexOf("GEMINI_QUOTA") !== -1) { stoppedEarly = true; break; }
      }
    }
  } finally {
    props.deleteProperty("BULK_RUNNING");
  }
  if (changed.length || removed.length || failed.length) {
    showRunSummary_("Re-scored films that just landed on streaming (once each):\n\n" +
      (changed.length ? "Re-scored:\n  " + changed.join("\n  ") : "Re-scored: 0") +
      (removed.length ? "\n\nRemoved (now below 50):\n  " + removed.join("\n  ") : "") +
      (failed.length ? "\n\nFailed:\n  " + failed.join("\n  ") : "") +
      (stoppedEarly ? "\n\n(Stopped early — the next run continues.)" : ""));
  } else {
    showRunSummary_("No films landed on streaming in the last week that need a re-score.");
  }
}

// Daily (twice: 6am and 6pm, part of "Start automatic auto-add"): reviews the
// "Releasing soon" rows that have now come out. autoAddUpcomingReleases adds
// them ahead of release with no score; this scores each one once its release
// date has arrived (stored TMDB id, same as a re-score), keeps it at 50+ and
// removes it below 50, like every other auto-add. A row Gemini can't score yet
// (too new for reviews) is left for the next run. Released more than 45 days
// ago and still unscored = something's wrong with that row; left for a person.
function autoScoreReleasedFilms() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("BULK_RUNNING", String(Date.now()));
  const done = [], removed = [], waiting = [];
  let stoppedEarly = false;
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
    // The night's adding jobs are done by now (1-5am): clear any duplicate
    // rows first, so the same film is never scored or shown twice.
    try { removeDuplicateMoviesCore_(); } catch (e) { Logger.log("Duplicate check failed: " + e); }
    const tz = Session.getScriptTimeZone();
    const today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    const oldest = Utilities.formatDate(new Date(Date.now() - 45 * 864e5), tz, "yyyy-MM-dd");
    const start = Date.now();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const titles = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues();
    const scores = sheet.getRange(2, 10, lastRow - 1, 1).getValues();
    const rels = sheet.getRange(2, 31, lastRow - 1, 1).getValues();
    const due = [];
    for (let i = 0; i < titles.length; i++) {
      if (!String(titles[i][0]).trim() || Number(scores[i][0]) > 0) continue;
      const v = rels[i][0];
      const d = v instanceof Date ? Utilities.formatDate(v, tz, "yyyy-MM-dd") : String(v || "").slice(0, 10);
      if (/^\d{4}-\d{2}-\d{2}$/.test(d) && d <= today && d >= oldest) due.push({ title: String(titles[i][0]), row: i + 2 });
    }
    // Bottom up, so deleting a low scorer doesn't shift the rows still to do.
    due.sort((a, b) => b.row - a.row);
    for (const it of due) {
      if (Date.now() - start > 3.5 * 60 * 1000 || !autoReviewAllowed_()) { stoppedEarly = true; break; } // ~45s a film (+ up to 60s of rate-limit waits); stay under the 6-min limit
      try {
        fillMovieData({ range: sheet.getRange(it.row, 1), forceRescore: true });
        SpreadsheetApp.flush();
        const score = Number(sheet.getRange(it.row, 10).getValue());
        const name = sheet.getRange(it.row, 1).getValue();
        if (!(score > 0)) { waiting.push(name + " (no score yet)"); continue; }
        if (score < 50) { sheet.deleteRow(it.row); SpreadsheetApp.flush(); removed.push(name + " (" + score + ")"); continue; }
        done.push(name + " (" + score + ")");
      } catch (err) {
        const msg = String(err);
        Logger.log("autoScoreReleasedFilms: failed for " + it.title + ": " + msg);
        if (msg.indexOf("GEMINI_QUOTA") !== -1) {
          waiting.push(it.title + " — stopped: " + msg.replace(/^Error:\s*/, "").slice(0, 200));
          stoppedEarly = true;
          break;
        }
        waiting.push(it.title + " (error: " + msg.replace(/^Error:\s*/, "").slice(0, 100) + ")");
      }
    }
  } finally {
    props.deleteProperty("BULK_RUNNING");
  }
  const summary = "Reviewed films that have now released:\n\n" +
    "Scored: " + done.length + (done.length ? "\n  " + done.join("\n  ") : "") +
    (removed.length ? "\n\nRemoved (scored below 50): " + removed.length + "\n  " + removed.join("\n  ") : "") +
    (waiting.length ? "\n\nNot scored yet (will retry next run): " + waiting.length + "\n  " + waiting.join("\n  ") : "") +
    (stoppedEarly ? "\n\n(Stopped early to stay under the time limit — the next run continues.)" : "") +
    (!done.length && !removed.length && !waiting.length ? "\n\nNothing to do: no released film is waiting for a review." : "");
  showRunSummary_(summary);
}

// Daily 4am run (part of "Start automatic auto-add"): its own run, so the
// scoring has the full 6-minute Apps Script limit to itself.
function autoAddOttListedFilms() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty("BULK_RUNNING", String(Date.now()));
  try {
    const r = processOttAddQueue_(3, 4 * 60 * 1000);
    if (r.added.length) showRunSummary_("Added from the OTT listings (US services):\n  " + r.added.join("\n  ") +
      (r.skipped.length ? "\n\nSkipped:\n  " + r.skipped.join("\n  ") : ""));
  } finally {
    props.deleteProperty("BULK_RUNNING");
  }
}

// Menu: add the queued OTT-listing films now (up to 3).
function addOttListedFilmsNow() {
  const r = processOttAddQueue_(3, 4 * 60 * 1000);
  const msg = "Films from the OTT listings (on US services, not in the sheet):\n\n" +
    "Added: " + r.added.length + (r.added.length ? "\n  " + r.added.join("\n  ") : "") +
    (r.skipped.length ? "\n\nSkipped: " + r.skipped.length + "\n  " + r.skipped.join("\n  ") : "") +
    "\n\nStill queued: " + r.left + (r.left ? " (run again, or the 4am job adds up to 3 a day)" : "") +
    (!r.added.length && !r.skipped.length && !r.left ? "\n\nThe queue is empty. It fills when the daily OTT listings sweep finds a film on a US service that isn't in the sheet." : "");
  showRunSummary_(msg);
}

// The Gemini request for one movie's US streaming check (built separately so
// the batch can send several at once).
function geminiStreamingRequest_(title, year, filmLanguage) {
  const prompt = `Using Google Search, check whether the ${filmLanguage || "Indian"} film "${title}" (${year}) is CURRENTLY available to stream in the US right now. Look for real news articles or official platform announcements, not speculation.

SEARCH: run ONE Google search only — "${title}" ${year} streaming US OTT release (JustWatch, the platforms, and Indian OTT listings such as FilmiBeat, OTTplay or 91mobiles usually all show up for it). Answer from those results. Don't run more searches: each one is billed.

IMPORTANT: JioHotstar (formerly Hotstar/Disney+ Hotstar) is confirmed geo-blocked outside India entirely — finding news that a film streams there almost always means India availability, NOT the US. Do not report it as a US confirmation. Also beware Amazon Prime Video specifically — it has SEPARATE regional catalogs, so "on Prime Video" in a general source often means Prime Video India, not the US. Only confirm a platform if the source is clearly US-specific. Require at least two credible sources to agree (e.g. JustWatch, Reelgood, or the platform's own US site) — a single vague mention isn't enough; return "N/A" if you can't cross-verify.
HOLLYWOOD STUDIO THEATRICAL RELEASES ONLY: if (and only if) ${filmLanguage || "Indian"} is English/Hollywood and this had a wide US theatrical opening within roughly the last 30-45 days, be extra skeptical of any streaming claim — the real-world Hollywood norm is a 45+ day exclusivity window before any digital release, longer still before a subscription service. Don't confuse the studio's own streaming service being its eventual home (e.g. a Warner Bros. film will eventually reach HBO Max) or an announced future date with current availability. This does NOT apply to Indian-language films (Tamil, Telugu, Hindi, Malayalam, Kannada, etc.) — Indian OTT platforms routinely pay for much faster exclusive windows (often 3-8 weeks) even for big-budget hits, so a large Indian film streaming within a month of release is normal, not suspicious; evaluate those under the normal cross-verification rules above only.

${streamingDateAndPlatformRules_(title)}

Answer in exactly two lines, nothing else (no explanation, no punctuation):
Line 1: the platform name if you can confirm it is streaming in the US right now (e.g. Netflix), otherwise exactly N/A.
Line 2: if it is NOT streaming yet but a FUTURE OTT premiere date has been announced (by the platform, the makers, or Indian OTT listings such as FilmiBeat, OTTplay, 91mobiles, TrackTollywood, Cinebuds — use the newest report, and the new date if postponed), write UPCOMING: <platform> YYYY-MM-DD — otherwise write UPCOMING: none`;

  return {
    url: geminiUrl_(GEMINI_LITE_MODEL),
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify({
      contents: [{ parts: [{ text: prompt }] }],
      tools: [{ google_search: {} }],
      generationConfig: { temperature: 0.1 }
    }),
    muteHttpExceptions: true
  };
}

// Announced future OTT premiere seen by the per-movie check (its second line,
// "UPCOMING: Netflix 2026-12-18"), kept per title for this run so callers
// can save it to OTTExpected / OTTExpectedDate. Only the US-available
// services count (same five as the listings sweep), and only future dates.
var STREAM_UPCOMING_ = {};
function noteStreamUpcoming_(title, line) {
  delete STREAM_UPCOMING_[title];
  const m = String(line || "").match(/^upcoming\s*:\s*(.+?)\s+(\d{4}-\d{2}-\d{2})/i);
  if (!m) return;
  const platform = ottPlatformName_(m[1]);
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  if (platform && m[2] > today) STREAM_UPCOMING_[title] = { platform: platform, date: m[2] };
}
// After a "not streaming yet" answer: save the announced date if there is one.
function applyStreamUpcoming_(sheet, row, title) {
  const u = STREAM_UPCOMING_[title];
  if (!u) return null;
  try {
    const c = ottExpectedCols_(sheet);
    sheet.getRange(row, c.p).setValue(u.platform);
    sheet.getRange(row, c.d).setValue(u.date);
  } catch (e) { Logger.log("applyStreamUpcoming_: " + e); }
  return u;
}

// One movie, one call (the "check selected movie" menu item and fillMovieData
// paths). The batch sends many of the same requests at once with fetchAll.
function checkStreamingViaGemini_(title, year, filmLanguage) {
  try {
    const req = geminiStreamingRequest_(title, year, filmLanguage);
    const response = UrlFetchApp.fetch(req.url, req);
    return parseGeminiStreamingResponse_(response.getResponseCode(), response.getContentText(), title);
  } catch (err) {
    Logger.log("checkStreamingViaGemini_ failed for " + title + ": " + err);
    return null;
  }
}

function parseGeminiStreamingResponse_(code, bodyText, title) {
  // Return contract: a platform name string means confirmed streaming; ""
  // means Gemini actually answered and confirmed it is NOT streaming
  // (a real "N/A"); null means the check itself failed (HTTP error, rate
  // limit, empty/filtered response, network exception) — that's NOT the
  // same thing as "confirmed not streaming," and callers that care about
  // the difference (refreshStreamingStatus) use it to avoid silently
  // treating "couldn't check" as "checked, nothing found."
  try {
    if (code !== 200) {
      Logger.log("checkStreamingViaGemini_ HTTP " + code + " for '" + title + "': " + bodyText.slice(0, 200));
      return null;
    }
    const data = JSON.parse(bodyText);
    if (!data.candidates || !data.candidates[0]) return null;
    const cand = data.candidates[0];
    if (!cand.content || !cand.content.parts || !cand.content.parts[0]) return null; // empty/filtered response
    // Grounded (Google Search) answers can arrive split across several
    // parts, and despite "return ONLY the platform name" Gemini sometimes
    // adds a sentence after it — which got written into the Streaming
    // column as-is. Join all parts, keep the first non-empty line, and
    // treat anything still sentence-length as unconfirmed rather than a
    // platform name.
    const fullText = cand.content.parts.map(p => p.text || "").join("").trim();
    const allLines = fullText.split("\n").map(l => l.trim()).filter(Boolean);
    noteStreamUpcoming_(title, allLines.find(l => /^upcoming\s*:/i.test(l)) || "");
    const text = (allLines.find(l => !/^upcoming\s*:/i.test(l)) || "");
    if (!text || /^n\/a\b/i.test(text)) return "";
    const cleaned = stripCitationMarkers_(text).replace(/\[\d+(?:\s*,\s*\d+)*\]/g, "").replace(/["'.*]/g, "").trim(); // also numeric citations like [1]
    if (cleaned.length > 60) {
      Logger.log("checkStreamingViaGemini_ got a sentence, not a platform, for '" + title + "': " + cleaned.slice(0, 200));
      return "";
    }
    // Same hard blocklist as the main streamingLive field — JioHotstar is
    // verified India-only, not trusted as a genuine US confirmation even
    // when Gemini names it.
    if (/jiohotstar|^hotstar$|disney\+? ?hotstar/i.test(cleaned)) {
      Logger.log("checkStreamingViaGemini_ rejected '" + cleaned + "' for '" + title + "' — confirmed India-only platform.");
      return "";
    }
    // Same non-platform-status guard as fillMovieData's streamingLive field —
    // this prompt tells Gemini to return "N/A" for a theatrical-only film,
    // but it doesn't always follow that literally; it can report the status
    // it actually found (e.g. "In Theaters") instead. That text would
    // otherwise get written straight into the Streaming column as if it
    // were a confirmed platform.
    if (NON_PLATFORM_STREAMING_ANSWER.test(cleaned)) {
      Logger.log("checkStreamingViaGemini_ rejected '" + cleaned + "' for '" + title + "' — reports a status (e.g. still theatrical), not an actual platform.");
      return "";
    }
    return cleaned;
  } catch (err) {
    Logger.log("parseGeminiStreamingResponse_ failed for " + title + ": " + err);
    return null;
  }
}

// =============================================
// GEMINI: US theatrical release confirmation
// Gates the site's "Now in Theaters" badge / "Likely in Theaters" showtimes
// link. TMDB's release_date is just wherever a film released FIRST — for
// Indian films that's almost always India, not the US — and TMDB's
// per-country release_dates data is too sparse for Tamil/Telugu/etc. films
// to trust (niche US distributors like Ayngaran, Pen Marudhar, AGS Cinemas,
// and Sathya Jyothi Films rarely report to TMDB at all). A plain
// "released recently" check would therefore falsely claim a US theatrical
// run for films that never got one. This does a live search instead.
// =============================================
function checkUSTheatricalRelease_(title, year, filmLanguage) {
  const prompt = `Using Google Search, check whether the ${filmLanguage || "Indian"} film "${title}" (${year}) is CURRENTLY playing in US theaters right now (wide or limited release, including specialty Indian-cinema distributors).

Run ONE Google search only: "${title}" US showtimes Fandango OR AMC OR Ayngaran OR "Pen Marudhar". Answer from those results; don't run more searches (each one is billed).

IMPORTANT: only confirm YES if you find a real ticketing site (Fandango, AMC, Cinemark, Regal, Atom Tickets) or a specialty Indian-cinema US distributor explicitly listing THIS film with US showtimes right now. A film releasing in India, the UK, or elsewhere does NOT count on its own — it must be confirmed for US theaters specifically. If you can't confirm it, say NO rather than guessing.

Return ONLY the single word "YES" or "NO" — nothing else, no explanation, no punctuation.`;

  const url = geminiUrl_(GEMINI_LITE_MODEL);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    tools: [{ google_search: {} }],
    generationConfig: { temperature: 0.1 }
  };

  try {
    const response = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const code = response.getResponseCode();
    const bodyText = response.getContentText();
    if (code !== 200) return false; // any error — treat as "couldn't confirm"
    const data = JSON.parse(bodyText);
    if (!data.candidates || !data.candidates[0]) return false;
    const cand = data.candidates[0];
    if (!cand.content || !cand.content.parts || !cand.content.parts[0]) return false;
    const text = stripCitationMarkers_(cand.content.parts[0].text || "").trim();
    return /^yes$/i.test(text);
  } catch (err) {
    Logger.log("checkUSTheatricalRelease_ failed for " + title + ": " + err);
    return false;
  }
}

function getGeminiSimilarMovies(title, year, lang, director, genre) {
  const langNames = { ta: "Tamil", hi: "Hindi", te: "Telugu", ml: "Malayalam", kn: "Kannada", bn: "Bengali", mr: "Marathi", pa: "Punjabi" };
  const langName = langNames[lang] || lang || "";

  const context = [
    "Title: " + title,
    year ? "Year: " + year : "",
    langName ? "Language: " + langName : "",
    director ? "Director: " + director : "",
    genre ? "Genre: " + genre : ""
  ].filter(Boolean).join("\n");

  const prompt = `You are an expert on Indian cinema giving "if you liked this, you may also like" recommendations.

THE FILM IN QUESTION:
${context}

TASK: Recommend 8 OTHER Indian films that a fan of the above film would genuinely enjoy.

HOW TO CHOOSE (balanced judgment, in this spirit):
- Match the FEEL and THEMES of the film (e.g. a smart cat-and-mouse thriller, a heartfelt family drama, a coming-of-age story, a mass action entertainer). The recommendations should give a similar viewing experience, not just share a genre tag.
- Match the QUALITY BAR. If the film is acclaimed, suggest other well-made films, not random same-genre movies.
- Consider director sensibility, tone, narrative style, and era where relevant.

LANGUAGE PRIORITY:
- Prefer films in the SAME language (${langName || "the film's language"}) FIRST — aim for about half the list.
- Then include strong picks from OTHER Indian languages (cross-language gems a fan would love).

STRICT RULES:
- Only REAL, released Indian films. No web series, no fakes, no upcoming/unreleased titles.
- Do NOT include the film itself, or its own sequels/prequels/remakes.
- Each recommendation must be a film a fan of the original would actually enjoy — choose with care, not just surface genre.
- Prefer reasonably well-known films that exist on TMDB.

Return ONLY a JSON array, no markdown, no preamble, in this exact format:
[
  { "title": "Movie Name", "year": "YYYY", "reason": "one short phrase why it's similar" }
]`;

  const url = geminiUrl_(GEMINI_LITE_MODEL);
  const payload = {
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: { temperature: 0.4 }
  };

  try {
    const response = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const code = response.getResponseCode();
    const bodyText = response.getContentText();
    // If Gemini is unavailable due to quota/credit, signal it so the caller can
    // show an honest "temporarily unavailable" message instead of "none found".
    // Only scan bodyText for these keywords on an actual error code (>=400) —
    // a successful response's own generated text can innocently contain
    // trigger words and cause a false positive if scanned unconditionally.
    if (code === 429 || code === 402 || code === 403) {
      throw new Error("GEMINI_QUOTA");
    }
    if (code >= 400 && /billing|quota|exceeded|balance|credit|RESOURCE_EXHAUSTED|insufficient/i.test(bodyText)) {
      throw new Error("GEMINI_QUOTA");
    }
    const data = JSON.parse(bodyText);
    if (!data.candidates || !data.candidates[0]) return [];
    const cand = data.candidates[0];
    if (!cand.content || !cand.content.parts || !cand.content.parts[0]) return []; // empty/filtered response
    const text = data.candidates[0].content.parts[0].text;
    const cleanText = text.replace(/```json/g, "").replace(/```/g, "").trim();
    return parseGeminiJsonArray_(cleanText);
  } catch (err) {
    Logger.log("Gemini similar failed: " + err);
    if (String(err).indexOf("GEMINI_QUOTA") !== -1) throw err; // bubble up credit issue
    return [];
  }
}


// =============================================
// BACKFILL RELEASE DATES (fast)
// Fills column 31 (ReleaseDate, YYYY-MM-DD) for existing movies
// by looking up each title on TMDB. Skips Gemini scoring, so it's quick.
// Processes in batches to avoid the 6-minute timeout — run again to continue.
// =============================================
function backfillReleaseDates() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  const startTime = new Date().getTime();
  const MAX_RUNTIME = 5 * 60 * 1000; // 5 min safety
  let processed = 0;
  let filled = 0;

  for (let row = 2; row <= lastRow; row++) {
    if (new Date().getTime() - startTime > MAX_RUNTIME) {
      SpreadsheetApp.getActive().toast("Backfilled " + filled + " dates. Run again to continue.");
      return;
    }

    const existing = sheet.getRange(row, 31).getValue();
    if (existing && /^\d{4}-\d{2}-\d{2}/.test(String(existing))) continue; // already has a full date

    const title = String(sheet.getRange(row, 1).getValue()).trim();
    const year = String(sheet.getRange(row, 2).getValue()).trim();
    if (!title) continue;

    processed++;
    try {
      // Strip any trailing year from the title for a clean search
      const cleanTitle = title.replace(/\s+(19|20)\d{2}$/, "").trim();
      let url = "https://api.themoviedb.org/3/search/movie?api_key=" + TMDB_API_KEY +
        "&include_adult=false&query=" + encodeURIComponent(cleanTitle);
      if (year) url += "&primary_release_year=" + encodeURIComponent(year);

      const res = JSON.parse(UrlFetchApp.fetch(url).getContentText());
      const results = res.results || [];
      if (!results.length) continue;

      // Prefer exact title + matching year, else most popular
      const queryLower = cleanTitle.toLowerCase();
      let match = results.find(m => (m.title||"").toLowerCase() === queryLower &&
        m.release_date && m.release_date.substring(0,4) === year);
      if (!match) match = results.filter(m => m.release_date && m.release_date.substring(0,4) === year)
        .sort((a,b)=>b.popularity-a.popularity)[0];
      if (!match) match = results.sort((a,b)=>b.popularity-a.popularity)[0];

      if (match && match.release_date) {
        sheet.getRange(row, 31).setValue(match.release_date);
        filled++;
      }
    } catch (err) {
      Logger.log("Backfill failed for " + title + ": " + err);
    }

    Utilities.sleep(120); // gentle on the API
  }

  SpreadsheetApp.getActive().toast("Backfill complete: " + filled + " release dates filled.");
}




// =============================================
// SAFETY: clear a stuck BULK_RUNNING flag
// If a bulk job was force-stopped (hard stop) the flag might stay set,
// which would keep the onEdit trigger disabled. Run this to clear it.
// =============================================
function clearBulkRunningFlag() {
  PropertiesService.getScriptProperties().deleteProperty("BULK_RUNNING");
  SpreadsheetApp.getActive().toast("BULK_RUNNING flag cleared. Normal auto-fill restored.");
}


// =============================================
// TIDY ALL ROWS — clip text + set every data row to 21px
// One-time cleanup for rows added before auto-tidy existed.
// =============================================
function tidyAllRows() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { SpreadsheetApp.getActive().toast("No data rows to tidy."); return; }

  // Clip all data cells so long text never expands rows
  sheet.getRange(2, 1, lastRow - 1, 34).setWrap(false);

  // Set every data row to a uniform 21px height
  for (let row = 2; row <= lastRow; row++) {
    sheet.setRowHeight(row, 21);
  }
  SpreadsheetApp.getActive().toast("Tidied " + (lastRow - 1) + " rows to 21px height.");
}


// =============================================
// REFRESH STREAMING STATUS — change detection for "New on Streaming"
// Re-checks existing movies' US streaming availability. When a film that had
// NO streaming gains a provider, stamps col 32 (StreamingSince) with today.
// Runs daily via the installable trigger set up by
// startAutoRefreshStreamingStatus() below. Batched to respect the 6-min limit.
// =============================================
// Both bulk streaming jobs used to walk the sheet from row 2 every run and
// stop at their time limit. New movies are appended at the bottom, so once
// enough recent-but-not-yet-streaming rows sat above them, every run spent
// its whole budget re-checking those same top rows and never reached the
// newest ones (e.g. Dorothy, which a one-row check found instantly). Now
// each job remembers when it last checked each movie and goes
// least-recently-checked first: never-checked rows (brand-new additions)
// come first, newest row first, and a run that stops early just leaves the
// rest for the next run instead of starting over.
function streamCheckKey_(prefix, title, year) {
  return prefix + String(title).trim().toLowerCase() + "|" + String(year || "").trim();
}

// items: [{key, row, ...}] — returns them least-recently-checked first.
// Also drops remembered keys for movies no longer in the list (aged out of
// the window, deleted) so the stored map can't grow forever.
function orderByLastStreamCheck_(prefix, items) {
  const props = PropertiesService.getScriptProperties();
  const all = props.getProperties();
  const live = {};
  items.forEach(it => { live[it.key] = true; });
  Object.keys(all).forEach(k => {
    if (k.indexOf(prefix) === 0 && !live[k]) props.deleteProperty(k);
  });
  items.forEach(it => { it.lastChecked = Number(all[it.key] || 0); });
  return items.slice().sort((a, b) => {
    if (a.lastChecked !== b.lastChecked) return a.lastChecked - b.lastChecked;
    return b.row - a.row; // never-checked ties: newest (bottom) row first
  });
}

function markStreamChecked_(key) {
  PropertiesService.getScriptProperties().setProperty(key, String(Date.now()));
}

// End-of-run summary for the long batch jobs, shown in the middle of the
// sheet. NOT getUi().alert(): an alert keeps the script running until
// someone clicks OK, and that wait counts toward Apps Script's 6-min
// limit — a run that finished its work in ~3.5 min was then marked
// "Exceeded maximum execution time" if the dialog sat open a couple of
// minutes. A modeless dialog shows the same way but the script ends
// straight away. (A corner toast was tried first; too easy to miss.)
// Scheduled runs have no one to show it to; the execution log has it.
function showRunSummary_(summary) {
  Logger.log(summary);
  try {
    const html = HtmlService.createHtmlOutput(
      '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5;white-space:pre-wrap;">' +
      escapeHtml_(summary) + '</div>' +
      '<div style="margin-top:16px;text-align:right;"><button onclick="google.script.host.close()" ' +
      'style="font-size:14px;padding:6px 18px;">OK</button></div>'
    ).setWidth(520).setHeight(360);
    SpreadsheetApp.getUi().showModelessDialog(html, "GMDB");
  } catch (e) { /* scheduled run: no one to show it to — the log has it */ }
}

function refreshStreamingStatus() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const startTime = Date.now();
  // Stop starting new rows at 3 min: one row can take a couple of minutes
  // (TMDB + a Gemini search that stalls + the theatrical check — Apps
  // Script can't time out a single fetch), and the low-score sweep still
  // runs after the loop. 4 and 5 min both still hit the hard 6-min limit.
  const CUTOFF_MS = 3 * 60 * 1000;
  let checked = 0, newlyAdded = 0, stoppedEarly = false;
  const newlyAddedTitles = [];
  // Rows where a check genuinely failed (network/HTTP error, or Gemini's
  // fallback errored even after a retry) rather than confirming "not
  // streaming" — these get called out by name in the summary instead of
  // silently looking identical to a clean "nothing found" result.
  const uncertainTitles = [];

  // Order: least-recently-checked first (see orderByLastStreamCheck_), so
  // a movie added minutes ago is still checked on the very next run.
  const oneYearAgo = Date.now() - 365 * 24 * 60 * 60 * 1000;
  const titles = sheet.getRange(2, 1, lastRow - 1, 1).getDisplayValues(); // date-converted titles read as typed
  const years = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  const releaseDates = sheet.getRange(2, 31, lastRow - 1, 1).getValues();

  const candidates = [];
  for (let i = 0; i < releaseDates.length; i++) {
    const title = titles[i][0];
    if (!title) continue;

    // Skip movies released more than a year ago entirely — no TMDB call,
    // no Gemini call, nothing. Without this, an ever-growing catalog means
    // most of each run's limited time budget (and Gemini quota) would go
    // to re-checking years-old titles whose streaming status essentially
    // never changes, at the expense of the recent releases that matter. A
    // movie with no/unparsable ReleaseDate is NOT skipped — better to keep
    // checking an ambiguous date than to silently strand a genuinely-recent
    // row forever.
    const releaseDateRaw = releaseDates[i][0];
    // new Date(null).getTime() is 0 (the Unix epoch), not NaN — an
    // explicit falsy check here avoids that ever being misread as "a
    // genuinely ancient release date" if a blank cell were ever read back
    // as null rather than the empty string getValue() actually returns.
    const releaseTime = releaseDateRaw ? new Date(releaseDateRaw).getTime() : NaN;
    if (!isNaN(releaseTime) && releaseTime < oneYearAgo) continue;
    candidates.push({ key: streamCheckKey_("SCREFRESH_", title, years[i][0]), row: i + 2, i: i, releaseTime: releaseTime });
  }
  const ordered = orderByLastStreamCheck_("SCREFRESH_", candidates);

  for (let n = 0; n < ordered.length; n++) {
    if (Date.now() - startTime > CUTOFF_MS) { stoppedEarly = true; break; }
    const row = ordered[n].row;
    const title = titles[ordered[n].i][0];
    const releaseTime = ordered[n].releaseTime;

    // Use stored TMDB ID when available; otherwise fall back to title search.
    try {
      let tmdbId = String(sheet.getRange(row, 35).getValue()).trim();
      if (!/^\d+$/.test(tmdbId)) {
        const searchUrl = "https://api.themoviedb.org/3/search/movie?api_key=" +
          TMDB_API_KEY + "&include_adult=false&query=" + encodeURIComponent(String(title));
        const sRes = JSON.parse(UrlFetchApp.fetch(searchUrl).getContentText());
        const hit = (sRes.results || [])[0];
        if (!hit) continue;
        tmdbId = String(hit.id);
      }

      const provUrl = "https://api.themoviedb.org/3/movie/" + tmdbId +
        "/watch/providers?api_key=" + TMDB_API_KEY;
      const provData = JSON.parse(UrlFetchApp.fetch(provUrl).getContentText());

      // BUG FIX: this was only checking flatrate/free/ads, silently missing
      // rent/buy-only availability (e.g. Amazon Video, Google Play, YouTube
      // rentals) — a common case for newer titles not yet on a subscription
      // service. fillMovieData already checks all five categories; this
      // function's separate copy of the same logic didn't match, which is
      // exactly why a manual re-score could find streaming info that this
      // refresh function then failed to detect on its own.
      // streamType tracked the same way as fillMovieData's own provider
      // detection (ads folds into "free") so the OTTInfo label below reads
      // identically regardless of which code path found it.
      let streaming = "";
      let streamType = "";
      if (provData.results && provData.results.US) {
        const us = provData.results.US;
        if (us.flatrate && us.flatrate.length) { streaming = us.flatrate.map(p => p.provider_name).join(", "); streamType = "stream"; }
        else if (us.free && us.free.length) { streaming = us.free.map(p => p.provider_name).join(", "); streamType = "free"; }
        else if (us.ads && us.ads.length) { streaming = us.ads.map(p => p.provider_name).join(", "); streamType = "free"; }
        else if (us.rent && us.rent.length) { streaming = us.rent.map(p => p.provider_name).join(", "); streamType = "rent"; }
        else if (us.buy && us.buy.length) { streaming = us.buy.map(p => p.provider_name).join(", "); streamType = "buy"; }
      }

      // GAP FIX: this function only ever checked US availability — UK
      // (col 41, StreamingUK) was set once by fillMovieData at add-time and
      // then NEVER rechecked by this periodic refresh, so it went stale
      // forever even as US availability kept getting updated on every run.
      // Same watch/providers response already covers GB, no extra API call.
      let streamingUK = "";
      if (provData.results && provData.results.GB) {
        const gb = provData.results.GB;
        if (gb.flatrate && gb.flatrate.length) streamingUK = gb.flatrate.map(p => p.provider_name).join(", ");
        else if (gb.free && gb.free.length) streamingUK = gb.free.map(p => p.provider_name).join(", ");
        else if (gb.ads && gb.ads.length) streamingUK = gb.ads.map(p => p.provider_name).join(", ");
        else if (gb.rent && gb.rent.length) streamingUK = gb.rent.map(p => p.provider_name).join(", ");
        else if (gb.buy && gb.buy.length) streamingUK = gb.buy.map(p => p.provider_name).join(", ");
      }
      const existingStreamingUK = sheet.getRange(row, 41).getValue();
      if (streamingUK || !existingStreamingUK) {
        sheet.getRange(row, 41).setValue(streamingUK);
      }

      const prevStreaming = sheet.getRange(row, 15).getValue();
      const sinceCell = sheet.getRange(row, 32);
      const prevSince = sinceCell.getValue();

      // relTime already read above (the 1-year skip) — reused here.
      const relTime = releaseTime;
      const isRecent = !isNaN(relTime) && relTime <= Date.now() && relTime >= (Date.now() - 5 * 30 * 24 * 60 * 60 * 1000); // 5 months, matches the website's "New on Streaming" window

      // No Gemini fallback here: a recent movie with no streaming yet is
      // exactly what checkStreamingOnlyRecentReleases checks (last 6
      // months, no Streaming value) on its own schedule, so asking Gemini
      // again here just paid twice for the same answer. This refresh sticks
      // to TMDB, which is free.

      // Same protection as fillMovieData: only overwrite if we actually
      // found something this time. A transient TMDB/JustWatch data gap
      // shouldn't wipe out previously-confirmed streaming info. This DOES
      // still allow genuine removals to clear the stamp below — that's
      // this function's actual job — just not from a single empty check
      // that might just be a momentary data hiccup rather than a real exit.
      if (streaming || !prevStreaming) {
        sheet.getRange(row, 15).setValue(streaming);
      }

      // BUG FIX: this function was updating the raw Streaming column (15)
      // above but never touching OTTInfo (col 16) — the human-readable
      // label ("Stream on Netflix (US)") that card ribbons and the "Where
      // to Watch" panel actually display with priority over column 15. A
      // platform change (e.g. Netflix -> Amazon) or a genuine removal
      // would update column 15 correctly but leave the visible label
      // frozen at whatever fillMovieData originally wrote, months earlier
      // — this was the actual cause of "streaming info doesn't update."
      // Same protect-existing condition as column 15 just above, and the
      // same label format fillMovieData uses (typeLabel falls back to
      // "Available" for the Gemini-fallback case, where streamType is
      // still "" since only the TMDB branch above sets it).
      if (streaming) {
        const typeLabel = { stream: "Stream", free: "Free", rent: "Rent", buy: "Buy" }[streamType] || "Available";
        sheet.getRange(row, 16).setValue(typeLabel + " on " + streaming + " (US)");
      } else if (!prevStreaming) {
        sheet.getRange(row, 16).setValue("");
      }

      // STAMP: if there's streaming right now, it's a recent release, and
      // the stamp itself is simply missing — set it. This does NOT require
      // *this specific run* to have witnessed the text go from blank to
      // filled — that stricter condition meant this function could never
      // fix a row where the streaming text was already filled (e.g. by a
      // manual re-score) but the stamp itself never got set. Matches
      // fillMovieData's own (already correct) stamping logic.
      if (streaming && !prevSince && isRecent) {
        sinceCell.setValue(new Date());
        newlyAdded++;
        newlyAddedTitles.push(String(title) + " (" + streaming + ")");
      }
      // NOTE: deliberately no "clear the stamp if !streaming" branch here
      // anymore. It used to clear col 32 whenever THIS run alone failed to
      // reconfirm streaming (!streaming && prevStreaming) — but that's the
      // exact same momentary TMDB/Gemini miss that col 15 right above
      // correctly shrugs off without touching the data (streaming || !prevStreaming
      // never overwrites a real value with empty). Treating one run's gap as
      // "confirmed removal" for the stamp while NOT treating it that way for
      // the streaming text itself was inconsistent, and wiped real
      // StreamingSince dates for movies that never actually left streaming
      // (e.g. Thaai Kizhavi: Apple TV/Hulu never left col 15, but this
      // branch cleared col 32 anyway on a single miss). A real removal
      // still isn't lost forever — re-running this refresh, or a manual
      // re-score, will simply never re-set a stamp that's already blank.

      // --- US theatrical re-check (col 43) ---
      // A film added right at release might not be listed on ticketing
      // sites yet when fillMovieData first checked. Give it more chances
      // on each later run of this sweep, but only while it's still a real
      // "Now in Theaters" candidate — recent, not yet confirmed, and not
      // yet streaming (once it's streaming the theatrical badge no longer
      // applies regardless, and once it's aged past 60 days the badge
      // could never show either way, so don't waste a Gemini call).
      const existingUsTheatrical = sheet.getRange(row, 43).getValue();
      const daysSinceRelease = isNaN(relTime) ? null : (Date.now() - relTime) / (24 * 60 * 60 * 1000);
      if (!existingUsTheatrical && !streaming && daysSinceRelease !== null && daysSinceRelease >= 0 && daysSinceRelease <= 60 &&
          Date.now() - startTime < CUTOFF_MS) { // skip once out of time — the next run gets it
        const yr2 = sheet.getRange(row, 2).getValue();
        const lg2 = sheet.getRange(row, 30).getValue();
        if (checkUSTheatricalRelease_(String(title), String(yr2), String(lg2))) {
          sheet.getRange(row, 43).setValue("Yes");
        }
        Utilities.sleep(1000); // pace Gemini calls between rows in this loop
      }

      checked++;
      markStreamChecked_(ordered[n].key); // only on success — a failed row stays first in line
    } catch (err) {
      Logger.log("Refresh failed for '" + title + "' row " + row + ": " + err);
      // A hard failure (network error, TMDB throwing on a rate limit, etc.)
      // used to just vanish into the execution log — the row was silently
      // skipped and nothing in the Sheet UI showed it. Surface it in the
      // summary instead, same as a failed Gemini fallback above.
      uncertainTitles.push(String(title));
      markStreamChecked_(ordered[n].key); // back of the line, so a row that keeps failing can't block every run
    }
  }

  // Whether every recent movie got (re)checked this run; if not, the next
  // run starts with the ones this run didn't reach.
  const finishedFullSweep = !stoppedEarly;
  const newlyAddedList = newlyAddedTitles.length
    ? "\n" + newlyAddedTitles.map(t => "• " + t).join("\n")
    : "";
  // Cap the list shown — a bad run of API errors could in principle flag
  // dozens of rows, and the alert dialog shouldn't turn into a wall of text.
  const uncertainList = uncertainTitles.length
    ? "\n\nCouldn't fully confirm (network/API hiccup — re-run to retry): \n" +
      uncertainTitles.slice(0, 15).map(t => "• " + t).join("\n") +
      (uncertainTitles.length > 15 ? "\n…and " + (uncertainTitles.length - 15) + " more" : "")
    : "";

  // Piggyback the standing score-floor sweep onto this same daily run (and
  // this same manual menu click) rather than needing its own trigger — see
  // sweepLowScoringMovies_ for why this exists as an ongoing check and not
  // just a one-time gate.
  let sweepRemoved = [];
  try {
    sweepRemoved = sweepLowScoringMovies_();
  } catch (sweepErr) {
    Logger.log("sweepLowScoringMovies_ failed: " + sweepErr);
  }
  const sweepList = sweepRemoved.length
    ? "\n\nRemoved for scoring below " + AUTO_SWEEP_FLOOR + ": \n" +
      sweepRemoved.map(t => "• " + t.title + " (" + t.score + ")").join("\n")
    : "";

  const summary = "Streaming refresh done.\n\n" +
    "Checked: " + checked + " movie(s) released within the last year.\n" +
    "Newly on streaming: " + newlyAdded + newlyAddedList +
    (finishedFullSweep ? "" : "\n\nRan out of time with " + (ordered.length - checked) + " recent movie(s) left — the next run starts with those.") +
    uncertainList + sweepList;
  showRunSummary_(summary);
}

// The auto-add bots (autoAddNewReleasesCore / autoAddNewlyStreamingCore)
// only ever apply their SCORE_THRESHOLD once, at the moment they first
// discover and score a candidate — it's an entry gate, not a standing rule.
// A movie that passed at, say, 55 can later drift below that on any
// subsequent re-score (manual re-score, or Gemini simply landing on a
// different number as more reviews surface over time) and nothing catches
// it, since none of the re-score functions (rescoreOneMovie,
// rescoreFiveMovies, rescoreHighlightedRows) have any floor at all. This is
// the unattended counterpart to the manual "Remove low-scoring movies"
// menu item — same sweep logic, but no confirmation dialog (there's no UI
// session to show one to when this runs from the daily trigger), and a
// lower floor matching the auto-add bots' own bar rather than the manual
// tool's more conservative 65. Returns what it removed so the caller can
// fold it into its own summary/log instead of showing a second dialog.
const AUTO_SWEEP_FLOOR = 50;
function sweepLowScoringMovies_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  // One batch read instead of two cell reads per row — on a big sheet the
  // per-cell version alone took long enough to push the daily refresh past
  // Apps Script's 6-min limit.
  const vals = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
  const toRemove = [];
  for (let row = 2; row <= lastRow; row++) {
    const title = vals[row - 2][0];
    const score = Number(vals[row - 2][9]);
    if (title && score > 0 && score < AUTO_SWEEP_FLOOR) {
      toRemove.push({ row: row, title: title, score: score });
    }
  }
  if (!toRemove.length) return [];

  // Delete bottom-up so earlier row numbers stay valid mid-loop.
  toRemove.sort((a, b) => b.row - a.row).forEach(t => sheet.deleteRow(t.row));
  Logger.log("sweepLowScoringMovies_ removed " + toRemove.length + " movie(s) below " + AUTO_SWEEP_FLOOR + ": " +
    toRemove.map(t => t.title + " (" + t.score + ")").join(", "));
  return toRemove;
}
// instead of depending on someone remembering to click the menu item.
// Safe to run again later — clears any existing trigger for this function
// first so it's never duplicated.
// The three auto-add jobs only ever ran when someone clicked them in the
// menu — no trigger existed — so a night with nobody clicking added
// nothing. Daily, spread out so they don't overlap each other or the 3am
// streaming refresh. Each stops itself at 3 minutes and remembers
// rejections, so the next day's run picks up where this one left off.
const AUTO_ADD_SCHEDULE = [
  { fn: "autoAddNewReleases", hour: 1 },
  { fn: "autoAddUpcomingReleases", hour: 2 },
  { fn: "dailyOttListings", hour: 3 },
  { fn: "autoAddOttListedFilms", hour: 4 },
  { fn: "autoScoreReleasedFilms", hour: 6 },
  { fn: "geminiHealthCheck", hour: 7 },
  { fn: "rescoreNewlyStreaming", hour: 8 },
  { fn: "autoScoreReleasedFilms", hour: 18 },
  { fn: "autoAddNewlyStreaming", hour: 5 }
];
function startAutoAddMovies() {
  stopAutoAddMovies();
  AUTO_ADD_SCHEDULE.forEach(j => ScriptApp.newTrigger(j.fn).timeBased().everyDays(1).atHour(j.hour).create());
  SpreadsheetApp.getActive().toast("New releases (~1am), upcoming releases (~2am), the OTT listings (~3am), films from them (~4am) and newly-streaming movies (~5am) will now be added automatically every day, Releasing-soon films get reviewed once they're out (~6am and ~6pm), and films that just landed on streaming get re-scored once (~8am). You'll get an email when new releases are added.", "GMDB", 10);
}

function stopAutoAddMovies() {
  const names = AUTO_ADD_SCHEDULE.map(j => j.fn);
  const triggers = ScriptApp.getProjectTriggers().filter(t => names.indexOf(t.getHandlerFunction()) !== -1);
  triggers.forEach(t => ScriptApp.deleteTrigger(t));
  return triggers.length;
}

function startAutoRefreshStreamingStatus() {
  stopAutoRefreshStreamingStatus();
  ScriptApp.newTrigger("refreshStreamingStatus").timeBased().everyDays(1).atHour(3).create();
  SpreadsheetApp.getActive().toast("Streaming info will now refresh automatically once a day (~3am). Existing movies get re-checked for new US/UK streaming availability without anyone needing to click the menu.", "GMDB", 10);
}

// Removes the daily trigger — streaming info then only refreshes when the
// menu item is clicked by hand again.
function stopAutoRefreshStreamingStatus() {
  const triggers = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "refreshStreamingStatus");
  triggers.forEach(t => ScriptApp.deleteTrigger(t));
  return triggers.length;
}

// Same idea as startAutoRefreshStreamingStatus above, for
// checkStreamingOnlyRecentReleases: one run only fits ~20 movies in its
// 3-minute budget, and the backlog is ~100, so hand-clicking through it
// isn't workable. Every 4 hours, with each movie re-checked only once a
// day (RECHECK_HOURS there): six runs fit ~120 movies, so ~100 clear
// daily on their own for ~100 small Gemini calls a day. Hourly would buy
// nothing — the cost is set by how often each movie is re-checked.
function startAutoCheckStreamingRecentReleases() {
  stopAutoCheckStreamingRecentReleases();
  ScriptApp.newTrigger("checkStreamingOnlyRecentReleases").timeBased().everyHours(4).create();
  SpreadsheetApp.getActive().toast("Will now check recent releases for new US streaming automatically every 4 hours — each movie gets checked once a day. No need to click anything.", "GMDB", 10);
}

function stopAutoCheckStreamingRecentReleases() {
  const triggers = ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "checkStreamingOnlyRecentReleases");
  triggers.forEach(t => ScriptApp.deleteTrigger(t));
  return triggers.length;
}

// =============================================
// ONE-OFF CLEANUP: clear bogus "streaming" labels written before the
// NON_PLATFORM_STREAMING_ANSWER guard existed. Gemini's streamingLive /
// streamingLiveUK / checkStreamingViaGemini_ answers weren't always a real
// platform name — for a still-theatrical film it could report that status
// itself (e.g. "In Theaters") instead of the requested "N/A", which then
// got written into the Streaming/OTTInfo/StreamingUK columns as if it were
// a confirmed provider. That bogus non-empty text then read as truthy to
// every later "is this movie streaming" check, including wrongly stamping
// StreamingSince. Safe to run repeatedly — only touches cells that still
// match the bad-answer pattern; a real platform name is never affected.
// =============================================
function cleanupBogusStreamingLabels() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const titles = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const streamingCol = sheet.getRange(2, 15, lastRow - 1, 1).getValues();
  const ottInfoCol = sheet.getRange(2, 16, lastRow - 1, 1).getValues();
  const streamingUKCol = sheet.getRange(2, 41, lastRow - 1, 1).getValues();

  let fixed = 0;
  const fixedTitles = [];

  for (let i = 0; i < titles.length; i++) {
    const row = i + 2;
    const title = titles[i][0];
    if (!title) continue;

    let rowFixed = false;

    const streamingVal = String(streamingCol[i][0] || "");
    if (streamingVal && NON_PLATFORM_STREAMING_ANSWER.test(streamingVal)) {
      sheet.getRange(row, 15).setValue("");
      // The StreamingSince stamp was only ever set because this bogus,
      // non-empty text read as "currently streaming" — clear it too so the
      // next refresh can re-derive it correctly instead of keeping a date
      // that was never a real streaming debut.
      sheet.getRange(row, 32).setValue("");
      rowFixed = true;
    }

    const ottInfoVal = String(ottInfoCol[i][0] || "");
    if (ottInfoVal && NON_PLATFORM_STREAMING_ANSWER.test(ottInfoVal)) {
      sheet.getRange(row, 16).setValue("");
      rowFixed = true;
    }

    const streamingUKVal = String(streamingUKCol[i][0] || "");
    if (streamingUKVal && NON_PLATFORM_STREAMING_ANSWER.test(streamingUKVal)) {
      sheet.getRange(row, 41).setValue("");
      rowFixed = true;
    }

    if (rowFixed) {
      fixed++;
      fixedTitles.push(String(title));
    }
  }

  const list = fixedTitles.length
    ? "\n\n" + fixedTitles.slice(0, 25).map(t => "• " + t).join("\n") +
      (fixedTitles.length > 25 ? "\n…and " + (fixedTitles.length - 25) + " more" : "")
    : "";
  SpreadsheetApp.getUi().alert(
    "Cleared bogus streaming labels on " + fixed + " row(s)." +
    (fixed ? " Run \"Update streaming info\" afterward to re-derive the real status for these." : "") +
    list
  );
}

// =============================================
// BACKFILL MISSING DIRECTORS (fast, no Gemini calls)
// Re-fetches ONLY the director for rows where column 3 is blank
// but a TMDB ID (col 35) is already stored. Cheap and safe to re-run.
// =============================================
function backfillMissingDirectors() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  const startTime = new Date().getTime();
  const MAX_RUNTIME = 5 * 60 * 1000;
  let filled = 0, checked = 0;

  for (let row = 2; row <= lastRow; row++) {
    if (new Date().getTime() - startTime > MAX_RUNTIME) {
      SpreadsheetApp.getActive().toast("Backfilled " + filled + " directors. Run again to continue.");
      return;
    }

    const title = sheet.getRange(row, 1).getValue();
    const director = sheet.getRange(row, 3).getValue();
    const tmdbId = String(sheet.getRange(row, 35).getValue()).trim();

    if (!title || director || !/^\d+$/.test(tmdbId)) continue;

    checked++;
    try {
      const creditsUrl = "https://api.themoviedb.org/3/movie/" + tmdbId + "/credits?api_key=" + TMDB_API_KEY;
      const credits = JSON.parse(UrlFetchApp.fetch(creditsUrl).getContentText());
      const foundDirector = (credits.crew || []).find(p => p.job === "Director")?.name || "";
      if (foundDirector) {
        sheet.getRange(row, 3).setValue(foundDirector);
        filled++;
      }
    } catch (err) {
      Logger.log("Director backfill failed for row " + row + " (" + title + "): " + err);
    }
    Utilities.sleep(150);
  }

  SpreadsheetApp.getActive().toast("Director backfill: checked " + checked + ", filled " + filled + ".", "GMDB", 6);
}

// =============================================
// BACKFILL ONE MISSING STORYLINE / TRIVIA (single row)
// Finds the next row missing Storyline (col 33) or Trivia (col 34),
// calls Gemini for just that one movie, and writes back ONLY those two
// fields. No bulk/auto-continuing version — same reasoning as above.
// =============================================
function backfillOneStorylineTrivia() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();

  for (let row = 2; row <= lastRow; row++) {
    const title = sheet.getRange(row, 1).getValue();
    if (!title) continue;
    const storyline = sheet.getRange(row, 33).getValue();
    const trivia = sheet.getRange(row, 34).getValue();
    if (storyline && trivia) continue;

    const year = sheet.getRange(row, 2).getValue();
    try {
      const aiReview = getGeminiMovieReview(String(title), String(year));
      if (!storyline && aiReview.storyline) sheet.getRange(row, 33).setValue(aiReview.storyline);
      if (!trivia && aiReview.trivia) sheet.getRange(row, 34).setValue(aiReview.trivia);
      SpreadsheetApp.getActive().toast("Filled storyline/trivia: " + title, "GMDB", 6);
    } catch (err) {
      SpreadsheetApp.getUi().alert("Failed for '" + title + "':\n\n" + err);
    }
    return;
  }

  SpreadsheetApp.getActive().toast("No missing storyline/trivia found!", "GMDB", 5);
}

// =============================================
// BACKFILL MISSING TMDB IDs (fast, no Gemini calls)
// Re-searches TMDB ONLY for rows where TMDbID (col 35) is blank,
// using stored Year (col 2) + Language (col 30) to disambiguate.
// Writes back ONLY the TMDbID column.
// =============================================
function backfillMissingTMDbID() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  const startTime = new Date().getTime();
  const MAX_RUNTIME = 5 * 60 * 1000;
  const TMDB_ID_COL = 35;
  let filled = 0, checked = 0;

  const indianLanguages = ["ta", "hi", "te", "ml", "kn", "bn", "mr"];
  const nameToCode = { tamil:"ta", hindi:"hi", telugu:"te", malayalam:"ml", kannada:"kn", bengali:"bn", marathi:"mr" };

  function rankResults(results, queryLower) {
    return results.slice().sort((a, b) => {
      const aExact = (a.title || "").toLowerCase().trim() === queryLower ? 1 : 0;
      const bExact = (b.title || "").toLowerCase().trim() === queryLower ? 1 : 0;
      if (aExact !== bExact) return bExact - aExact;
      return b.popularity - a.popularity;
    });
  }

  for (let row = 2; row <= lastRow; row++) {
    if (new Date().getTime() - startTime > MAX_RUNTIME) {
      SpreadsheetApp.getActive().toast("Backfilled " + filled + " TMDB IDs. Run again to continue.", "GMDB", 8);
      return;
    }

    const title = String(sheet.getRange(row, 1).getValue()).trim();
    const existingId = String(sheet.getRange(row, TMDB_ID_COL).getValue()).trim();
    if (!title || /^\d+$/.test(existingId)) continue;

    checked++;
    try {
      const forcedYear = String(sheet.getRange(row, 2).getValue()).trim();
      const storedLangName = String(sheet.getRange(row, 30).getValue()).trim().toLowerCase();
      const forcedLanguage = nameToCode[storedLangName] || null;
      const queryLower = title.toLowerCase();

      const searchUrl = "https://api.themoviedb.org/3/search/movie?api_key=" + TMDB_API_KEY +
        "&include_adult=false&query=" + encodeURIComponent(title);
      const res = JSON.parse(UrlFetchApp.fetch(searchUrl).getContentText());
      let results = res.results || [];
      if (!results.length) continue;

      let movie = null;
      if (forcedYear && forcedLanguage) {
        const both = results.filter(m => m.release_date && m.release_date.substring(0,4) === forcedYear && m.original_language === forcedLanguage);
        movie = rankResults(both, queryLower)[0];
      }
      if (!movie && forcedYear) {
        const yearMatches = results.filter(m => m.release_date && m.release_date.substring(0,4) === forcedYear);
        movie = rankResults(yearMatches, queryLower)[0];
      }
      if (!movie) {
        const langFiltered = results.filter(m => forcedLanguage ? m.original_language === forcedLanguage : indianLanguages.includes(m.original_language));
        movie = rankResults(langFiltered, queryLower)[0];
      }
      if (!movie) movie = rankResults(results, queryLower)[0];

      if (movie && movie.id) {
        sheet.getRange(row, TMDB_ID_COL).setValue(movie.id);
        filled++;
      }
    } catch (err) {
      Logger.log("TMDbID backfill failed for row " + row + " (" + title + "): " + err);
    }
    Utilities.sleep(150);
  }

  SpreadsheetApp.getActive().toast("TMDbID backfill: checked " + checked + ", filled " + filled + ".", "GMDB", 8);
}

// =============================================
// REMOVE SHORT FILMS (existing catalog cleanup)
// One-off sweep for short films that slipped in before the
// SHORT_FILM_MAX_MINUTES guard existed (fillMovieData and
// autoAddUpcomingReleasesCore now reject these at add time — see
// SHORT_FILM_MAX_MINUTES near the top of this file for why). Cheap: one
// TMDB details call per row, no Gemini cost. Only checks rows with a
// stored TMDbID (col 35) — a row without one needs "Backfill missing TMDB
// IDs" run first before this can see it.
// =============================================
function removeShortFilms() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Movies");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const toRemove = [];
  for (let row = 2; row <= lastRow; row++) {
    const title = sheet.getRange(row, 1).getValue();
    const tmdbId = String(sheet.getRange(row, 35).getValue()).trim();
    if (!title || !/^\d+$/.test(tmdbId)) continue;
    try {
      const detailsUrl = "https://api.themoviedb.org/3/movie/" + tmdbId + "?api_key=" + TMDB_API_KEY;
      const details = JSON.parse(UrlFetchApp.fetch(detailsUrl).getContentText());
      if (details.runtime > 0 && details.runtime < SHORT_FILM_MAX_MINUTES) {
        toRemove.push({ row: row, title: title, runtime: details.runtime });
      }
    } catch (err) {
      Logger.log("Short-film check failed for row " + row + " (" + title + "): " + err);
    }
    Utilities.sleep(150);
  }

  if (!toRemove.length) {
    SpreadsheetApp.getUi().alert("No short films found (checked every row with a TMDB ID on file).");
    return;
  }

  const list = toRemove.map(t => "• " + t.title + " (" + t.runtime + " min)").join("\n");
  const ui = SpreadsheetApp.getUi();
  const resp = ui.alert(
    "Remove " + toRemove.length + " short film(s)?",
    list + "\n\nThis cannot be undone.",
    ui.ButtonSet.YES_NO
  );
  if (resp !== ui.Button.YES) {
    SpreadsheetApp.getActive().toast("Cancelled — nothing removed.", "GMDB", 5);
    return;
  }

  // Delete bottom-up so row numbers stay valid
  toRemove.sort((a, b) => b.row - a.row).forEach(t => sheet.deleteRow(t.row));
  SpreadsheetApp.getActive().toast("Removed " + toRemove.length + " short film(s).", "GMDB", 8);
}


// Daily ~7am (part of auto-add): one tiny Gemini request. If Google refuses
// it because the prepaid credit is used up, the monthly spend cap is
// reached or the key stopped working, email the sheet's owner (at most once
// a day) with Google's own reason and where to fix it. Costs a tiny fraction
// of a cent.
function geminiHealthCheck() {
  let code = 0, reason = "";
  try {
    const res = UrlFetchApp.fetch(geminiUrl_(GEMINI_LITE_MODEL), {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ parts: [{ text: "Reply with the single word OK." }] }], generationConfig: { temperature: 0, maxOutputTokens: 5, thinkingConfig: { thinkingLevel: "LOW" } } })
    });
    code = res.getResponseCode();
    if (code !== 200) {
      try { reason = (JSON.parse(res.getContentText()).error || {}).message || ""; } catch (e) { reason = res.getContentText().slice(0, 300); }
    }
  } catch (err) {
    code = -1; reason = String(err);
  }
  Logger.log("geminiHealthCheck: HTTP " + code + (reason ? " — " + reason.slice(0, 200) : ""));
  if (code === 200) return;

  const props = PropertiesService.getScriptProperties();
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
  if (props.getProperty("GEMINI_ALERT_LAST") === today) return; // one email a day
  props.setProperty("GEMINI_ALERT_LAST", today);

  const what = /prepay|credit|balance/i.test(reason) ? "Your Gemini prepaid credit has run out."
    : /spend|spending cap/i.test(reason) ? "Your Gemini monthly spend cap has been reached."
    : "Gemini isn't answering (HTTP " + code + ").";
  const fix = /prepay|credit|balance/i.test(reason) ? "Add credit: https://aistudio.google.com/projects (open your project, then Billing)."
    : /spend|spending cap/i.test(reason) ? "Raise the cap: https://aistudio.google.com/spend (Edit spend cap)."
    : "Check https://aistudio.google.com (Usage and Billing), then run 🎬 GMDB → 🛠 Fix → Test Gemini models.";
  const body = what + "\n\n" +
    "Until it's fixed, new films aren't scored, the OTT listings and streaming checks pause, and Ask Masala Meter shows answers from the catalog instead of AI picks. The website itself keeps working.\n\n" +
    fix + "\n\nGoogle's message: " + (reason || "(none)") + "\n\n— Masala Meter's daily Gemini check";
  try {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), "Masala Meter — Gemini is off: " + what.replace(/\.$/, ""), body);
  } catch (err) {
    Logger.log("geminiHealthCheck: email failed: " + err);
  }
}

// Menu: Test Gemini models. Sends one tiny request to each model named at
// the top (GEMINI_MODEL, GEMINI_LITE_MODEL) and shows which model Google
// actually answered with, so a renamed or retired model shows up here
// instead of as silent failures in the daily jobs.
function testGeminiModels() {
  const lines = [];
  [["Quality (scoring)", GEMINI_MODEL], ["Routine (Ask, checks)", GEMINI_LITE_MODEL]].forEach(([label, model]) => {
    try {
      const res = UrlFetchApp.fetch(geminiUrl_(model), {
        method: "post", contentType: "application/json", muteHttpExceptions: true,
        payload: JSON.stringify({ contents: [{ parts: [{ text: "Reply with the single word OK." }] }], generationConfig: { temperature: 0, thinkingConfig: { thinkingLevel: "LOW" } } })
      });
      const code = res.getResponseCode();
      let body = {};
      try { body = JSON.parse(res.getContentText()); } catch (e) { /* not JSON */ }
      if (code === 200) {
        const text = (((body.candidates || [])[0] || {}).content || {}).parts ? body.candidates[0].content.parts.map(p => p.text || "").join("").trim() : "";
        lines.push("✅ " + label + ": " + model + " → answered by " + (body.modelVersion || "?") + (text ? " (\"" + text.slice(0, 20) + "\")" : ""));
      } else {
        lines.push("❌ " + label + ": " + model + " → HTTP " + code + ": " + String((body.error || {}).message || res.getContentText()).slice(0, 200));
      }
    } catch (err) {
      lines.push("❌ " + label + ": " + model + " → " + String(err).slice(0, 200));
    }
  });
  const msg = lines.join("\n\n");
  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert("Gemini models", msg, SpreadsheetApp.getUi().ButtonSet.OK); } catch (e) { /* run from the editor */ }
  return msg;
}
