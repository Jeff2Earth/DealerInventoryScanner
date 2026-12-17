import { useState, useRef, useMemo, useEffect, useLayoutEffect } from "react";
import * as XLSX from "xlsx";
import { Upload, Search, Trash2, ChevronUp, ChevronDown, Loader2, AlertTriangle, X, Gauge, FileSpreadsheet, Download, FolderOpen, Mic } from "lucide-react";

// ---- Google Drive integration ----
// Lets "Cloud Drive" list files from one specific folder and import
// whichever one is tapped, using the same pipeline as a local upload.
const GOOGLE_API_KEY = "AIzaSyB83DBxB4RhCKSVO204UAJwttYn9c5O7sM";
const GOOGLE_CLIENT_ID = "188213564865-kccradb2a14ghtr4hkjsvmlmvan6f1h8.apps.googleusercontent.com";
const GOOGLE_DRIVE_FOLDER_ID = "15FRZCsq1RHTn0Ur5B93bqv3MfKCC42kp";
const GOOGLE_DRIVE_SCOPE = "https://www.googleapis.com/auth/drive.readonly";

// ---- design tokens ----
// bg: #1B1D22 (warm charcoal, not pure black)
// panel: #24272E
// paper row: #22252B / #26292F stripe
// ink: #ECE7DC
// muted ink: #9A9C9E
// amber (in-stock): #F2A93B
// teal (service/detail): #3FA796
// rust (vendor/transit): #C1502E
// slate-blue (line/borders): #3A3F49

const STATUS_COLORS = {
  "IN-STOCK": "#3FA796",
  "SERVICE": "#F2A93B",
  "DETAIL": "#7C8CD8",
  "VENDOR": "#C1502E",
  "IN-TRANSIT": "#C98BD9",
};

function statusColor(s) {
  return STATUS_COLORS[(s || "").toUpperCase()] || "#9A9C9E";
}

function parseMoney(v) {
  if (v === null || v === undefined || v === "") return null;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? null : n;
}

// Added to every vehicle's price on import (not retroactive to already-saved
// data). Change the number here, or set to 0 to turn it off.
// Simple shared password gate — change this string any time you want a new
// password. Once someone enters it correctly on a device, that device
// won't be asked again (remembered via localStorage) unless they clear
// their browser data.
const APP_PASSWORD = "MMTROCKS";

// The price comes from the vAuto "Price" column. NET = Price + $598 (fees),
// LIST = NET + $2,000, BUMP = NET + $4,000 (used cars only; new cars unmarked).
const PRICE_MARKUP = 2000; // LIST: NET + $2,000
const BUMP_MARKUP = 4000;  // BUMP: LIST + another $2,000
const NET_FEE = 598;       // NET: vAuto Price + $598 fees
function markUpPrice(price, isNew, noFee = false) {
  if (price === null) return null;
  // no fee/markup on new vehicles; AutoTrader-fallback prices already include fees
  return isNew ? price : price + (noFee ? 0 : NET_FEE) + PRICE_MARKUP;
}

// This is a Loan-to-Value (LTV) proxy, expressed the way banks actually
// present it: (actual original selling price + 7% sales tax) ÷ JD Power
// (trade-in) value. Uses rawPrice (the true price from the file) rather
// than the marked-up display price, since the bank is financing the real
// sale price, not our markup. 100% means the deal is financing exactly what
// the car is worth; above that, the customer's financing more than the
// car's value (negative equity built in). Colored in three tiers at
// display time: green below 120%, yellow 120–130%, orange/red at 131%+.
function subprimeRatio(r) {
  if (r.book === null || r.book === undefined || r.book === 0) return null;
  if (r.rawPrice === null || r.rawPrice === undefined) return null;
  return r.rawPrice / r.book;
}

// New stock numbers are usually exactly 5 numeric digits (e.g. "60528").
// Used stock numbers usually start with P, and/or end in a letter (e.g. "A").
// This is only a fallback guess — used when the import doesn't include an
// actual New/Used column. Verified against a real export: it gets ~93% of
// vehicles right, but is wrong for some dealer-specific prefixes (e.g. this
// dealer's "T"-prefix stock numbers turned out to be New, not Used) — so
// the real column (when present) always wins over this guess.
function isNewStockNumber(stock) {
  return /^\d{5}$/.test((stock || "").toString().trim());
}
// Reads an actual New/Used column from the row if the export includes one
// (confirmed present in the "Pricing View" format as of Aug 2026) —
// returns "new", "used", or null if there's no such column to read.
function realCondition(row) {
  const v = (getField(row, "new/used") || "").toString().trim().toUpperCase();
  if (v === "N" || v === "NEW") return "new";
  if (v === "U" || v === "USED") return "used";
  return null;
}
function isNewVehicle(r) {
  return r.condition === "new";
}

// Parses a search string into AND-of-OR groups: words joined by "or" belong
// to the same group (any one of them can match); a plain space between
// words (no "or") starts a new, separately-required group. So
// "blue or red corvette" -> [["blue","red"], ["corvette"]] — meaning
// (blue OR red) AND corvette. "white or gray toyota or honda" ->
// [["white","gray"], ["toyota","honda"]] — (white OR gray) AND (toyota OR honda).
// Generic words that don't describe anything specific about a vehicle —
// stripped out entirely rather than searched for literally, so "car under
// 20k" behaves like "under 20k" instead of matching nothing (there's no
// field in the data that would ever contain the literal word "car").
const SEARCH_FILLER_WORDS = new Set(["car", "cars", "vehicle", "vehicles", "auto", "autos"]);

function parseSearchGroups(query) {
  const tokens = query.toLowerCase().trim().split(/\s+/).filter((t) => t && !SEARCH_FILLER_WORDS.has(t));
  const groups = [];
  let current = [];
  let prevWasOr = false;
  for (const token of tokens) {
    if (token === "or") {
      prevWasOr = true;
      continue;
    }
    if (current.length === 0 || prevWasOr) {
      current.push(token);
    } else {
      groups.push(current);
      current = [token];
    }
    prevWasOr = false;
  }
  if (current.length > 0) groups.push(current);
  return groups;
}

// ---- Voice query normalization ----
// Turns a spoken query ("Toyota or Honda under 25 low miles 26") into a
// filters patch: price/year/mileage/condition/certified go straight into
// their own filter fields; color and body-type slang get swapped to the
// words your data actually uses; whatever's left over (make, model, other
// words) falls through to the existing free-text search box untouched.

const VOICE_COLOR_ALIASES = {
  "charcoal": "black", "midnight": "black", "jet black": "black",
  "pearl": "white", "snow": "white", "ivory": "white",
  "grey": "gray",
};

const VOICE_BODY_ALIASES = {
  "pickup": "truck", "cross over": "suv", "crossover": "suv",
  "four door": "4d", "two door": "2d", "drop top": "convertible",
  "minivan": "van",
};

// Voice-friendly drivetrain names. The spreadsheet normally stores the short
// drivetrain code (AWD, 4WD, FWD, RWD), while speech recognition usually
// returns the words a salesperson actually says. Normalize those phrases so
// either form finds the same vehicles.
const VOICE_DRIVETRAIN_ALIASES = {
  "all wheel drive": "awd", "all-wheel drive": "awd", "all wheel": "awd",
  "four wheel drive": "4wd", "four-wheel drive": "4wd", "four wheel": "4wd",
  "4 wheel drive": "4wd", "4-wheel drive": "4wd", "4x4": "4wd",
  "front wheel drive": "fwd", "front-wheel drive": "fwd", "front wheel": "fwd",
  "rear wheel drive": "rwd", "rear-wheel drive": "rwd", "rear wheel": "rwd",
};

// Spoken engine descriptions are normalized to private search tokens rather
// than one particular spreadsheet spelling. getEngineSearchTerms() adds the
// same tokens from the imported Engine text, so "V six", "six cylinder",
// "V8", "eight cylinder", "four cylinder", etc. all meet in the middle.
const VOICE_ENGINE_ALIASES = {
  "turbocharged four cylinder": "turbo engine4",
  "turbocharged 4 cylinder": "turbo engine4",
  "turbo four cylinder": "turbo engine4",
  "turbo 4 cylinder": "turbo engine4",
  "turbo four": "turbo engine4",
  "turbo 4": "turbo engine4",
  "four cylinder": "engine4", "4 cylinder": "engine4",
  "four-cylinder": "engine4", "4-cylinder": "engine4",
  "i four": "engine4", "i 4": "engine4", "i4": "engine4",

  "twin turbo v six": "twin turbo engine6", "twin turbo v 6": "twin turbo engine6",
  "turbo v six": "turbo engine6", "turbo v 6": "turbo engine6",
  "v six": "engine6", "v 6": "engine6", "v6": "engine6",
  "six cylinder": "engine6", "6 cylinder": "engine6",
  "six-cylinder": "engine6", "6-cylinder": "engine6",
  "i six": "engine6", "i 6": "engine6", "i6": "engine6",

  "twin turbo v eight": "twin turbo engine8", "twin turbo v 8": "twin turbo engine8",
  "turbo v eight": "turbo engine8", "turbo v 8": "turbo engine8",
  "v eight": "engine8", "v 8": "engine8", "v8": "engine8",
  "eight cylinder": "engine8", "8 cylinder": "engine8",
  "eight-cylinder": "engine8", "8-cylinder": "engine8",
};

function getEngineSearchTerms(engineDrivetrainText) {
  const t = (engineDrivetrainText || "").toLowerCase();
  const terms = [];
  if (/\b(?:i[- ]?4|4[- ]?(?:cyl|cylinder)s?)\b/.test(t)) terms.push("engine4");
  if (/\b(?:v[- ]?6|i[- ]?6|6[- ]?(?:cyl|cylinder)s?)\b/.test(t)) terms.push("engine6");
  if (/\b(?:v[- ]?8|8[- ]?(?:cyl|cylinder)s?)\b/.test(t)) terms.push("engine8");
  if (/\b(?:turbo|turbocharged)\b/.test(t)) terms.push("turbo");
  if (/\b(?:twin[- ]?turbo|biturbo|bi[- ]?turbo)\b/.test(t)) terms.push("twin");
  return terms.join(" ");
}

// Speech-to-text (especially on iOS) sometimes spells out model names that
// mix letters and numbers instead of hearing them as one word — "4Runner"
// becomes "for e runner", "RAV4" becomes "rav for", "C-HR" becomes "c h r".
// This fixes that in two passes: first collapse any run of single letters
// separated by spaces back into one word, then map the common mishearings
// (collapsed or not) to the spelling your inventory actually uses.
const MODEL_PHONETIC_ALIASES = {
  "four runner": "4runner", "fore runner": "4runner", "for runner": "4runner",
  "4 runner": "4runner", "forerunner": "4runner", "fourrunner": "4runner", "forrunner": "4runner",
  "rav four": "rav4", "rav for": "rav4", "rav 4": "rav4", "ravfour": "rav4",
  "c h r": "c-hr", "see h r": "c-hr", "cehr": "c-hr", "chr": "c-hr",
  "c r v": "cr-v", "see r v": "cr-v", "crv": "cr-v",
  "h r v": "hr-v", "see h v": "hr-v", "hrv": "hr-v",
};

function fixPhoneticModelNames(t) {
  // Pass 1: collapse spelled-out letter runs ("f o r e r u n n e r" -> "forerunner")
  t = t.replace(/\b(?:[a-z]\s){2,}[a-z]\b/g, (match) => match.replace(/\s+/g, ""));
  // Pass 2: map known mishearings to the correct model spelling
  for (const [phonetic, canon] of Object.entries(MODEL_PHONETIC_ALIASES)) {
    t = t.replace(new RegExp("\\b" + phonetic + "\\b", "g"), canon);
  }
  return t;
}

// Filler words people say naturally that would otherwise pollute the
// free-text search ("show me a Toyota" -> just "toyota").
const VOICE_STOPWORDS = ["please", "show me", "find me", "looking for", "i want", "i need", "do you have", "do we have"];

function wordsToNumber(str) {
  const cleaned = str.toLowerCase().replace(/[$,]/g, "").trim();
  if (/^\d+(\.\d+)?k$/.test(cleaned)) return Math.round(parseFloat(cleaned) * 1000);
  if (/^\d+$/.test(cleaned)) {
    const n = parseInt(cleaned, 10);
    // "under 20" (dollars) means $20,000, not $20 — but a mileage caller
    // strips "miles"/"k" before this runs, so this heuristic only applies
    // to bare price numbers.
    return n > 0 && n < 1000 ? n * 1000 : n;
  }
  return null;
}

// Parses a spoken transcript into a { ...filters patch } object. Merge the
// result into your existing filters state; fields not mentioned are simply
// left out of the patch, so anything already set stays as-is.
// Translates common Spanish car-search vocabulary into the English words
// the rest of the parser already understands (price/mileage/color/condition
// logic), so Spanish voice search reuses the same pipeline instead of
// needing its own separate set of rules. Make/model names are left as-is
// since they're generally said the same way in both languages.
const SPANISH_TO_ENGLISH = {
  // price
  "precio": "price", "maximo": "max", "máximo": "max", "minimo": "min", "mínimo": "min",
  "menos de": "under", "bajo": "under", "por debajo de": "under",
  "mas de": "over", "más de": "over", "arriba de": "over", "sobre": "over",
  // mileage
  "millas": "miles", "millaje": "mileage", "kilometraje": "mileage",
  "pocas millas": "low miles",
  // condition
  "nuevo": "new", "nueva": "new", "usado": "used", "usada": "used", "certificado": "certified", "certificada": "certified",
  // colors
  "negro": "black", "negra": "black", "blanco": "white", "blanca": "white",
  "plata": "silver", "plateado": "silver", "gris": "gray",
  "rojo": "red", "roja": "red", "azul": "blue", "verde": "green",
  // body types
  "camioneta": "truck", "camión": "truck", "camion": "truck",
  "todoterreno": "suv", "sedán": "sedan", "sedan": "sedan",
  "cupé": "coupe", "cupe": "coupe", "furgoneta": "van", "convertible": "convertible",
  // year
  "año": "year", "ano": "year",
};

function translateSpanishTerms(t) {
  let out = t;
  // "25 mil" -> "25k", attached directly (no space) so it's consumed
  // cleanly by the price/mileage regexes the same way "30 thousand" is.
  out = out.replace(/(\d[\d,]*)\s*(?:mil|mill)\b/gi, "$1k");
  // Multi-word phrases first, so e.g. "menos de" becomes "under" as a whole
  // before any single-word pass could partially match inside it.
  const phrases = Object.keys(SPANISH_TO_ENGLISH).filter((k) => k.includes(" ")).sort((a, b) => b.length - a.length);
  for (const phrase of phrases) {
    out = out.replace(new RegExp(`\\b${phrase}\\b`, "gi"), SPANISH_TO_ENGLISH[phrase]);
  }
  for (const [es, en] of Object.entries(SPANISH_TO_ENGLISH)) {
    if (es.includes(" ")) continue;
    out = out.replace(new RegExp(`\\b${es}\\b`, "gi"), en);
  }
  return out;
}

function parseVoiceTranscript(transcript, voiceLang) {
  let t = " " + transcript.toLowerCase().trim() + " ";
  if (voiceLang && voiceLang.startsWith("es")) t = translateSpanishTerms(t);
  t = fixPhoneticModelNames(t);
  // Prices are spoken as "thousand" or "k" only. "Grand" is NOT treated as
  // a price word, because it's part of model names ("24 Grand Highlander"
  // means a 2024 Grand Highlander, not a $24k Highlander).
  // Spoken-number rule: "k" is always PRICE ("under 40k"); "thousand" is
  // always MILEAGE ("under 80 thousand miles" -> "under 80000 miles").
  t = t.replace(/(\d[\d,]*)\s*thousand\b(?:\s*miles?\b)?/gi, (_, n) => ` ${parseInt(n.replace(/,/g, ""), 10) * 1000} miles `);
  // Common phrasings for "under"/"over" — normalized to the one word the
  // price/mileage regexes already look for, so e.g. "less than 30000" gets
  // its threshold recognized (and the words "less than" consumed) instead
  // of surviving into the leftover free-text search as literal, unmatchable
  // words like "less"/"than" that would zero out every result.
  t = t.replace(/\b(?:less than|no more than|below|up to|maximum of|max of)\b/gi, "under");
  t = t.replace(/\b(?:more than|greater than|above|at least|minimum of|min of)\b/gi, "over");
  const patch = {};
  let m;

  // Speech-to-text sometimes clips the "d" off a leading "used".
  t = t.replace(/^\s*use\s+(?=[a-z0-9])/, " used ");

  // Year direction words. Done first so those digits are never mistaken for
  // a price or an exact year: "before 2024" -> 2023 and older, "after 2021"
  // -> 2022 and newer, "2020 to 2023" / "2020 or newer" / "since 2020".
  {
    const toYear = (n) => { let y = parseInt(n, 10); if (y < 100) y = y < 50 ? 2000 + y : 1900 + y; return y; };
    const okYear = (y) => y >= 1990 && y <= 2035;
    const Y = "(20\\d{2}|19\\d{2}|\\d{2})(?![\\d,]|\\s*(?:k\\b|miles?|mi\\b|thousand|grand))";
    let ym;
    if ((ym = t.match(new RegExp("\\b(?:between|from)?\\s*(20\\d{2}|19\\d{2})\\s*(?:to|through|thru|-|and)\\s*(20\\d{2}|19\\d{2})\\b")))) {
      const a = toYear(ym[1]), b = toYear(ym[2]);
      if (okYear(a) && okYear(b)) { patch.yearMin = String(Math.min(a, b)); patch.yearMax = String(Math.max(a, b)); t = t.replace(ym[0], " "); }
    } else if ((ym = t.match(new RegExp("\\b(?:before|prior to|older than|earlier than)\\s+" + Y)))) {
      const y = toYear(ym[1]);
      if (okYear(y)) { patch.yearMax = String(y - 1); t = t.replace(ym[0], " "); }
    } else if ((ym = t.match(new RegExp("\\b(?:after|newer than|later than)\\s+" + Y)))) {
      const y = toYear(ym[1]);
      if (okYear(y)) { patch.yearMin = String(y + 1); t = t.replace(ym[0], " "); }
    } else if ((ym = t.match(new RegExp("\\b(?:since|starting in|starting with)\\s+" + Y)))) {
      const y = toYear(ym[1]);
      if (okYear(y)) { patch.yearMin = String(y); t = t.replace(ym[0], " "); }
    } else if ((ym = t.match(new RegExp("\\b" + Y + "\\s*(?:or|and)\\s*(?:newer|later|up|plus|above)\\b")))) {
      const y = toYear(ym[1]);
      if (okYear(y)) { patch.yearMin = String(y); t = t.replace(ym[0], " "); }
    } else if ((ym = t.match(new RegExp("\\b" + Y + "\\s*(?:or|and)\\s*(?:older|earlier|below|under)\\b")))) {
      const y = toYear(ym[1]);
      if (okYear(y)) { patch.yearMax = String(y); t = t.replace(ym[0], " "); }
    }
  }

  // Mileage threshold first ("under 80,000 miles"), so its digits can never
  // be backtracked into a price like "80,00" by the price patterns below.
  if ((m = t.match(/under\s+(\d[\d,]*k?)\s*(?:miles?|mi)\b/))) {
    patch.odoMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/\b(\d[\d,]*k?)\s*(?:miles?|mi)\b/))) {
    // "80 thousand miles" with no "under" is still read as a mileage ceiling.
    patch.odoMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  }

  // Price range / thresholds, so those digits can't also get picked
  // up by the year check below.
  if ((m = t.match(/(?:price\s*max|max\s*price)\s*(\d[\d,]*k?)/))) {
    patch.priceMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/(?:price\s*min|min\s*price)\s*(\d[\d,]*k?)/))) {
    patch.priceMin = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/(\d[\d,]*k?)\s*(?:to|-)\s*(\d[\d,]*k?)/))) {
    patch.priceMin = String(wordsToNumber(m[1]) ?? "");
    patch.priceMax = String(wordsToNumber(m[2]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/under\s+(\d[\d,]*k?)(?![\d,]|\s*(?:miles?|mi\b))/))) {
    patch.priceMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/over\s+(\d[\d,]*k?)(?![\d,]|\s*(?:miles?|mi\b))/))) {
    patch.priceMin = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/\b(\d[\d,]*k)\b(?!\s*(?:miles?|mi\b))/))) {
    // A bare "35k"-style number with no "under"/"over" context defaults to
    // a price ceiling — this is the common shopping instinct ("gimme a 35k
    // Tacoma"). Mileage never falls into this bucket: it always requires
    // the word "miles"/"mi" to be spoken, so there's no ambiguity here.
    patch.priceMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/\b(\d{5,6})\b(?!\s*(?:miles?|mi\b))/))) {
    // A bare exact 5–6 digit number is much more likely to be a stock number
    // than an exact mileage/price in normal dealership use. Leave it in the
    // free-text search so it matches the Stock field exactly/prefix-wise.
    // Price and mileage numbers are still handled above when spoken with
    // explicit context such as "under 30k" or "under 30000 miles".
  }

  // Mileage
  if (/\blow miles\b|\blow mileage\b/.test(t)) {
    patch.odoMax = "50000"; // tune this default threshold as needed
    t = t.replace(/\blow miles\b|\blow mileage\b/, " ");
  } else if ((m = t.match(/(?:max\s*miles|miles\s*max|max\s*mileage|mileage\s*max)\s*(\d[\d,]*k?)/))) {
    patch.odoMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  } else if ((m = t.match(/under\s+(\d[\d,]*)\s*(?:miles?|mi)\b/))) {
    patch.odoMax = String(wordsToNumber(m[1]) ?? "");
    t = t.replace(m[0], " ");
  }

  // Year — two-digit shorthand ("26") or full ("2026"). Runs after price
  // and mileage are stripped out above so it can't grab those digits.
  if (patch.yearMin === undefined && patch.yearMax === undefined && (m = t.match(/\b(20\d{2}|\d{2})\b/))) {
    let y = parseInt(m[1], 10);
    if (y < 100) y = y < 50 ? 2000 + y : 1900 + y; // adjust cutoff as your inventory ages
    if (y >= 1990 && y <= 2035) {
      patch.yearMin = String(y);
      patch.yearMax = String(y);
      t = t.replace(m[0], " ");
    }
  }

  // Certified / condition
  if (/\bcertified\b/.test(t)) patch.certifiedOnly = true;
  // "used", "pre-owned", "preowned", "pre owned" and "previously owned" all mean the same thing.
  const USED_WORDS = /\bused\b|\bpre[\s-]?owned\b|\bpreviously\s+owned\b/g;
  if (USED_WORDS.test(t)) {
    patch.condition = "used";
    t = t.replace(USED_WORDS, " ");
  }
  if (/\bnew\b/.test(t) && !/\bnews\b/.test(t)) patch.condition = "new";

  // Color / body-type slang -> canonical words your data already contains,
  // so they flow into the existing free-text AND/OR search correctly.
  for (const [slang, canon] of Object.entries(VOICE_COLOR_ALIASES)) {
    t = t.replace(new RegExp("\\b" + slang + "\\b", "g"), canon);
  }
  // Normalize spoken engine descriptions the same way. Longest phrases go
  // first so "twin turbo V six" stays specific instead of being reduced to V6.
  for (const [spoken, canon] of Object.entries(VOICE_ENGINE_ALIASES).sort((a, b) => b[0].length - a[0].length)) {
    const escaped = spoken.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    t = t.replace(new RegExp("\\b" + escaped + "\\b", "g"), canon);
  }

  // Drivetrain phrases are normalized before generic leftover text is sent
  // to free-text search. Long phrases are checked first so "four wheel drive"
  // becomes one searchable 4WD token rather than three unrelated words.
  for (const [spoken, canon] of Object.entries(VOICE_DRIVETRAIN_ALIASES).sort((a, b) => b[0].length - a[0].length)) {
    const escaped = spoken.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    t = t.replace(new RegExp("\\b" + escaped + "\\b", "g"), canon);
  }
  for (const [slang, canon] of Object.entries(VOICE_BODY_ALIASES)) {
    t = t.replace(new RegExp("\\b" + slang + "\\b", "g"), canon);
  }
  for (const phrase of VOICE_STOPWORDS) {
    t = t.replace(new RegExp("\\b" + phrase + "\\b", "g"), " ");
  }

  patch.search = t.replace(/\s+/g, " ").trim();
  return patch;
}

function parseNum(v) {
  if (v === null || v === undefined || v === "") return null;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ""));
  return isNaN(n) ? null : n;
}

function readFileAsText(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(new Error("Couldn't read this file from your device."));
    r.readAsText(file);
  });
}

function readFileAsArrayBuffer(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(new Error("Couldn't read this file from your device."));
    r.readAsArrayBuffer(file);
  });
}

// Small CSV parser that handles quoted fields (so commas/quotes inside a
// field, like a model description, don't break the columns).
function parseCSV(text) {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;
  const pushField = () => { row.push(field); field = ""; };
  const pushRow = () => { pushField(); rows.push(row); row = []; };
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') { field += '"'; i++; }
        else inQuotes = false;
      } else field += c;
    } else {
      if (c === '"') inQuotes = true;
      else if (c === ",") pushField();
      else if (c === "\n") { if (field !== "" || row.length > 0) pushRow(); }
      else if (c === "\r") { /* skip */ }
      else field += c;
    }
  }
  if (field !== "" || row.length > 0) pushRow();
  if (rows.length === 0) return [];
  const header = rows[0].map((h) => h.trim().toLowerCase());
  const idx = (name) => header.indexOf(name);
  const cols = {
    stock: idx("stock/order") >= 0 ? idx("stock/order") : idx("stock"),
    year: idx("year"),
    make: idx("make"),
    model: idx("model"),
    desc: idx("model desc") >= 0 ? idx("model desc") : idx("desc"),
    status: idx("status"),
    color: idx("exterior color") >= 0 ? idx("exterior color") : idx("color"),
    odometer: idx("odometer"),
    vin: idx("vin"),
    days: idx("days"),
    price: idx("list price") >= 0 ? idx("list price") : idx("price"),
    certified: idx("certified"),
  };
  return rows.slice(1)
    .filter((r) => r.some((v) => v && v.trim() !== ""))
    .map((r) => ({
      s: cols.stock >= 0 ? r[cols.stock] : "",
      y: cols.year >= 0 ? parseNum(r[cols.year]) : null,
      mk: cols.make >= 0 ? r[cols.make] : "",
      md: cols.model >= 0 ? r[cols.model] : "",
      de: cols.desc >= 0 ? r[cols.desc] : "",
      st: cols.status >= 0 ? r[cols.status] : "",
      c: cols.color >= 0 ? r[cols.color] : "",
      o: cols.odometer >= 0 ? r[cols.odometer] : "",
      v: cols.vin >= 0 ? r[cols.vin] : "",
      d: cols.days >= 0 ? r[cols.days] : "",
      p: cols.price >= 0 ? r[cols.price] : "",
      ce: cols.certified >= 0 ? /^y/i.test((r[cols.certified] || "").trim()) : false,
    }));
}

// Classifies a vehicle's body type from its Model name. Rule-based rather
// than guessed per-row, so it's consistent — checked in order, first match wins.
const TYPE_RULES = [
  [/CIVIC HATCHBACK|PRIUS/i, "Hatchback"],
  [/CIVIC SEDAN|S-CLASS|SENTRA|ACCORD|^CAMRY|ELANTRA|LS 500|MALIBU|^COROLLA(?! CROS)/i, "Sedan"],
  [/CORVETTE|CONV/i, "Convertible"],
  [/2 SERIES/i, "Coupe"],
  [/GRAND CARAVAN|ODYSSEY/i, "Minivan"],
  [/SIERRA|SILVERADO|^TACOMA|^TITAN$|^TUNDRA|^COLORADO|F-150|GLADIATOR|MAVERICK/i, "Truck"],
  [/^RAV4|^ROGUE|^SANTA FE|SPORTAGE|TERRAIN|^TUCSON|WRANGLER|^XC|^4RUNNER|ATLAS|BLAZER|COROLLA CROS|CR-V|CROSSTREK|^CX-|EXPLORER|GRAND CHEROKEE|GRAND PTM|^GX |KONA|^MDX|OUTBACK|PALISADE|PILOT|^HIGHLANDER/i, "SUV"],
];

function classifyType(model) {
  const m = (model || "").toUpperCase();
  for (const [re, type] of TYPE_RULES) {
    if (re.test(m)) return type;
  }
  return "Other";
}

// Shortens make names that would otherwise force the (intentionally narrow,
// no-wrap) Make column to stretch wide — add more entries here as needed.
const MAKE_SHORTENINGS = {
  "mercedes-benz": "Mercedes",
  "volkswagen": "V.W.",
};
function shortenMake(make) {
  const m = (make || "").toString().trim();
  return MAKE_SHORTENINGS[m.toLowerCase()] || m;
}

// Shortens long trim/package words inside Model text (whole-word, case
// insensitive) so trims like "Atlas Cross Sport SE Technology" wrap to
// fewer lines in the (intentionally narrow) Model column. Add more pairs
// as you run into other long words.
// Maps Toyota's marketing paint names to the plain color word a salesperson
// would actually search for — many of these (Ice Cap, Underground, Ruby
// Flare Pearl, Blueprint...) don't contain their basic color as a substring
// at all, so without this, searching "white" or "blue" would silently miss
// them. Checked as a substring match against the vehicle's color field, so
// abbreviated forms some exports use (e.g. "Wind Chill Prl") still match.
const COLOR_BASIC_MAP = [
  // WHITE — include full paint names plus safe shortened/truncated forms
  // seen in dealer exports.  Example: Pricing View may show simply "Ice"
  // instead of "Ice Cap", so a basic search for "white" must still find it.
  ["ice cap", "white"], ["ice", "white"], ["super white", "white"],
  ["wind chill", "white"], ["blizzard pearl", "white"], ["blizzard", "white"],
  ["platinum white", "white"], ["crystal white", "white"],
  ["summit white", "white"], ["oxford white", "white"], ["bright white", "white"],
  ["snow white", "white"], ["pearl white", "white"], ["white diamond", "white"],
  ["white frost", "white"],

  // SILVER
  ["celestial silver", "silver"], ["classic silver", "silver"], ["sonic silver", "silver"],
  ["silver sky", "silver"], ["lunar silver", "silver"], ["radiant silver", "silver"],
  ["brilliant silver", "silver"], ["iconic silver", "silver"],

  // MULTI-TONE / HARD-TO-CATEGORIZE FACTORY NAMES
  ["meteor shower", "silver gray gold bronze brown"],
  // Milton Martin's Pricing View export truncates the actual paint name
  // down to just "Meteor" (verified against a real export — the field
  // literally contains only that word, with the vehicle's interior color
  // displayed right underneath it in the table, which is easy to mistake
  // for part of the same color name). Matches the same basic colors as
  // the full "Meteor Shower" name above.
  ["meteor", "silver gray gold bronze brown"],

  // GRAY / GREY
  ["underground", "gray"], ["storm cloud", "gray"], ["magnetic gray", "gray"],
  ["magnetic grey", "gray"], ["heavy metal", "gray"], ["cement", "gray"],
  ["predawn gray", "gray"], ["predawn grey", "gray"], ["gun metallic", "gray"],
  ["modern steel", "gray"], ["sonic gray", "gray"], ["sonic grey", "gray"],
  ["machine gray", "gray"], ["machine grey", "gray"], ["polymetal gray", "gray"],
  ["polymetal grey", "gray"], ["urban rock", "gray white"], ["celestite", "gray blue"],
  ["dark cosmos", "gray black"],

  // BLACK
  ["midnight black", "black"], ["jet black", "black"], ["crystal black", "black"],
  ["obsidian", "black"], ["black sand", "black"], ["black raven", "black"],
  ["onyx black", "black"], ["mosaic black", "black"], ["phantom black", "black"],
  ["diamond black", "black"], ["ebony", "black"],

  // RED
  ["supersonic red", "red"], ["ruby flare", "red"], ["finish line red", "red"],
  ["barcelona red", "red"], ["radiant red", "red"], ["soul red", "red"],
  ["scarlet", "red"], ["cajun red", "red"], ["rapid red", "red"],

  // BLUE
  ["ocean gem", "blue"], ["ocean", "blue"], ["blueprint", "blue"], ["bluprint", "blue"],
  ["reservoir blue", "blue"], ["reservoir", "blue"], ["blue crush", "blue"],
  ["heritage blue", "blue"], ["cavalry blue", "blue"], ["wave maker", "blue"],
  ["lunar blue", "blue"], ["still night", "blue"], ["deep ocean", "blue"],

  // GREEN
  ["everest", "green"], ["cypress", "green"], ["army green", "green"],
  ["woodland", "green"], ["forest green", "green"],

  // BROWN / TAN / BRONZE / GOLD
  ["bronze oxide", "brown green bronze"], ["bronze", "brown green bronze"],
  ["mudbath", "tan brown"], ["smoked mesquite", "brown"], ["mesquite", "brown"],
  ["quicksand", "tan brown"], ["mocha", "brown"], ["beige", "tan brown"],
  ["titanium glow", "tan gold bronze"], ["champagne", "gold tan"], ["gold mist", "gold"],

  // ORANGE
  ["inferno", "orange"], ["solar octane", "orange"], ["orange fury", "orange"],
];
function getBasicColor(colorText) {
  const t = (colorText || "").toLowerCase();
  const matches = [];
  for (const [phrase, basic] of COLOR_BASIC_MAP) {
    if (t.includes(phrase)) matches.push(basic);
  }
  return matches.length ? matches.join(" ") : null;
}

// Nicknames people say or type that differ from how inventory spells the word.
const SEARCH_WORD_ALIASES = {
  chevy: "chevrolet",
  chev: "chevrolet",
};

const MODEL_WORD_SHORTENINGS = {
  "technology": "Tech",
  "premium": "Prem",
  "package": "Pkg",
  "performance": "Perf",
  "convenience": "Conv",
  "advanced": "Adv",
  "appearance": "Appr",
  // "4D" is a generic door-count prefix used across every body style in the
  // data (sedans, SUVs, trucks, vans alike) — not sedan-specific — so these
  // map to the literal prefix rather than guessing a body type.
  "four-door": "4D", "fourdoor": "4D", "4-door": "4D",
  "two-door": "2D", "twodoor": "2D", "2-door": "2D",
};
function shortenModelWords(model) {
  const s = (model || "").toString();
  const withoutEngineSize = stripEngineSizeTokens(s);
  return withoutEngineSize.replace(/[A-Za-z]+/g, (word) => MODEL_WORD_SHORTENINGS[word.toLowerCase()] || word);
}

// The "Vehicle" description text this app parses Model out of is a loosely
// maintained trim label — it sometimes carries an engine-size suffix like
// "V6" or "I4" that's leftover from an older trim name and doesn't match
// reality (e.g. a redesigned truck still labeled "V6" even though its real
// engine, per the actual Engine column, is now a turbo 4-cylinder). Rather
// than show a model name that might misstate the engine, strip these
// tokens out of Model entirely — the Engine/Drivetrain column is the
// single source of truth for what's actually under the hood.
function stripEngineSizeTokens(s) {
  return s
    .replace(/\b[VIL]-?\d\b/gi, "") // V6, V-6, I4, L6, etc.
    .replace(/\s{2,}/g, " ")
    .trim();
}

// Words that should always start a new line in the Model cell — e.g.
// "CX-30 Preferred Pkg" becomes "CX-30" / "Preferred Pkg" instead of
// wrapping wherever it happens to run out of room. Add more as needed.
const MODEL_LINE_BREAK_BEFORE = ["preferred"];
function modelLineBreakParts(model) {
  const words = (model || "").toString().split(" ");
  const breakIdx = words.findIndex((w, i) => i > 0 && MODEL_LINE_BREAK_BEFORE.includes(w.toLowerCase()));
  if (breakIdx === -1) return [model];
  return [words.slice(0, breakIdx).join(" "), words.slice(breakIdx).join(" ")];
}

function normalizeLegacyRow(r) {
  const model = shortenModelWords((r.md ?? "").toString().trim());
  const condition = isNewStockNumber(r.s) ? "new" : "used";
  return {
    stock: r.s ?? "",
    year: r.y ?? "",
    make: shortenMake(r.mk),
    model,
    type: classifyType(model),
    desc: r.de ?? "",
    status: (r.st ?? "").toString().toUpperCase().trim(),
    color: r.c ?? "",
    odometer: parseNum(r.o),
    vin: (r.v ?? "").toString().trim().toUpperCase(),
    days: parseNum(r.d),
    price: markUpPrice(parseMoney(r.p), condition === "new"),
    rawPrice: parseMoney(r.p),
    priceMarked: true,
    condition,
    certified: !!r.ce,
    recall: "",
    drivetrain: "",
  };
}

// "2024 Toyota Corolla LE" -> { year: 2024, make: "Toyota", model: "Corolla LE" }
function parseVehicleString(vehicle) {
  const s = (vehicle || "").toString().trim();
  const m = s.match(/^(\d{4})\s+(\S+)(?:\s+(.*))?$/);
  if (!m) return { year: null, make: "", model: s };
  return { year: parseInt(m[1], 10), make: m[2], model: (m[3] || "").trim() };
}

function normalizeKey(k) {
  return k.replace(/\s+/g, " ").trim().toLowerCase();
}

function getField(row, name) {
  for (const k of Object.keys(row)) {
    if (normalizeKey(k) === name) return row[k];
  }
  return undefined;
}

// Native pricing-export schema: Photos, Autowriter Description, Vehicle,
// Stock #, VIN, Class, Certified, Deleted Date, Status, Recall Status, Body,
// Color, Disp, Price / % Mkt, Last $ Change, Odometer.
//
// Ignored on purpose: Photos, Autowriter Description, Deleted Date, Status,
// Disp — Status in particular is always blank in this export (verified
// against a real pull), so it can't drive the status filter/badge the way
// the legacy CSV format could. Certified and Days are kept: Certified is
// read straight from the export, and Days is left null since this export
// doesn't include a days-on-lot column (unlike the legacy CSV, which does).
function normalizePricingRow(row) {
  const { year, make, model } = parseVehicleString(getField(row, "vehicle"));
  const shortMake = shortenMake(make);
  const shortModel = shortenModelWords(model);
  const classVal = (getField(row, "class") || "").toString();
  const certifiedVal = (getField(row, "certified") || "").toString();
  const stockVal = getField(row, "stock #") ?? "";
  const condition = realCondition(row) || (isNewStockNumber(stockVal) ? "new" : "used");
  const resolvedPrice = parseMoney(getField(row, "price / % mkt")) ?? parseMoney(getField(row, "pending price"));
  return {
    stock: stockVal,
    year,
    make: shortMake,
    model: shortModel,
    type: classVal.split(",")[0].trim() || "Other",
    desc: (getField(row, "body") || "").toString(),
    status: "", // not populated in this export — left blank rather than guessed
    color: (getField(row, "color") || "").toString(),
    odometer: parseNum(getField(row, "odometer")),
    vin: (getField(row, "vin") || "").toString().trim().toUpperCase(),
    days: null, // this export doesn't include a days-on-lot column
    price: markUpPrice(resolvedPrice, condition === "new"),
    rawPrice: resolvedPrice,
    priceMarked: true,
    condition,
    certified: /^y/i.test(certifiedVal.trim()),
    recall: (getField(row, "recall status") || "").toString().trim(),
    drivetrain: "",
  };
}

// Days on lot, from an Inventory Date that may come through as a JS Date
// (XLSX.read with cellDates:true) or as a "MM/DD/YYYY" string.
function daysSince(dateVal) {
  if (!dateVal) return null;
  const d = dateVal instanceof Date ? dateVal : new Date(dateVal);
  if (isNaN(d.getTime())) return null;
  const start = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  return Math.round((today - start) / 86400000);
}

// "Pricing View" export schema (wider report, 46 columns) — includes real
// Inventory Date and Recall Status Icon Small, which the plain pricing
// export above doesn't have. Detected by the presence of "Inventory Date".
function normalizePricingViewRow(row) {
  const { year, make, model } = parseVehicleString(getField(row, "vehicle"));
  const classVal = (getField(row, "class") || "").toString();
  const certifiedVal = (getField(row, "certified") || "").toString();
  const exteriorColor = (getField(row, "color") || "").toString().trim();
  const interiorColor = (getField(row, "interior color") || "").toString().trim();
  const engine = (getField(row, "engine") || "").toString().trim();
  const drivetrainType = (getField(row, "drivetrain type") || "").toString().trim();
  const stockVal = getField(row, "stock #") ?? "";
  const condition = realCondition(row) || (isNewStockNumber(stockVal) ? "new" : "used");
  // Some vehicles show "Pending" (or are blank) in the main Price column
  // while a real number is already sitting in Pending Price — use that
  // instead of leaving price blank.
  const resolvedPrice = parseMoney(getField(row, "price")) ?? parseMoney(getField(row, "pending price"));
  return {
    stock: stockVal,
    year,
    make: shortenMake(make),
    model: shortenModelWords(model),
    type: classVal.split(",")[0].trim() || "Other",
    desc: (getField(row, "body") || "").toString(),
    status: "",
    color: interiorColor ? `${exteriorColor} / ${interiorColor}` : exteriorColor,
    odometer: parseNum(getField(row, "odometer")),
    vin: (getField(row, "vin") || "").toString().trim().toUpperCase(),
    days: daysSince(getField(row, "inventory date")),
    price: markUpPrice(resolvedPrice, condition === "new"),
    rawPrice: resolvedPrice,
    priceMarked: true,
    condition,
    certified: /^y/i.test(certifiedVal.trim()),
    recall: (getField(row, "recall status icon small") || "").toString().trim(),
    drivetrain: engine && drivetrainType ? `${engine}/${drivetrainType}` : (engine || drivetrainType),
    jdPower: parseMoney(getField(row, "j.d. power trade in")),
  };
}

// "Inventory View" export (the vAuto Inventory page's Excel button). It has
// Vehicle, Body, Stock #, VIN, Odometer, Color, Age, Price, Book, Certified and
// the Carfax recall flag, but no Class / Engine / Drivetrain / Inventory Date /
// New-Used columns, so: Type comes from the Body text (then the model name),
// Days comes straight from Age, and New/Used comes from the stock number.
// Detected by having both a "Book" and an "Age" column.
// Shortens a long engine description to e.g. "V6 4.0", "I4 2.5", "I4 1.5T",
// "I4 2.5 Hyb" so the Engine/Drivetrain column stays narrow. The full text is
// kept separately (engineText) so voice/typed search still finds "turbo",
// "four cylinder", etc.
function compactEngine(raw) {
  const t = (raw || "").toString().replace(/[\u00AE\u2122]/g, "").replace(/\s+/g, " ").trim();
  if (!t) return "";
  if (/electric/i.test(t) && !/\d\.\d/.test(t)) return "Electric";
  const disp = t.match(/(\d{1,2}\.\d)\s*([LT])?(?![A-Za-z])/i);
  let config = "";
  const lm = t.match(/\b([VIH])[- ]?(\d{1,2})\b/i);
  if (lm) config = lm[1].toUpperCase() + lm[2];
  else {
    const cm = t.match(/\b(\d{1,2})[- ]?cyl(?:inder)?s?\b/i);
    if (cm) config = (+cm[1] >= 3 && +cm[1] <= 5 ? "I" + cm[1] : cm[1] + "Cyl");
  }
  const turbo = /turbo|ecoboost/i.test(t) || (disp && /t/i.test(disp[2] || ""));
  const parts = [];
  if (config) parts.push(config);
  if (disp) parts.push(disp[1] + (turbo ? "T" : ""));
  else if (turbo) parts.push("Turbo");
  if (/hybrid/i.test(t)) parts.push("Hyb");
  return parts.join(" ") || t;
}

function typeFromBody(body, model) {
  const b = (body || "").toString();
  if (/pickup|crew\s?cab|double cab|crewmax|supercrew|extended cab|regular cab|access cab/i.test(b)) return "Truck";
  if (/sport utility/i.test(b)) return "SUV";
  if (/passenger van|minivan/i.test(b)) return "Minivan";
  if (/hatchback/i.test(b)) return "Hatchback";
  if (/sedan/i.test(b)) return "Sedan";
  if (/convertible/i.test(b)) return "Convertible";
  if (/coupe/i.test(b)) return "Coupe";
  return classifyType(model);
}
function normalizeInventoryViewRow(row) {
  const { year, make, model } = parseVehicleString(getField(row, "vehicle"));
  const certifiedVal = (getField(row, "certified") || "").toString();
  const stockVal = getField(row, "stock #") ?? "";
  const condition = realCondition(row) || (isNewStockNumber(stockVal) ? "new" : "used");
  // Price = the vAuto "Price" column (NET adds $598 for used cars at display time).
  // If a car has no Price, fall back to the AutoTrader.com List Price, which
  // already includes fees, so no $598 is added to it (noFee).
  const vPrice = parseMoney(getField(row, "price"));
  const atPrice = parseMoney(getField(row, "autotrader.com list price"));
  const noFee = !(vPrice !== null && vPrice > 0) && atPrice !== null;
  const resolvedPrice = noFee ? atPrice : vPrice;
  const recallVal = (getField(row, "carfax has manufacturer recall") || "").toString().trim();
  // Optional columns: used automatically when they are added to the vAuto report.
  const exteriorColor = (getField(row, "color") || "").toString().trim();
  let interiorColor = (getField(row, "interior color") || "").toString().trim();
  if (/^\d+$/.test(interiorColor)) interiorColor = ""; // vAuto sometimes puts a bare code number here
  const engineText = (getField(row, "engine") || "").toString().trim();
  const engine = compactEngine(engineText);
  const drivetrainType = (getField(row, "drivetrain type") || getField(row, "drivetrain") || "").toString().trim();
  const ageVal = parseNum(getField(row, "age"));
  return {
    stock: stockVal,
    year,
    make: shortenMake(make),
    model: shortenModelWords(model),
    type: typeFromBody(getField(row, "body"), model),
    desc: (getField(row, "body") || "").toString(),
    status: "",
    color: interiorColor ? `${exteriorColor} / ${interiorColor}` : exteriorColor,
    odometer: parseNum(getField(row, "odometer")),
    vin: (getField(row, "vin") || "").toString().trim().toUpperCase(),
    // Days on the lot: the Age column if the report has it, else Inventory Date,
    // else (for now) the Valuation date column counted up to today.
    days: ageVal !== null ? ageVal : (daysSince(getField(row, "inventory date")) ?? daysSince(getField(row, "valuation"))),
    price: markUpPrice(resolvedPrice, condition === "new", noFee),
    rawPrice: resolvedPrice,
    noFee,
    priceMarked: true,
    condition,
    certified: /^y/i.test(certifiedVal.trim()),
    recall: /^y/i.test(recallVal) ? "Open" : "",
    engineText,
    drivetrain: engine && drivetrainType ? `${engine}/${drivetrainType}` : (engine || drivetrainType),
    book: parseMoney(getField(row, "book")),
    // vAuto's own Markup column (can be negative). Used cars only; shown only
    // after the secret double-tap on "Lot" in the banner.
    markup: condition === "used" ? parseMoney(getField(row, "markup")) : null,
  };
}

// Real stock numbers on this lot are short (e.g. "60593", "P7362",
// "60438A"). Anything containing "*" or longer than 9 characters is treated
// as a stale factory/order allocation placeholder rather than a vehicle
// actually on the lot, and filtered out at import time.
function isStaleAllocation(r) {
  const stock = (r.stock || "").toString();
  return stock.includes("*") || stock.length > 9;
}

// Reads a file (legacy report CSV, or a native .xlsx/.xls pricing export)
// and returns a flat array of normalized vehicle records — no scanDate yet,
// that's attached by the caller.
// "T" stock numbers are service-loaner vehicles that eventually move to the
// used lot after an unspecified number of days. Per dealer instruction: if
// it has a price listed, it's ready to be shown and counts as Used
// (regardless of what the New/Used column says) — if it has no price yet,
// it's still just a loaner and shouldn't show up in the app at all.
//
// Exception: a "T" stock number ending in a letter (e.g. "T2101A") is a
// trade-in taken on a purchased T-number vehicle — already a normal used
// car ready for sale, not a loaner. These are always included, with or
// without a price, and aren't forced to "used" (they already are).
function applyLoanerRule(r) {
  const stock = (r.stock || "").toString().trim();
  if (!/^T/i.test(stock)) return r;
  if (/[A-Za-z]$/.test(stock)) return r; // trade-in off a T-number — not a loaner
  if (r.price === null || r.price === undefined) return null;
  return { ...r, condition: "used" };
}

async function extractRows(file) {
  const name = file.name.toLowerCase();
  if (name.endsWith(".csv")) {
    const text = await readFileAsText(file);
    const raw = parseCSV(text).filter((r) => r.v);
    return raw.map(normalizeLegacyRow).filter((r) => r.vin && !isStaleAllocation(r)).map(applyLoanerRule).filter(Boolean);
  }
  const buf = await readFileAsArrayBuffer(file);
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
  if (json.length && getField(json[0], "inventory date") !== undefined) {
    return json.map(normalizePricingViewRow).filter((r) => r.vin && !isStaleAllocation(r)).map(applyLoanerRule).filter(Boolean);
  }
  if (json.length && (getField(json[0], "autotrader.com list price") !== undefined ||
      (getField(json[0], "book") !== undefined && getField(json[0], "age") !== undefined))) {
    return json.map(normalizeInventoryViewRow).filter((r) => r.vin && !isStaleAllocation(r)).map(applyLoanerRule).filter(Boolean);
  }
  return json.map(normalizePricingRow).filter((r) => r.vin && !isStaleAllocation(r)).map(applyLoanerRule).filter(Boolean);
}

function csvEscape(v) {
  const s = v === null || v === undefined ? "" : String(v);
  if (/[",\n]/.test(s)) return '"' + s.replace(/"/g, '""') + '"';
  return s;
}

function recordsToCSV(records) {
  const header = ["Stock/Order", "Year", "Make", "Model", "Type", "Model Desc", "Status", "Recall Status", "Exterior Color", "Odometer", "VIN", "Days", "List Price", "Certified", "Scan Date"];
  const lines = [header.join(",")];
  for (const r of records) {
    lines.push([
      r.stock, r.year, r.make, r.model, r.type, r.desc, r.status, r.recall, r.color,
      r.odometer ?? "", r.vin, r.days ?? "", r.price ?? "", r.certified ? "Yes" : "", r.scanDate,
    ].map(csvEscape).join(","));
  }
  return lines.join("\n");
}

// Year / Make / Stock / Model stay pinned on the left while the rest of the
// table scrolls sideways. These offsets are the running total of the first
// columns' widths in <colgroup> (34, 40, 44), so change them together.
const STICKY_LEFT = { year: 0, model: 34 };
function stickyCell(left) {
  return { position: "sticky", left, zIndex: 2, background: "inherit" };
}

function MultiSelect({ label, options, selected, onChange }) {
  const [open, setOpen] = useState(false);
  const ref = useRef(null);
  function toggleValue(v) {
    if (selected.includes(v)) onChange(selected.filter((x) => x !== v));
    else onChange([...selected, v]);
  }
  return (
    <div
      ref={ref}
      tabIndex={-1}
      onBlur={(e) => {
        if (!ref.current || !ref.current.contains(e.relatedTarget)) setOpen(false);
      }}
      style={{ position: "relative" }}
    >
      <button
        type="button"
        onClick={() => setOpen((o) => !o)}
        className="lg-input"
        style={{ textAlign: "left", cursor: "pointer", display: "flex", justifyContent: "space-between", alignItems: "center", color: selected.length ? "#ECE7DC" : "#B4B8BF", position: "relative", zIndex: 50 }}
      >
        <span>{label}{selected.length > 0 ? ` (${selected.length})` : ""}</span>
        <ChevronDown size={13} style={{ opacity: 0.6, flexShrink: 0 }} />
      </button>
      {open && (
        <div style={{
          position: "absolute", top: "calc(100% + 4px)", left: 0, right: 0,
          background: "#3D4354", border: "1px solid #6B7280", borderRadius: 6,
          maxHeight: 230, overflowY: "auto", zIndex: 50, padding: 6,
        }}>
          {selected.length > 0 && (
            <button type="button" onClick={() => onChange([])}
              style={{ background: "none", border: "none", color: "#F2A93B", fontSize: 13.5, cursor: "pointer", padding: "4px 6px", display: "block" }}>
              Clear {label.toLowerCase()}
            </button>
          )}
          {options.length === 0 && <div style={{ fontSize: 14, color: "#6B6D70", padding: "4px 6px" }}>No options yet</div>}
          {options.map((opt) => (
            <label key={opt} className="lg-row" style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 14.5, padding: "5px 6px", cursor: "pointer", borderRadius: 4 }}>
              <input type="checkbox" checked={selected.includes(opt)} onChange={() => toggleValue(opt)} />
              {opt}
            </label>
          ))}
        </div>
      )}
    </div>
  );
}

// Reads the persisted UI state (search/filters/sort/scroll position) saved
// from a previous visit, so navigating away (e.g. tapping a stock number
// link) and back doesn't lose your place if the browser does a full reload
// instead of restoring from its own back-forward cache.
function loadUIState() {
  try {
    return JSON.parse(localStorage.getItem("lot-ledger-ui-state") || "{}");
  } catch {
    return {};
  }
}

export default function LotLedger() {
  const [unlocked, setUnlocked] = useState(() => {
    try {
      return localStorage.getItem("lot-ledger-unlocked") === "true";
    } catch (e) {
      return false;
    }
  });
  const [passwordInput, setPasswordInput] = useState("");
  const [passwordError, setPasswordError] = useState(false);

  function handleUnlock(e) {
    e.preventDefault();
    if (passwordInput === APP_PASSWORD) {
      try {
        localStorage.setItem("lot-ledger-unlocked", "true");
      } catch (err) {
        console.error("Couldn't save to this browser's storage", err);
      }
      setUnlocked(true);
      setPasswordError(false);
    } else {
      setPasswordError(true);
    }
  }

  const [records, setRecords] = useState(() => {
    try {
      const saved = localStorage.getItem("lot-ledger-records");
      if (!saved) return [];
      const parsed = JSON.parse(saved);
      // Records saved before the make/model shortening rules existed are
      // stuck with the old (longer) text forever unless re-processed here —
      // this keeps previously-imported data in sync with the current rules.
      const healed = parsed.map((r) => {
        const condition = r.condition || (isNewStockNumber(r.stock) ? "new" : "used");
        const price = r.priceMarked ? r.price : markUpPrice(r.price, condition === "new");
        const rawPrice = r.rawPrice ?? (price === null ? null : condition === "new" ? price : price - PRICE_MARKUP - (r.noFee ? 0 : NET_FEE));
        return {
          ...r,
          make: shortenMake(r.make),
          model: shortenModelWords(r.model),
          price,
          rawPrice,
          priceMarked: true,
          condition,
        };
      });
      try {
        localStorage.setItem("lot-ledger-records", JSON.stringify(healed));
      } catch (e) {
        console.error("Couldn't save to this browser's storage", e);
      }
      return healed;
    } catch (e) {
      return [];
    }
  });

  function saveRecords(next) {
    setRecords(next);
    try {
      localStorage.setItem("lot-ledger-records", JSON.stringify(next));
    } catch (e) {
      console.error("Couldn't save to this browser's storage", e);
    }
  }

  const [queue, setQueue] = useState([]); // {name, status, error, count}
  const [dragOver, setDragOver] = useState(false);
  const [sortField, setSortField] = useState(() => loadUIState().sortField || "price");
  const [sortDir, setSortDir] = useState(() => loadUIState().sortDir || "desc");
  // Used-car display pricing:
  // LIST = sheet/Internet price + $2,000 + $598 fee.
  // BUMP = sheet/Internet price + $4,000 + $598 fee.
  // NET = actual sheet/Internet price with no markup.
  // New cars stay at their actual sheet price in every mode; LTV is hidden for new vehicles.
  const [priceMode, setPriceMode] = useState(() => {
    const savedMode = loadUIState().priceMode;
    return ["list", "bump", "net"].includes(savedMode) ? savedMode : "list";
  });
  const [showFilters, setShowFilters] = useState(() => loadUIState().showFilters ?? false);
  // Client View hides the internal-only columns (Days, LTV) so the screen
  // can be turned toward a customer.
  // Client View always starts ON when the app opens (tap the button to show Days and LTV).
  const [customerView, setCustomerView] = useState(true);
  const [confirmingClear, setConfirmingClear] = useState(false);
  const [exportHref, setExportHref] = useState(null);
  const [exportName, setExportName] = useState("");
  const fileInputRef = useRef(null);
  const scrollRef = useRef(null);
  const tableRef = useRef(null);
  const headRowRef = useRef(null);
  // Columns the current report doesn't supply (no Age, Book or Recall data)
  // are dropped automatically so they don't take up screen space.
  const hasDays = useMemo(() => records.some((r) => r.days !== null && r.days !== undefined), [records]);
  const hasLtv = useMemo(() => records.some((r) => !isNewVehicle(r) && r.book > 0), [records]);
  const hasRecall = useMemo(() => records.some((r) => r.recall), [records]);
  const showDays = !customerView && hasDays;
  const showLtv = !customerView && hasLtv;
  // Secret: double-tap the word "Lot" in the banner to show/hide the Markup column.
  const [showMarkup, setShowMarkup] = useState(false);
  const lastLotTap = useRef(0);
  function handleLotTap() {
    const now = Date.now();
    if (now - lastLotTap.current < 450) {
      lastLotTap.current = 0;
      setShowMarkup((v) => !v);
    } else {
      lastLotTap.current = now;
    }
  }
  const [stickyLefts, setStickyLefts] = useState(STICKY_LEFT);
  // Total width of the pinned columns (Year + Model): the sideways scroll snaps
  // each column so its left edge lands exactly against this edge.
  const [pinnedW, setPinnedW] = useState(134);
  // Axis lock: once a finger drag is clearly vertical, sideways drift is cancelled
  // until the scrolling stops, so a diagonal swipe can't slide the columns.
  const axisLock = useRef({ axis: null, x0: 0, y0: 0, left0: 0, down: false, timer: null, snapTimer: null });
  // After sideways scrolling stops, glide to the nearest column edge so a column
  // always rests exactly against the pinned Year/Model columns.
  function snapToColumn(el) {
    if (!el) return;
    const ths = headRowRef.current ? [...headRowRef.current.children].slice(2) : [];
    const max = Math.max(0, el.scrollWidth - el.clientWidth);
    const targets = [0, max, ...ths.map((th) => Math.min(max, Math.max(0, th.offsetLeft - pinnedW)))];
    let best = targets[0];
    for (const t of targets) if (Math.abs(t - el.scrollLeft) < Math.abs(best - el.scrollLeft)) best = t;
    if (Math.abs(best - el.scrollLeft) > 0.5) el.scrollTo({ left: best, behavior: "smooth" });
  }
  function queueSnap(el, ms) {
    const a = axisLock.current;
    clearTimeout(a.snapTimer);
    a.snapTimer = setTimeout(() => { if (!a.down && a.axis !== "y") snapToColumn(el); }, ms);
  }
  function releaseAxisLock(el) {
    const a = axisLock.current;
    a.axis = null;
    if (el) el.style.overflowX = "auto";
  }
  const headerRef = useRef(null);
  const [headerHeight, setHeaderHeight] = useState(0);
  const searchRef = useRef(null);
  const [tableMaxH, setTableMaxH] = useState(null);
  const [searchStuck, setSearchStuck] = useState(false);
  const [isLandscape, setIsLandscape] = useState(() => window.innerWidth > window.innerHeight);
  const driveTokenClient = useRef(null);
  const driveAccessToken = useRef(null);
  const driveAutoMode = useRef(false);
  const [driveScriptReady, setDriveScriptReady] = useState(false);
  const [showDrivePicker, setShowDrivePicker] = useState(false);
  const [driveFiles, setDriveFiles] = useState([]);
  const [driveLoading, setDriveLoading] = useState(false);
  const [driveError, setDriveError] = useState("");
  const [listening, setListening] = useState(false);
  const [voiceLang, setVoiceLang] = useState("en-US"); // "en-US" | "es-US"
  const recognitionRef = useRef(null);
  const searchInputRef = useRef(null);
  const userStoppedVoice = useRef(false);
  const gotVoiceResult = useRef(false);
  const hasRetriedVoice = useRef(false);
  const edgeTouch = useRef({ startY: 0, startScrollTop: 0 });
  const horizTouch = useRef({ startX: 0, startScrollLeft: 0 });
  const swipeCollapseTouch = useRef({ startY: 0 });
  const leftStripRef = useRef(null);
  const rightStripRef = useRef(null);
  const filtersRef = useRef(null);

  const [filters, setFilters] = useState(() => {
    const saved = loadUIState().filters || {};
    return {
      search: saved.search || "",
      make: saved.make || [],
      model: saved.model || [],
      type: saved.type || [],
      status: saved.status || [],
      recall: saved.recall || [],
      scanDate: saved.scanDate || [],
      yearMin: saved.yearMin || "",
      yearMax: saved.yearMax || "",
      priceMin: saved.priceMin || "",
      priceMax: saved.priceMax || "",
      odoMax: saved.odoMax || "",
      certifiedOnly: saved.certifiedOnly || false,
      condition: saved.condition || "all", // "all" | "used" | "new"
    };
  });

  async function processFile(file, scanDate) {
    const qid = file.name + "-" + Date.now();
    setQueue((q) => [...q, { id: qid, name: file.name, status: "reading" }]);
    try {
      const rawRows = await extractRows(file);
      if (rawRows.length === 0) {
        setQueue((q) =>
          q.map((it) => (it.id === qid ? { ...it, status: "error", error: "No vehicle rows found — check the file has the expected columns (VIN, Stock #/Stock-Order, etc.)" } : it))
        );
        return;
      }
      const newRows = rawRows.map((r) => ({ ...r, scanDate }));
      setRecords((prev) => {
        // The batch-level wipe already happened in handleFiles, so every file
        // selected together in one import simply merges in by VIN.
        const map = new Map(prev.map((r) => [r.vin, r]));
        for (const row of newRows) {
          map.set(row.vin, row);
        }
        const next = Array.from(map.values());
        try {
          localStorage.setItem("lot-ledger-records", JSON.stringify(next));
        } catch (e) {
          console.error("Couldn't save to this browser's storage", e);
        }
        return next;
      });
      setQueue((q) =>
        q.map((it) => (it.id === qid ? { ...it, status: "done", count: newRows.length } : it))
      );
    } catch (e) {
      setQueue((q) => q.map((it) => (it.id === qid ? { ...it, status: "error", error: e.message } : it)));
    }
  }

  function handleFiles(fileList) {
    const files = Array.from(fileList).filter((f) => /\.(csv|xlsx|xls)$/i.test(f.name));
    if (files.length === 0) return;
    const scanDate = new Date().toLocaleDateString();
    // Wipe once per import action — every CSV picked together in this batch
    // merges into one dataset; a later, separate import replaces it.
    saveRecords([]);
    files.forEach((f) => processFile(f, scanDate));
  }

  // Loads Google's Identity Services library once, on demand (first time the
  // Cloud Drive button is used) rather than on every page load.
  function loadDriveScript() {
    if (window.google?.accounts?.oauth2) {
      setDriveScriptReady(true);
      return;
    }
    const existing = document.getElementById("gis-script");
    if (existing) {
      existing.addEventListener("load", () => setDriveScriptReady(true));
      return;
    }
    const script = document.createElement("script");
    script.id = "gis-script";
    script.src = "https://accounts.google.com/gsi/client";
    script.async = true;
    script.onload = () => setDriveScriptReady(true);
    script.onerror = () => setDriveError("Couldn't load Google's sign-in library — check your connection.");
    document.head.appendChild(script);
  }

  async function fetchDriveFiles(accessToken) {
    setDriveLoading(true);
    setDriveError("");
    try {
      const q = encodeURIComponent(`'${GOOGLE_DRIVE_FOLDER_ID}' in parents and trashed = false`);
      const fields = encodeURIComponent("files(id,name,mimeType,modifiedTime)");
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${q}&fields=${fields}&orderBy=modifiedTime desc&key=${GOOGLE_API_KEY}`,
        { headers: { Authorization: `Bearer ${accessToken}` } }
      );
      if (!res.ok) throw new Error(`Drive returned ${res.status}`);
      const data = await res.json();
      const usable = (data.files || []).filter((f) =>
        /\.(csv|xlsx|xls)$/i.test(f.name) || f.mimeType === "application/vnd.google-apps.spreadsheet"
      );
      setDriveFiles(usable);
      if (usable.length === 0) {
        if (!driveAutoMode.current) setDriveError("No CSV/Excel files found in that folder.");
      } else {
        // The folder is meant to hold ONE file (the newest vAuto report), and
        // results come back newest-first — so just load it, no picker step.
        const newest = usable[0];
        const stamp = `${newest.id}:${newest.modifiedTime}`;
        let last = null;
        try { last = localStorage.getItem("lot-ledger-drive-last"); } catch (e) {}
        const alreadyLoaded = driveAutoMode.current && last === stamp && records.length > 0;
        if (!alreadyLoaded) {
          await importDriveFile(accessToken, newest);
          try { localStorage.setItem("lot-ledger-drive-last", stamp); } catch (e) {}
        }
      }
    } catch (e) {
      if (!driveAutoMode.current) setDriveError("Couldn't load the folder — " + e.message);
    } finally {
      setDriveLoading(false);
      driveAutoMode.current = false;
    }
  }

  // Quietly loads today's file when the app opens. Works silently if you've
  // signed in with Google on this device before; otherwise it does nothing and
  // the Cloud Drive button still works as the one-tap fallback.
  function getDriveHint() {
    try { return localStorage.getItem("lot-ledger-drive-email") || undefined; } catch (e) { return undefined; }
  }

  // Asks Drive which account just signed in and remembers it on this device,
  // so next time Google can skip the "Choose an account" screen.
  async function rememberDriveAccount(accessToken) {
    try {
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/about?fields=${encodeURIComponent("user(emailAddress)")}&key=${GOOGLE_API_KEY}`,
        { headers: { Authorization: `Bearer ${accessToken}` } }
      );
      if (!res.ok) return;
      const data = await res.json();
      const email = data?.user?.emailAddress;
      if (email) localStorage.setItem("lot-ledger-drive-email", email);
    } catch (e) { /* not critical */ }
  }

  function ensureDriveTokenClient() {
    if (!window.google?.accounts?.oauth2) return false;
    if (!driveTokenClient.current) {
      driveTokenClient.current = window.google.accounts.oauth2.initTokenClient({
        client_id: GOOGLE_CLIENT_ID,
        scope: GOOGLE_DRIVE_SCOPE,
        callback: (resp) => {
          if (resp.error) {
            if (!driveAutoMode.current) setDriveError("Sign-in was cancelled or failed.");
            driveAutoMode.current = false;
            return;
          }
          driveAccessToken.current = resp.access_token;
          rememberDriveAccount(resp.access_token);
          fetchDriveFiles(resp.access_token);
        },
        error_callback: () => { driveAutoMode.current = false; },
      });
    }
    return true;
  }

  function autoSyncDrive() {
    if (!ensureDriveTokenClient()) return;
    driveAutoMode.current = true;
    try { driveTokenClient.current.requestAccessToken({ prompt: "", hint: getDriveHint() }); }
    catch (e) { driveAutoMode.current = false; }
  }

  function openDrivePicker() {
    setShowDrivePicker(true);
    setDriveError("");
    if (!window.google?.accounts?.oauth2) {
      loadDriveScript();
      setDriveError("Still loading — try again in a second.");
      return;
    }
    driveAutoMode.current = false;
    ensureDriveTokenClient();
    driveTokenClient.current.requestAccessToken({ hint: getDriveHint() });
  }

  async function importDriveFile(accessToken, file) {
    setDriveLoading(true);
    setDriveError("");
    try {
      const isGoogleSheet = file.mimeType === "application/vnd.google-apps.spreadsheet";
      const url = isGoogleSheet
        ? `https://www.googleapis.com/drive/v3/files/${file.id}/export?mimeType=${encodeURIComponent("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")}&key=${GOOGLE_API_KEY}`
        : `https://www.googleapis.com/drive/v3/files/${file.id}?alt=media&key=${GOOGLE_API_KEY}`;
      const res = await fetch(url, { headers: { Authorization: `Bearer ${accessToken}` } });
      if (!res.ok) throw new Error(`Drive returned ${res.status}`);
      const blob = await res.blob();
      const name = isGoogleSheet && !/\.xlsx$/i.test(file.name) ? `${file.name}.xlsx` : file.name;
      const localFile = new File([blob], name, { type: blob.type });
      handleFiles([localFile]);
      setShowDrivePicker(false);
    } catch (e) {
      setDriveError("Couldn't import that file — " + e.message);
    } finally {
      setDriveLoading(false);
    }
  }

  function selectDriveFile(file) {
    if (driveAccessToken.current) {
      importDriveFile(driveAccessToken.current, file);
    } else {
      setDriveError("Signed-in session expired — tap Cloud Drive again.");
    }
  }

  function startVoiceSession() {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    const recognition = new SpeechRecognition();
    recognition.lang = voiceLang;
    recognition.continuous = false;
    recognition.interimResults = false;

    recognition.onresult = (e) => {
      gotVoiceResult.current = true;
      const transcript = e.results[0][0].transcript;
      const patch = parseVoiceTranscript(transcript, voiceLang);
      setFilters((f) => ({ ...f, ...patch }));
      searchInputRef.current?.blur?.();
    };
    recognition.onend = () => {
      // If the browser gave up before you'd said anything at all (a common
      // false alarm on some phones), quietly try once more — but only once,
      // so this can never turn into an endless restart/beep loop.
      if (!userStoppedVoice.current && !gotVoiceResult.current && !hasRetriedVoice.current) {
        hasRetriedVoice.current = true;
        startVoiceSession();
        return;
      }
      setListening(false);
    };
    recognition.onerror = (e) => {
      if (e.error === "no-speech") return; // onend handles the one retry
      userStoppedVoice.current = true;
      setListening(false);
      if (e.error !== "aborted") alert("Voice search error: " + e.error);
    };
    recognitionRef.current = recognition;
    recognition.start();
  }

  function toggleVoiceSearch() {
    if (listening) {
      userStoppedVoice.current = true;
      recognitionRef.current?.stop();
      return;
    }
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
      alert("Voice search isn't supported in this browser.");
      return;
    }
    // Blur whatever's currently focused (e.g. the search box itself) so
    // starting voice search can never bring up the on-screen keyboard.
    document.activeElement?.blur?.();
    // Clear every field a voice query can set — not just the search text —
    // before the mic activates, so a stale year/price/mileage/condition
    // from a previous voice search can't silently carry into the next one.
    setFilters((f) => ({
      ...f,
      search: "", yearMin: "", yearMax: "", priceMin: "", priceMax: "",
      odoMax: "", certifiedOnly: false, condition: "all",
    }));
    userStoppedVoice.current = false;
    gotVoiceResult.current = false;
    hasRetriedVoice.current = false;
    startVoiceSession();
    setListening(true);
  }

  function clearAll() {
    saveRecords([]);
    setQueue([]);
    setConfirmingClear(false);
  }

  function exportCSV() {
    const csv = recordsToCSV(records);
    const dateLabel = (scanDates[0] || new Date().toLocaleDateString()).replace(/[^0-9A-Za-z-]/g, "-");
    setExportHref("data:text/csv;charset=utf-8," + encodeURIComponent(csv));
    setExportName(`lot-ledger-${dateLabel}.csv`);
  }

  const makes = useMemo(() => Array.from(new Set(records.map((r) => r.make).filter(Boolean))).sort(), [records]);
  const models = useMemo(() => Array.from(new Set(records.map((r) => r.model).filter(Boolean))).sort(), [records]);
  const types = useMemo(() => Array.from(new Set(records.map((r) => r.type).filter(Boolean))).sort(), [records]);
  const scanDates = useMemo(() => Array.from(new Set(records.map((r) => r.scanDate).filter(Boolean))).sort().reverse(), [records]);

  // One source of truth for whichever used-car price the user is viewing.
  // NET = vAuto Price + $598.
  // LIST = NET + $2,000.
  // BUMP = NET + $4,000.
  // New vehicles receive no markup in any mode.
  function activePrice(r) {
    const storedList = parseMoney(r.price);
    const raw = parseMoney(r.rawPrice);
    const stock = (r.stock || "").toString().trim();
    const fee = r.noFee ? 0 : NET_FEE; // AutoTrader-fallback prices already include fees

    // If import preserved two genuinely different values, rawPrice is the
    // actual sheet price and r.price is the normal LIST price.
    const hasDistinctRaw = raw !== null && storedList !== null && Math.abs(raw - storedList) > 0.01;

    // Keep the same older-record protection that made the previous toggle work:
    // don't rely only on a possibly stale condition flag in localStorage.
    const looksUsedByStock = !/^\d{5}$/.test(stock) || /^T/i.test(stock);
    const usedForPricing = r.condition === "used" || looksUsedByStock || hasDistinctRaw;

    // New cars never get LIST or BUMP markup.
    if (!usedForPricing) return raw ?? storedList;

    // Resolve the actual sheet/Internet price first. Older saved used records may
    // have the LIST price duplicated into rawPrice, so recover the base by
    // subtracting the normal LIST markup.
    let basePrice = null;
    if (hasDistinctRaw) basePrice = raw;
    else if (storedList !== null) basePrice = Math.max(0, storedList - PRICE_MARKUP - fee);
    else if (raw !== null) basePrice = raw;

    if (basePrice === null) return null;
    if (priceMode === "net") return basePrice + fee;
    return basePrice + fee + (priceMode === "bump" ? BUMP_MARKUP : PRICE_MARKUP);
  }

  // LTV follows the currently selected used-car price mode:
  // selected price ÷ Book value (Book comes straight from the vAuto export).
  // New vehicles intentionally show no LTV/SubP value.
  function activeSubprimeRatio(r) {
    if (isNewVehicle(r)) return null;
    if (r.book === null || r.book === undefined || r.book === 0) return null;
    const price = activePrice(r);
    if (price === null || price === undefined) return null;
    return price / r.book;
  }

  const filtered = useMemo(() => {
    let out = records.filter((r) => {
      if (filters.search) {
        const groups = parseSearchGroups(filters.search);
        const exteriorColor = r.color ? r.color.split(" / ")[0] : r.color;
        const haystack = [
          r.stock, r.year, r.make, r.model, r.type, r.desc, r.status, r.recall,
          exteriorColor, getBasicColor(exteriorColor), r.drivetrain, r.engineText, getEngineSearchTerms(r.engineText || r.drivetrain), r.odometer, r.vin, r.days, activePrice(r), r.book, r.certified ? "certified" : "",
          isNewVehicle(r) ? "new" : "used pre-owned preowned",
        ]
          .filter((v) => v !== null && v !== undefined)
          .join(" ")
          .toLowerCase()
          .replace(/-/g, ""); // hyphens stripped so "F150" matches "F-150", "CRV" matches "CR-V", etc.
        const haystackWords = haystack.split(/[^a-z0-9]+/i).filter(Boolean);
        // Also keep a separator-free version for model names people naturally
        // type/say as one token even when inventory stores a space or hyphen:
        // IS 350 -> is350, GX 550 -> gx550, CX-5 -> cx5, F-150 -> f150, etc.
        const haystackCompact = haystack.replace(/[^a-z0-9]/gi, "");
        const matches = groups.every((group) => group.some((term) => {
          const t = term.replace(/-/g, "");
          const abbreviated = (MODEL_WORD_SHORTENINGS[term.toLowerCase()] || "").toLowerCase().replace(/-/g, "");
          const isAlpha = /^[a-z]+$/i.test(t);
          const matchOne = (candidate) => {
            if (!candidate) return false;
            if (isAlpha) {
              // Letter-only terms must match the START of some word in the
              // haystack — so short terms like "gr" match the standalone
              // trim word "GR" but not letters buried mid-word in something
              // like "Underground". Partial typing ("corv" -> "Corvette")
              // still works since it's a genuine word-start match.
              return haystackWords.some((w) => w.startsWith(candidate));
            }
            // Numbers/VINs/mixed terms keep plain substring matching. Also
            // compare against the separator-free haystack so "is350" finds
            // "IS 350", "gx550" finds "GX 550", "cx5" finds "CX-5", etc.
            const compactCandidate = candidate.replace(/[^a-z0-9]/gi, "");
            return haystack.includes(candidate) || (compactCandidate && haystackCompact.includes(compactCandidate));
          };
          const nickname = (SEARCH_WORD_ALIASES[t.toLowerCase()] || "").toLowerCase();
          return matchOne(t) || matchOne(abbreviated) || matchOne(nickname);
        }));
        if (!matches) return false;
      }
      if (filters.make.length && !filters.make.includes(r.make)) return false;
      if (filters.model.length && !filters.model.includes(r.model)) return false;
      if (filters.type.length && !filters.type.includes(r.type)) return false;
      if (filters.status.length && !filters.status.includes(r.status)) return false;
      if (filters.recall.length && !filters.recall.includes(r.recall)) return false;
      if (filters.scanDate.length && !filters.scanDate.includes(r.scanDate)) return false;
      if (filters.yearMin && (!r.year || r.year < parseInt(filters.yearMin))) return false;
      if (filters.yearMax && (!r.year || r.year > parseInt(filters.yearMax))) return false;
      const price = activePrice(r);
      if (filters.priceMin && (price === null || price < parseFloat(filters.priceMin))) return false;
      if (filters.priceMax && (price === null || price > parseFloat(filters.priceMax))) return false;
      if (filters.odoMax && (r.odometer === null || r.odometer > parseFloat(filters.odoMax))) return false;
      if (filters.certifiedOnly && !r.certified) return false;
      if (filters.condition === "used" && isNewVehicle(r)) return false;
      if (filters.condition === "new" && !isNewVehicle(r)) return false;
      return true;
    });
    out.sort((a, b) => {
      let av = sortField === "subprime" ? activeSubprimeRatio(a) : sortField === "price" ? activePrice(a) : a[sortField];
      let bv = sortField === "subprime" ? activeSubprimeRatio(b) : sortField === "price" ? activePrice(b) : b[sortField];
      if (sortField === "subprime") {
        // Vehicles with no ratio (missing JD Power or price) always sink to
        // the bottom, in either sort direction — so ascending genuinely
        // reads as "best approval odds to worst," not "blanks then best."
        if (av === null && bv === null) return 0;
        if (av === null) return 1;
        if (bv === null) return -1;
        return sortDir === "asc" ? av - bv : bv - av;
      }
      if (av === null || av === undefined) av = typeof bv === "number" ? -Infinity : "";
      if (bv === null || bv === undefined) bv = typeof av === "number" ? -Infinity : "";
      if (typeof av === "string") av = av.toLowerCase();
      if (typeof bv === "string") bv = bv.toLowerCase();
      if (av < bv) return sortDir === "asc" ? -1 : 1;
      if (av > bv) return sortDir === "asc" ? 1 : -1;
      return 0;
    });
    return out;
  }, [records, filters, sortField, sortDir, priceMode]);

  const totalCount = records.length;

  useEffect(() => {
    loadDriveScript();
  }, []);

  useEffect(() => {
    if (driveScriptReady) autoSyncDrive();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [driveScriptReady]);

  // Saves search/filters/sort/panel-visibility to localStorage whenever
  // they change, so a full page reload (e.g. from browser back-navigation
  // after tapping a stock number link, on browsers that don't restore from
  // their own back-forward cache) can restore your exact place instead of
  // resetting to defaults.
  useEffect(() => {
    try {
      const prev = loadUIState();
      localStorage.setItem("lot-ledger-ui-state", JSON.stringify({
        ...prev, filters, sortField, sortDir, showFilters, priceMode, customerView,
      }));
    } catch {
      // Storage can fail (quota, private browsing); losing this is fine.
    }
  }, [filters, sortField, sortDir, showFilters, priceMode, customerView]);

  // Pinned columns (Year, Model): measure the Year column's real rendered width
  // so Model sticks exactly against it (no gap or overlap).
  useLayoutEffect(() => {
    const cells = headRowRef.current?.children;
    if (!cells || cells.length < 2) return;
    const w0 = cells[0].getBoundingClientRect().width;
    const w1 = cells[1].getBoundingClientRect().width;
    const next = { year: 0, model: w0 };
    setStickyLefts((prev) => (Math.abs(prev.model - next.model) < 0.25 ? prev : next));
    setPinnedW((prev) => (Math.abs(prev - (w0 + w1)) < 0.25 ? prev : w0 + w1));
  });

  // Restores scroll position once, after the list has rendered — needs a
  // brief delay since the page's scrollable height isn't final until the
  // table has actually painted its rows.
  useEffect(() => {
    if (totalCount === 0) return;
    const saved = loadUIState().scrollTop;
    if (!saved) return;
    const t = setTimeout(() => {
      if (scrollRef.current) scrollRef.current.scrollTop = saved;
    }, 50);
    return () => clearTimeout(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [totalCount > 0]);

  // True once the page is scrolled far enough that the search block is
  // pinned under the masthead (fully compressed).
  useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    const check = () => {
      const sb = searchRef.current;
      if (!sb) return;
      const stickTop = parseFloat(getComputedStyle(sb).top) || 0;
      const stuck = sb.getBoundingClientRect().top <= stickTop + 4;
      setSearchStuck((p) => (p === stuck ? p : stuck));
    };
    check();
    el.addEventListener("scroll", check, { passive: true });
    window.addEventListener("resize", check);
    return () => { el.removeEventListener("scroll", check); window.removeEventListener("resize", check); };
  }, [headerHeight, isLandscape, showFilters]);

  // Saves scroll position continuously (lightly throttled) so it's available
  // to restore if the page gets fully reloaded.
  useEffect(() => {
    const el = scrollRef.current;
    if (!el) return;
    let ticking = false;
    function onScroll() {
      if (ticking) return;
      ticking = true;
      requestAnimationFrame(() => {
        try {
          const prev = loadUIState();
          localStorage.setItem("lot-ledger-ui-state", JSON.stringify({ ...prev, scrollTop: el.scrollTop }));
        } catch {
          // ignore
        }
        ticking = false;
      });
    }
    el.addEventListener("scroll", onScroll, { passive: true });
    return () => el.removeEventListener("scroll", onScroll);
  }, []);

  // Measures the sticky banner's actual rendered height so the table's
  // column header row can stick just below it (rather than at top:0, which
  // would put it underneath the banner instead of visible beneath it).
  useEffect(() => {
    const el = headerRef.current;
    if (!el) return;
    const update = () => setHeaderHeight(el.getBoundingClientRect().height);
    update();
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Size the table box to exactly the space left under the sticky masthead +
  // search block, so the page can never scroll past the point where they stick
  // (which let the table header slide up over the NET / Show buttons).
  useLayoutEffect(() => {
    const calc = () => {
      const sb = searchRef.current;
      const sh = sb ? sb.offsetHeight : 0;
      const h = Math.floor(window.innerHeight - headerHeight - sh - 12);
      setTableMaxH(h > 160 ? h : null);
    };
    calc();
    window.addEventListener("resize", calc);
    let ro;
    if (searchRef.current && typeof ResizeObserver !== "undefined") {
      ro = new ResizeObserver(calc);
      ro.observe(searchRef.current);
    }
    return () => { window.removeEventListener("resize", calc); if (ro) ro.disconnect(); };
  }, [headerHeight, showFilters, isLandscape]);

  // Preserve the perfect portrait position; landscape gets a tiny extra
  // clearance so the search bar cannot creep under the masthead.
  useEffect(() => {
    const updateOrientation = () => setIsLandscape(window.innerWidth > window.innerHeight);
    updateOrientation();
    window.addEventListener("resize", updateOrientation);
    window.addEventListener("orientationchange", updateOrientation);
    return () => {
      window.removeEventListener("resize", updateOrientation);
      window.removeEventListener("orientationchange", updateOrientation);
    };
  }, []);

  // The table's own header row uses CSS position:sticky (top:0, relative to
  // the table's own scroll box) to stay pinned while scrolling *within* the
  // table's row list — reliable here since the table scrolls both axes via
  // "auto"/"auto", avoiding the visible/auto pairing quirk that broke this
  // before. That native stickiness alone isn't enough once the table's own
  // box has scrolled up under the separately-sticky banner, though — so this
  // effect adds one extra JS-computed nudge on top: it measures the row's
  // pure sticky position, then pushes it down just enough to clear the
  // banner, composing the two independent sticky contexts correctly.
  // (Removed: the JS transform that tried to keep the header flush under
  // the banner even during full-page edge-strip scrolling was causing the
  // header to intermittently disappear rather than just be imprecise.
  // Plain CSS position:sticky below reliably keeps it pinned while
  // scrolling within the table itself, which is the more important case.)

  function toggleSort(field) {
    if (sortField === field) {
      setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    } else {
      setSortField(field);
      setSortDir("asc");
    }
  }

  function SortIcon({ field }) {
    if (sortField !== field) return null;
    return sortDir === "asc" ? <ChevronUp size={13} style={{ display: "inline" }} /> : <ChevronDown size={13} style={{ display: "inline" }} />;
  }

  if (!unlocked) {
    return (
      <div style={{ height: "100vh", background: "#1E2027", color: "#ECE7DC", fontFamily: "'IBM Plex Sans', system-ui, sans-serif", display: "flex", alignItems: "center", justifyContent: "center", padding: 24 }}>
        <style>{`@import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@700&family=IBM+Plex+Sans:wght@400;500;600&display=swap');`}</style>
        <form onSubmit={handleUnlock} style={{ width: "100%", maxWidth: 320, textAlign: "center" }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 10, marginBottom: 20 }}>
            <Gauge size={24} color="#F2A93B" />
            <h1 style={{ fontFamily: "'Space Grotesk', sans-serif", fontSize: 20, fontWeight: 700, margin: 0, letterSpacing: 1, color: "#F2A93B" }}>
              The Lot Ledger
            </h1>
          </div>
          <input
            type="password"
            autoFocus
            value={passwordInput}
            onChange={(e) => { setPasswordInput(e.target.value); setPasswordError(false); }}
            placeholder="Password"
            style={{
              width: "100%", boxSizing: "border-box", background: "#3D4354", border: `1px solid ${passwordError ? "#C1502E" : "#6B7280"}`,
              color: "#ECE7DC", borderRadius: 6, padding: "10px 12px", fontSize: 16, textAlign: "center", outline: "none", marginBottom: 12,
            }}
          />
          {passwordError && (
            <div style={{ color: "#C1502E", fontSize: 13.5, marginBottom: 12 }}>Incorrect password.</div>
          )}
          <button type="submit" style={{
            width: "100%", background: "#F2A93B", border: "none", color: "#1E2027", fontWeight: 700,
            borderRadius: 6, padding: "10px 12px", fontSize: 15, cursor: "pointer",
          }}>
            Unlock
          </button>
        </form>
      </div>
    );
  }

  return (
    <div ref={scrollRef} className="lg-scroll" style={{ height: "100vh", overflowY: "auto", overscrollBehavior: "contain", WebkitOverflowScrolling: "touch", background: "#1E2027", color: "#ECE7DC", fontFamily: "'IBM Plex Sans', system-ui, sans-serif" }}>
      <style>{`
        html, body, #root { height: 100%; margin: 0; overscroll-behavior: none; overflow: hidden; }
        .lg-scroll { scrollbar-width: none; -ms-overflow-style: none; }
        .lg-scroll::-webkit-scrollbar { display: none; width: 0; height: 0; }
        @import url('https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@500;700&family=IBM+Plex+Sans:wght@400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap');
        .lg-mono { font-family: 'IBM Plex Mono', monospace; }
        .lg-display { font-family: 'Space Grotesk', sans-serif; }
        .lg-input {
          background: #3D4354; border: 1px solid #6B7280; color: #ECE7DC;
          border-radius: 6px; padding: 7px 10px; font-size: 15px; font-family: 'IBM Plex Sans', sans-serif;
          outline: none; width: 100%; box-sizing: border-box; position: relative; z-index: 45;
        }
        .lg-input:focus { border-color: #FFC15E; background: #454C60; }
        .lg-input::placeholder { color: #B4B8BF; }
        .lg-th { cursor: pointer; user-select: none; white-space: nowrap; }
        .lg-th:hover { color: #F2A93B; }
        .lg-row:hover { background: #2C303A !important; }
        ::-webkit-scrollbar { height: 10px; width: 10px; }
        ::-webkit-scrollbar-track { background: #1B1D22; }
        ::-webkit-scrollbar-thumb { background: #3A3F49; border-radius: 5px; }
        @media (prefers-reduced-motion: reduce) { * { transition: none !important; animation: none !important; } }
      `}</style>

      <div style={{ padding: "6px 12px 0", display: "flex", flexDirection: "column", gap: 6 }}>
        {/* Upload zone */}
        <div
          onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => { e.preventDefault(); setDragOver(false); handleFiles(e.dataTransfer.files); }}
          style={{
            border: `1.5px dashed ${dragOver ? "#F2A93B" : "#3A3F49"}`,
            borderRadius: 10,
            padding: "3px 6px",
            display: "flex",
            alignItems: "stretch",
            background: dragOver ? "#24272E" : "transparent",
            transition: "border-color 0.15s, background 0.15s",
          }}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".csv,.xlsx,.xls,text/csv,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            multiple
            style={{ display: "none" }}
            onChange={(e) => { handleFiles(e.target.files); e.target.value = ""; }}
          />

          <div
            onClick={openDrivePicker}
            style={{
              flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 6,
              fontSize: 15.5, color: "#ECE7DC", cursor: "pointer", padding: "3px 4px",
            }}
          >
            <Upload size={17} color="#F2A93B" style={{ flexShrink: 0 }} />
            Cloud Drive
          </div>

          <div style={{ width: 1, background: "#3A3F49", margin: "0 4px" }} />

          <div
            onClick={() => fileInputRef.current?.click()}
            style={{
              flex: 1, display: "flex", alignItems: "center", justifyContent: "center", gap: 6,
              fontSize: 15.5, color: "#ECE7DC", cursor: "pointer", padding: "3px 4px",
            }}
          >
            <FileSpreadsheet size={17} color="#F2A93B" style={{ flexShrink: 0 }} />
            Upload XLS
          </div>
        </div>
      </div>

      {showDrivePicker && (
        <div
          onClick={() => setShowDrivePicker(false)}
          style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.6)", zIndex: 100, display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: "#24272E", borderRadius: 12, padding: 16, width: "100%", maxWidth: 420, maxHeight: "70vh", display: "flex", flexDirection: "column" }}
          >
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
              <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 16, fontWeight: 600 }}>
                <FolderOpen size={18} color="#F2A93B" />
                Cloud Drive
              </div>
              <X size={18} style={{ cursor: "pointer", color: "#9A9C9E" }} onClick={() => setShowDrivePicker(false)} />
            </div>

            {driveLoading && (
              <div style={{ display: "flex", alignItems: "center", gap: 8, color: "#9A9C9E", fontSize: 14, padding: "16px 0" }}>
                <Loader2 size={16} style={{ animation: "spin 1s linear infinite" }} /> Working…
              </div>
            )}

            {driveError && !driveLoading && (
              <div style={{ display: "flex", alignItems: "center", gap: 8, color: "#C1502E", fontSize: 13.5, padding: "8px 0" }}>
                <AlertTriangle size={14} /> {driveError}
              </div>
            )}

            {!driveLoading && driveFiles.length > 0 && (
              <div style={{ overflowY: "auto", display: "flex", flexDirection: "column", gap: 4 }}>
                {driveFiles.map((f) => (
                  <button
                    key={f.id}
                    onClick={() => selectDriveFile(f)}
                    style={{
                      display: "flex", alignItems: "center", gap: 8, background: "#2C303A", border: "1px solid #3A3F49",
                      borderRadius: 8, padding: "10px 12px", color: "#ECE7DC", fontSize: 14.5, textAlign: "left", cursor: "pointer",
                    }}
                  >
                    <FileSpreadsheet size={15} color="#F2A93B" style={{ flexShrink: 0 }} />
                    {f.name}
                  </button>
                ))}
              </div>
            )}
          </div>
        </div>
      )}

      {/* Header */}
      <div ref={headerRef} style={{ background: "#000000", padding: "20px 16px 0", textAlign: "center", position: "sticky", top: 0, zIndex: 60 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 10, transform: "translateY(-3px)" }}>
          <Gauge size={22} color="#E8C468" />
          <h1 className="lg-display" style={{ fontSize: 21, fontWeight: 700, margin: 0, letterSpacing: 2, color: "#E8C468", textTransform: "uppercase" }}>
            The{" "}
            <span
              onClick={handleLotTap}
              style={{
                display: "inline-block", position: "relative", zIndex: 1,
                padding: "12px 14px", margin: "-12px -14px",
                userSelect: "none", WebkitUserSelect: "none",
                WebkitTapHighlightColor: "transparent", touchAction: "manipulation",
              }}
            >Lot</span>{" "}
            Ledger
          </h1>
        </div>
        <div style={{ fontSize: 11, color: "#7A7565", marginTop: 6 }}>
          designed by <b style={{ color: "#FFE29A" }}>Jeff Patrick</b>
        </div>
        <div style={{ height: 14 }} />
      </div>

      <div style={{ padding: "10px 12px 10px 8px", display: "flex", flexDirection: "column", gap: 8 }}>
        {/* Processing queue */}
        {queue.some((it) => it.status !== "done") && (
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {queue.filter((it) => it.status !== "done").map((it) => (
              <div key={it.id} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 14.5, background: "#24272E", borderRadius: 6, padding: "7px 12px" }}>
                {it.status === "reading" ? (
                  <Loader2 size={14} className="lg-mono" style={{ animation: "spin 1s linear infinite" }} />
                ) : it.status === "error" ? (
                  <AlertTriangle size={14} color="#C1502E" />
                ) : (
                  <span style={{ color: "#3FA796" }}>✓</span>
                )}
                <span style={{ flex: 1 }}>{it.name}</span>
                <span style={{ color: "#9A9C9E" }}>
                  {it.status === "reading" && "reading…"}
                  {it.status === "done" && `${it.count} rows added`}
                  {it.status === "error" && it.error}
                </span>
                <X size={13} style={{ cursor: "pointer", color: "#6B6D70" }} onClick={() => setQueue((q) => q.filter((x) => x.id !== it.id))} />
              </div>
            ))}
          </div>
        )}

        {totalCount === 0 && queue.length === 0 && (
          <div style={{ textAlign: "center", color: "#6B6D70", fontSize: 15, padding: "30px 0" }}>
            No inventory loaded — import a CSV above to get started.
          </div>
        )}

        {totalCount > 0 && (
          <div>
            {/* General search — sticky right below the banner, visible
                whether the filter grid is shown or hidden. This lives
                outside the filters card itself so its containing block
                spans the whole page (through the table and footer) —
                otherwise it only has room to stay stuck for a short
                span before running out of container, which is why it
                broke specifically at the very bottom of a long scroll. */}
            <div className="lg-search-sticky" ref={searchRef} style={{
              "--lg-header-height": `${headerHeight}px`,
              position: "sticky", top: headerHeight + (isLandscape ? 5 : 0), zIndex: 55,
              // Anchor to the measured masthead bottom. Landscape adds only 5px of clearance;
              // portrait remains exactly at the measured edge.
              background: "#24272E", padding: "10px 12px 4px",
              borderTopLeftRadius: 10, borderTopRightRadius: 10,
            }}>
              <div style={{ position: "relative", maxWidth: 640, margin: "0 auto 4px", transform: "translateY(-4px)" }}>
                <input
                  ref={searchInputRef}
                  className="lg-input"
                  style={{ padding: "10px 92px 10px 46px", textAlign: "center" }}
                  placeholder="Search anything (stock, VIN, model, color, price…)"
                  value={filters.search}
                  onChange={(e) => setFilters((f) => ({ ...f, search: e.target.value }))}
                />
                <button
                  onClick={toggleVoiceSearch}
                  title="Voice search"
                  style={{
                    position: "absolute", left: 2, top: "50%", transform: "translateY(-50%)",
                    background: "none", border: "none", cursor: "pointer",
                    width: 44, height: 44, minWidth: 44, minHeight: 44,
                    display: "flex", alignItems: "center", justifyContent: "center", zIndex: 46,
                  }}
                >
                  <Mic size={24} color={listening ? "#F2A93B" : "#9A9C9E"} style={listening ? { animation: "micPulse 1s ease-in-out infinite" } : undefined} />
                </button>
                <div style={{ position: "absolute", right: 2, top: "50%", transform: "translateY(-50%)", display: "flex", alignItems: "center", gap: 2, zIndex: 46 }}>
                  <button
                    onClick={() => setVoiceLang((l) => (l === "en-US" ? "es-US" : "en-US"))}
                    title="Voice search language"
                    style={{
                      background: "none", border: "1px solid #3A3F49", color: "#9A9C9E",
                      borderRadius: 5, padding: "3px 5px", fontSize: 10.5, fontWeight: 600,
                      cursor: "pointer", lineHeight: 1, minHeight: 30,
                    }}
                  >
                    {voiceLang === "en-US" ? "EN" : "ES"}
                  </button>
                  <button
                    onClick={toggleVoiceSearch}
                    title="Voice search"
                    style={{
                      background: "none", border: "none", cursor: "pointer",
                      width: 40, height: 44, minWidth: 40, minHeight: 44,
                      display: "flex", alignItems: "center", justifyContent: "center",
                    }}
                  >
                    <Mic size={24} color={listening ? "#F2A93B" : "#9A9C9E"} style={listening ? { animation: "micPulse 1s ease-in-out infinite" } : undefined} />
                  </button>
                </div>
              </div>
              <div style={{ position: "relative", display: "flex", alignItems: "center", justifyContent: "center", marginBottom: 8 }}>
                <div style={{ fontSize: 13, color: "#9A9C9E" }}>
                  {filtered.length}/{totalCount} vehicles
                </div>
                {!showFilters && (
                  <>
                    <button
                      onClick={() => setPriceMode((m) => (m === "list" ? "bump" : m === "bump" ? "net" : "list"))}
                      title={priceMode === "list"
                        ? "LIST: NET + $2,000. Tap for BUMP."
                        : priceMode === "bump"
                          ? "BUMP: NET + $4,000. Tap for NET."
                          : "NET: Price + $598. Tap for LIST."}
                      style={{
                        background: priceMode === "bump" ? "#3FA796" : priceMode === "list" ? "#D4A72C" : "#C1502E",
                        border: `1px solid ${priceMode === "bump" ? "#62C2B1" : priceMode === "list" ? "#F2C94C" : "#E06B4B"}`,
                        color: priceMode === "list" ? "#1B1D22" : "#ECE7DC", fontWeight: 700, borderRadius: 6,
                        padding: "4px 8px", fontSize: 12.5, cursor: "pointer",
                        position: "absolute", left: 8, zIndex: 50,
                        transform: searchStuck ? "translateY(2px)" : "none",
                      }}
                    >
                      {priceMode === "list" ? "LIST" : priceMode === "bump" ? "BUMP" : "NET"}
                    </button>
                    <button onClick={() => setShowFilters((s) => !s)} style={{ background: "none", border: "none", color: "#ECE7DC", fontSize: 17, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5, cursor: "pointer", padding: 8, position: "absolute", right: 0, zIndex: 50 }}>
                      Show
                    </button>
                  </>
                )}
              </div>
              </div>

              {showFilters && (
                <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(150px, 1fr))", gap: 8, alignItems: "start", maxWidth: 640, margin: "0 auto" }}>
                  <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                    <MultiSelect label="Make" options={makes} selected={filters.make}
                      onChange={(vals) => setFilters((f) => ({ ...f, make: vals }))} />
                    <MultiSelect label="Model" options={models} selected={filters.model}
                      onChange={(vals) => setFilters((f) => ({ ...f, model: vals }))} />
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                    <MultiSelect label="Type" options={types} selected={filters.type}
                      onChange={(vals) => setFilters((f) => ({ ...f, type: vals }))} />
                    <input className="lg-input" type="number" placeholder="Max odometer" value={filters.odoMax}
                      onChange={(e) => setFilters((f) => ({ ...f, odoMax: e.target.value }))} />
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                    <input className="lg-input" type="number" placeholder="Year min" value={filters.yearMin}
                      onChange={(e) => setFilters((f) => ({ ...f, yearMin: e.target.value }))} />
                    <input className="lg-input" type="number" placeholder="Year max" value={filters.yearMax}
                      onChange={(e) => setFilters((f) => ({ ...f, yearMax: e.target.value }))} />
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 5 }}>
                    <input className="lg-input" type="number" placeholder="Price min ($)" value={filters.priceMin}
                      onChange={(e) => setFilters((f) => ({ ...f, priceMin: e.target.value }))} />
                    <input className="lg-input" type="number" placeholder="Price max ($)" value={filters.priceMax}
                      onChange={(e) => setFilters((f) => ({ ...f, priceMax: e.target.value }))} />
                  </div>
                  <div style={{ gridColumn: "1 / -1", display: "flex", alignItems: "center", justifyContent: "center", gap: 16, marginTop: 2, marginLeft: 32, width: "calc(100% - 32px)", paddingLeft: 66, boxSizing: "border-box", flexWrap: "wrap", position: "relative" }}>
                    <button
                      onClick={() => setPriceMode((m) => (m === "list" ? "bump" : m === "bump" ? "net" : "list"))}
                      title={priceMode === "list"
                        ? "LIST: NET + $2,000. Tap for BUMP."
                        : priceMode === "bump"
                          ? "BUMP: NET + $4,000. Tap for NET."
                          : "NET: Price + $598. Tap for LIST."}
                      style={{
                        background: priceMode === "bump" ? "#3FA796" : priceMode === "list" ? "#D4A72C" : "#C1502E",
                        border: `1px solid ${priceMode === "bump" ? "#62C2B1" : priceMode === "list" ? "#F2C94C" : "#E06B4B"}`,
                        color: priceMode === "list" ? "#1B1D22" : "#ECE7DC", fontWeight: 700, borderRadius: 6,
                        padding: "5px 10px", fontSize: 13.5, cursor: "pointer",
                        position: "absolute", left: 0,
                      }}
                    >
                      {priceMode === "list" ? "LIST" : priceMode === "bump" ? "BUMP" : "NET"}
                    </button>
                    <button
                      onClick={() => setFilters((f) => ({
                        ...f,
                        condition: f.condition === "all" ? "used" : f.condition === "used" ? "new" : "all",
                      }))}
                      style={{ background: "none", border: "1px solid #3A3F49", color: "#9A9C9E", borderRadius: 6, padding: "5px 10px", fontSize: 13.5, cursor: "pointer" }}
                    >
                      {filters.condition === "all" ? "All" : filters.condition === "used" ? "Used" : "New"}
                    </button>
                    <button
                      onClick={() => setCustomerView((v) => !v)}
                      title={customerView ? "Client View is ON: Days and LTV are hidden. Tap to show them." : "Tap to hide Days and LTV before showing a client."}
                      style={{
                        background: customerView ? "#3FA796" : "none",
                        border: `1px solid ${customerView ? "#62C2B1" : "#3A3F49"}`,
                        color: customerView ? "#12211E" : "#9A9C9E",
                        fontWeight: customerView ? 700 : 400,
                        borderRadius: 6, padding: "5px 10px", fontSize: 13.5, cursor: "pointer",
                      }}
                    >
                      Client View
                    </button>
                    <button
                      onClick={() => setFilters({
                        search: "", make: [], model: [], type: [], status: [], recall: [], scanDate: [],
                        yearMin: "", yearMax: "", priceMin: "", priceMax: "", odoMax: "", certifiedOnly: false, condition: "all",
                      })}
                      style={{ background: "none", border: "1px solid #C1502E", color: "#C1502E", fontWeight: 400, borderRadius: 6, padding: "5px 10px", fontSize: 13.5, cursor: "pointer" }}
                    >
                      Clear search
                    </button>
                  </div>
                  <div style={{ gridColumn: "1 / -1", display: "flex", justifyContent: "flex-end", marginTop: 2 }}>
                    <button onClick={() => setShowFilters(false)} style={{ background: "none", border: "none", color: "#ECE7DC", fontSize: 17, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5, cursor: "pointer", padding: 8, zIndex: 50 }}>
                      Hide
                    </button>
                  </div>
                </div>
              )}

            {/* Table */}
            {/* Column header — a separate table from the body, kept in
                horizontal sync via JS (see the sync effect below). This
                avoids the CSS ambiguity of position:sticky living inside an
                element that also needs horizontal overflow — that pairing
                was the root cause of the header sticking to the wrong
                position instead of the actual screen. */}
            <div
              ref={tableRef}
              className="lg-scroll"
              onTouchStart={(e) => {
                swipeCollapseTouch.current.startY = e.touches[0].clientY;
                const a = axisLock.current;
                clearTimeout(a.timer); clearTimeout(a.snapTimer);
                releaseAxisLock(e.currentTarget);
                a.down = true;
                a.x0 = e.touches[0].clientX; a.y0 = e.touches[0].clientY;
                a.left0 = e.currentTarget.scrollLeft;
              }}
              onTouchEnd={(e) => {
                const a = axisLock.current;
                const el = e.currentTarget;
                a.down = false;
                clearTimeout(a.timer);
                if (a.axis === "y") {
                  // keep the columns locked until the vertical scroll has fully stopped
                  a.timer = setTimeout(() => releaseAxisLock(el), 250);
                } else {
                  queueSnap(el, 140);
                }
              }}
              onTouchCancel={(e) => { axisLock.current.down = false; releaseAxisLock(e.currentTarget); }}
              onScroll={(e) => {
                const a = axisLock.current;
                const el = e.currentTarget;
                if (a.axis === "y") {
                  if (el.scrollLeft !== a.left0) el.scrollLeft = a.left0;
                  if (!a.down) {
                    clearTimeout(a.timer);
                    a.timer = setTimeout(() => releaseAxisLock(el), 160);
                  }
                  return;
                }
                if (!a.down) queueSnap(el, 110);
              }}
              onTouchMove={(e) => {
                const a = axisLock.current;
                if (a.axis === null) {
                  const dx = e.touches[0].clientX - a.x0;
                  const dy = e.touches[0].clientY - a.y0;
                  if (Math.abs(dx) > 5 || Math.abs(dy) > 5) {
                    // whichever way the finger is moving more decides the axis (same call the browser makes)
                    a.axis = Math.abs(dy) > Math.abs(dx) ? "y" : "x";
                    // vertical: switch sideways scrolling off outright for this gesture
                    if (a.axis === "y") e.currentTarget.style.overflowX = "hidden";
                  }
                }
                if (!showFilters) return;
                const dy = e.touches[0].clientY - swipeCollapseTouch.current.startY;
                if (dy < -12) setShowFilters(false); // swiped up — collapse the menu, don't fight the scroll itself
              }}
              style={{ background: "#24272E", borderRadius: 10, overflow: "auto", maxHeight: tableMaxH != null ? tableMaxH : (showFilters ? "60vh" : "78vh"), overscrollBehavior: "auto", WebkitOverflowScrolling: "touch" }}
            >
              <table style={{ width: "max-content", borderCollapse: "collapse", fontSize: 14.5, tableLayout: "fixed" }}>
                <colgroup>
                  <col style={{ width: "34px" }} />  {/* Year */}
                  <col style={{ width: "100px" }} /> {/* Model */}
                  <col style={{ width: "44px" }} />  {/* Stock */}
                  <col style={{ width: "40px" }} />  {/* Make */}
                  <col style={{ width: "62px" }} />  {/* Price */}
                  <col style={{ width: "50px" }} />  {/* Odo */}
                  <col style={{ width: "62px" }} />  {/* Color */}
                  <col style={{ width: "42px" }} />  {/* Type */}
                  <col style={{ width: "66px" }} />  {/* Engine/Drivetrain */}
                  <col style={{ width: "90px" }} />  {/* VIN */}
                  <col style={{ width: "28px" }} />  {/* Cert */}
                  {showDays && <col style={{ width: "36px" }} /> /* Days */}
                  {showLtv && <col style={{ width: "48px" }} /> /* LTV */}
                  {hasRecall && <col style={{ width: "48px" }} /> /* Recall */}
                  {showMarkup && <col style={{ width: "62px" }} /> /* Markup (secret) */}
                </colgroup>
                <thead>
                  <tr ref={headRowRef} style={{ position: "sticky", top: 0, background: "#1F2228", zIndex: 56 }}>
                    {[
                      ["year", "Year"], ["model", "Model"], ["stock", "Stock"], ["make", "Make"],
                      ["price", "Price"], ["odometer", "Odo"], ["color", "Color"], ["type", "Type"], ["drivetrain", "Engine/Drivetrain"],
                      ["vin", "VIN"],
                      ["certified", "Cert"],
                      ["days", "Days"], ["subprime", "LTV"], ["recall", "Recall"], ["markup", "Markup"],
                    ].filter(([field]) => !(field === "days" && !showDays) && !(field === "subprime" && !showLtv) && !(field === "recall" && !hasRecall) && !(field === "markup" && !showMarkup)).map(([field, label]) => (
                      <th key={field} className="lg-th" onClick={() => toggleSort(field)}
                        style={{
                          textAlign: "left", padding: "7px 5px", color: "#9A9C9E", fontWeight: 600, borderBottom: "1px solid #3A3F49",
                          ...(stickyLefts[field] !== undefined ? { position: "sticky", left: stickyLefts[field], zIndex: 3, background: "#1F2228" } : {}),
                          ...(field === "model" ? { borderRight: "1px solid #3A3F49" } : {}),
                        }}>
                        {label} <SortIcon field={field} />
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody key={priceMode}>
                  {filtered.map((r, i) => (
                    <tr key={r.vin + r.scanDate + i} className="lg-row" style={{ background: i % 2 ? "#22252B" : "#24272E" }}>
                      <td style={{ padding: "4px 5px", ...stickyCell(0) }}>{r.year}</td>
                      <td style={{ padding: "4px 5px", ...stickyCell(stickyLefts.model), borderRight: "1px solid #3A3F49" }}>
                        {modelLineBreakParts(r.model).map((part, pi) => (
                          <span key={pi}>{pi > 0 && <br />}{part}</span>
                        ))}
                        <div style={{ color: "#6B6D70", fontSize: 13 }}>{r.desc}</div>
                      </td>
                      <td className="lg-mono" style={{ padding: "4px 5px" }}>
                        <a
                          href={`https://www.miltonmartintoyota.com/${isNewVehicle(r) ? "new-vehicles" : "used-vehicles"}/?q=${encodeURIComponent(r.stock)}`}
                          target="_blank"
                          rel="noopener noreferrer"
                          style={{ color: "inherit", textDecoration: "underline", textDecorationColor: "#6B6D70" }}
                        >
                          {r.stock}
                        </a>
                      </td>
                      <td style={{ padding: "4px 5px", whiteSpace: "nowrap" }}>{r.make}</td>
                      <td className="lg-mono" style={{ padding: "4px 5px" }}>{activePrice(r) !== null ? `$${activePrice(r).toLocaleString()}` : ""}</td>
                      <td className="lg-mono" style={{ padding: "4px 5px" }}>{r.odometer?.toLocaleString?.() ?? ""}</td>
                      <td style={{ padding: "4px 5px" }}>
                        {r.color && r.color.includes(" / ") ? (
                          r.color.split(" / ").map((c, ci) => <div key={ci}>{c}</div>)
                        ) : (
                          r.color
                        )}
                      </td>
                      <td style={{ padding: "4px 5px", color: "#9A9C9E" }}>{r.type}</td>
                      <td style={{ padding: "4px 5px", color: "#9A9C9E" }}>{r.drivetrain}</td>
                      <td className="lg-mono" style={{ padding: "4px 5px", fontSize: 12, wordBreak: "break-all" }}>{r.vin}</td>
                      <td style={{ padding: "4px 5px" }}>{r.certified ? "Yes" : ""}</td>
                      {showDays && <td className="lg-mono" style={{ padding: "4px 5px", color: "#9A9C9E" }}>{r.days ?? ""}</td>}
                      {showLtv && (
                      <td className="lg-mono" style={{ padding: "4px 5px" }}>
                        {(() => {
                          const ratio = activeSubprimeRatio(r);
                          if (ratio === null) return "";
                          const pct = Math.round(ratio * 100);
                          const color = pct >= 131 ? "#C1502E" : pct >= 120 ? "#D4A72C" : "#3FA796";
                          const weight = pct >= 120 ? 700 : 400;
                          const showSubP = pct < 120;
                          return (
                            <span style={{ color, fontWeight: weight }}>
                              {pct}%{showSubP ? " SubP" : ""}
                            </span>
                          );
                        })()}
                      </td>
                      )}
                      {hasRecall && (
                      <td style={{ padding: "4px 5px" }}>
                        {r.recall && (
                          <span style={{ color: /open/i.test(r.recall) ? "#C1502E" : "#3FA796", fontWeight: 600 }}>{r.recall}</span>
                        )}
                      </td>
                      )}
                      {showMarkup && (
                        <td className="lg-mono" style={{ padding: "4px 5px" }}>
                          {!isNewVehicle(r) && r.markup !== null && r.markup !== undefined && (
                            <span style={{ color: r.markup < 0 ? "#C1502E" : "#3FA796", fontWeight: 600 }}>
                              {r.markup < 0 ? "-" : "+"}${Math.abs(r.markup).toLocaleString()}
                            </span>
                          )}
                        </td>
                      )}
                    </tr>
                  ))}
                </tbody>
              </table>
              {filtered.length === 0 && (
                <div style={{ textAlign: "center", color: "#6B6D70", padding: "24px", fontSize: 15 }}>No vehicles match these filters.</div>
              )}
            </div>

          </div>
        )}
      </div>
      <style>{`
        @keyframes spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }
        @keyframes micPulse { 0%, 100% { opacity: 1; transform: scale(1); } 50% { opacity: 0.5; transform: scale(1.15); } }
      `}</style>

      {["left", "right"].map((side) => (
        <div
          key={side}
          ref={side === "left" ? leftStripRef : rightStripRef}
          onTouchStart={(e) => {
            edgeTouch.current.startY = e.touches[0].clientY;
            edgeTouch.current.startScrollTop = scrollRef.current.scrollTop;
            edgeTouch.current.lastY = e.touches[0].clientY;
            edgeTouch.current.acc = 0;
          }}
          onTouchMove={(e) => {
            const y = e.touches[0].clientY;
            const dy = y - edgeTouch.current.startY;
            // Behave like normal touch scrolling: the spreadsheet rows move first,
            // and only what is left over moves the page (banner / upload bar).
            // Accumulate sub-pixel finger movement so slow drags aren't rounded away
            // (browsers round scrollTop, which stalled downward scrolling).
            edgeTouch.current.acc = (edgeTouch.current.acc || 0) + ((edgeTouch.current.lastY ?? y) - y);
            let d = Math.trunc(edgeTouch.current.acc); // + = scroll down
            edgeTouch.current.acc -= d;
            edgeTouch.current.lastY = y;
            const tbl = tableRef.current;
            const pg = scrollRef.current;
            const moveTable = () => {
              if (!tbl || d === 0) return;
              const before = tbl.scrollTop;
              tbl.scrollTop = before + d;
              d -= tbl.scrollTop - before;
            };
            const movePage = () => {
              if (d === 0) return;
              const before = pg.scrollTop;
              pg.scrollTop = before + d;
              d -= pg.scrollTop - before;
            };
            if (d > 0) { movePage(); moveTable(); }   // finger up: collapse upload bar first, then rows
            else { moveTable(); movePage(); }          // finger down: rows first, then reveal bar
            if (dy < -12) setShowFilters(false);       // finger up also collapses the menu
            if (!showFilters && dy > 12) setShowFilters(true); // side-scroll down reveals the menu
          }}
          style={{
            position: "fixed",
            top: 0,
            bottom: 0,
            [side]: 0,
            width: 40,
            zIndex: 40,
            background: "transparent",
            touchAction: "none",
          }}
        />
      ))}
    </div>
  );
      }
