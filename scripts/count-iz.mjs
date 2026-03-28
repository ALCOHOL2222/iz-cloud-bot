import { chromium } from "playwright";

const APPS_SCRIPT_URL = process.env.APPS_SCRIPT_URL || "";
const TZ = process.env.TZ_NAME || "Europe/Moscow";
const ROOT_SITEMAP = "https://iz.ru/sitemap.xml";

if (!APPS_SCRIPT_URL) {
  console.error("ERROR: APPS_SCRIPT_URL is empty");
  process.exit(1);
}

const EXCLUDED_FIRST_SEGMENTS = new Set([
  "", "search", "tags", "tag", "authors", "author", "topic", "themes", "theme",
  "special", "specprojects", "project", "projects", "reklama", "advert", "about",
  "contacts", "company", "dossier", "poll", "tests", "games", "tv", "weather", "archive"
]);

function todayIso() {
  const fmt = new Intl.DateTimeFormat("en-CA", {
    timeZone: TZ,
    year: "numeric",
    month: "2-digit",
    day: "2-digit"
  });

  const parts = Object.fromEntries(
    fmt.formatToParts(new Date())
      .filter(x => x.type !== "literal")
      .map(x => [x.type, x.value])
  );

  return `${parts.year}-${parts.month}-${parts.day}`;
}

function normalizeIzUrl(raw) {
  try {
    const u = new URL(raw, "https://iz.ru");
    if (!/(^|\.)iz\.ru$/i.test(u.hostname)) return null;
    if (u.hostname === "www.iz.ru") u.hostname = "iz.ru";
    u.hash = "";
    u.search = "";
    if (u.pathname !== "/" && u.pathname.endsWith("/")) {
      u.pathname = u.pathname.replace(/\/+$/, "");
    }
    return u.toString();
  } catch {
    return null;
  }
}

function detectType(url) {
  if (/-izi(?:[/?#]|$)/i.test(url)) return "izi";
  if (/-iiz(?:[/?#]|$)/i.test(url)) return "iiz";
  return "other";
}

function hasFileExtension(pathname) {
  return /\.[a-z0-9]{2,6}$/i.test(pathname);
}

function isCountableMaterialUrl(url) {
  try {
    const u = new URL(url);
    const path = u.pathname.replace(/\/+$/, "");
    if (!path || path === "/") return false;
    if (hasFileExtension(path)) return false;

    const parts = path.split("/").filter(Boolean);
    if (parts.length < 2) return false;

    const first = (parts[0] || "").toLowerCase();
    if (EXCLUDED_FIRST_SEGMENTS.has(first)) return false;

    const last = parts[parts.length - 1] || "";
    if (last.length < 4) return false;

    return true;
  } catch {
    return false;
  }
}

function extractIsoDate(value) {
  const s = String(value || "");
  const m = s.match(/(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : null;
}

function parseSitemapIndex(xml) {
  const out = [];
  const re = /<sitemap>\s*<loc>([\s\S]*?)<\/loc>(?:[\s\S]*?<lastmod>([\s\S]*?)<\/lastmod>)?[\s\S]*?<\/sitemap>/gi;
  let m;
  while ((m = re.exec(xml)) !== null) {
    const loc = normalizeIzUrl(m[1].trim());
    if (!loc) continue;
    out.push({ loc, lastmodRaw: (m[2] || "").trim() });
  }
  return out;
}

function parseUrlSet(xml) {
  const out = [];
  const re = /<url>\s*<loc>([\s\S]*?)<\/loc>(?:[\s\S]*?<lastmod>([\s\S]*?)<\/lastmod>)?[\s\S]*?<\/url>/gi;
  let m;
  while ((m = re.exec(xml)) !== null) {
    const loc = normalizeIzUrl(m[1].trim());
    if (!loc) continue;
    out.push({ loc, lastmodRaw: (m[2] || "").trim() });
  }
  return out;
}

async function fetchText(page, url) {
  const response = await page.goto(url, {
    waitUntil: "domcontentloaded",
    timeout: 120000
  });

  if (!response) {
    throw new Error(`No response for ${url}`);
  }

  return await page.content();
}

async function collectToday() {
  const browser = await chromium.launch({ headless: true });

  const context = await browser.newContext({
    userAgent: "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    viewport: { width: 1440, height: 900 },
    locale: "ru-RU"
  });

  const page = await context.newPage();

  try {
    const today = todayIso();
    const queue = [ROOT_SITEMAP];
    const visited = new Set();

    let total = 0;
    let izi = 0;
    let iiz = 0;
    const topLinks = [];

    while (queue.length) {
      const sitemapUrl = queue.shift();
      if (visited.has(sitemapUrl)) continue;
      visited.add(sitemapUrl);

      let html = "";
      try {
        html = await fetchText(page, sitemapUrl);
      } catch (e) {
        console.log("fetch failed:", sitemapUrl, String(e.message || e));
        continue;
      }

      if (/<sitemapindex/i.test(html)) {
        const childMaps = parseSitemapIndex(html);
        for (const item of childMaps) {
          if (!visited.has(item.loc)) queue.push(item.loc);
        }
        continue;
      }

      if (!/<urlset/i.test(html)) {
        console.log("not xml urlset:", sitemapUrl);
        continue;
      }

      const urls = parseUrlSet(html);
      for (const item of urls) {
        if (!isCountableMaterialUrl(item.loc)) continue;

        const day = extractIsoDate(item.lastmodRaw);
        if (day !== today) continue;

        total += 1;

        const type = detectType(item.loc);
        if (type === "izi") izi += 1;
        if (type === "iiz") iiz += 1;

        if ((type === "izi" || type === "iiz") && topLinks.length < 20) {
          topLinks.push(item.loc);
        }
      }
    }

    return {
      date: today,
      source: "github-actions-playwright",
      total_in_range: total,
      izi_in_range: izi,
      iiz_in_range: iiz,
      filtered_total: izi + iiz,
      mode: "both",
      sitemap_count: visited.size,
      scanned_url_entries: total,
      by_day: {
        [today]: {
          total,
          izi,
          iiz
        }
      },
      top_links: topLinks
    };
  } finally {
    await context.close();
    await browser.close();
  }
}

async function pushReport(report) {
  const res = await fetch(APPS_SCRIPT_URL, {
    method: "POST",
    headers: {
      "Content-Type": "text/plain;charset=utf-8"
    },
    body: JSON.stringify({
      action: "saveReport",
      report
    })
  });

  const text = await res.text();
  console.log(text);

  let json;
  try {
    json = JSON.parse(text);
  } catch {
    throw new Error("Apps Script returned non-JSON: " + text);
  }

  if (!json.ok) {
    throw new Error("Apps Script error: " + JSON.stringify(json));
  }

  return json;
}

const report = await collectToday();
console.log("REPORT:", JSON.stringify(report, null, 2));
await pushReport(report);
console.log("DONE");
