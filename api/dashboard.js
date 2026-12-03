// Creator Command Center: live data for /dashboard.
// Runs on Vercel as a server function, so the API keys never reach the browser.
// Needs three Environment Variables in the Vercel project:
//   WINDSOR_API_KEY  Windsor.ai API key (Facebook Pages + YouTube)
//   NOTION_TOKEN     Notion internal integration secret (the three task calendars)
//   DASHBOARD_PIN    the PIN people type to open the dashboard
"use strict";
const crypto = require("crypto");

const WINDSOR = "https://connectors.windsor.ai";
const NOTION = "https://api.notion.com/v1";
const NOTION_VERSION = "2025-09-03";
const CALENDARS = {
  ghibli: "82872649-6d33-4042-abb5-10fa59c3b9ed", // Daily Content Calendar - Ghibli Cooking (Regina)
  ruben: "c9c53df0-4dfa-4abb-9a43-668de0f6a91a",  // Daily Content Calendar - Ruben
  one: "fe34fcce-253c-4e3e-bc26-2542524f9e17"     // Daily Content Calendar - The One Minute
};
// Windsor account numbers of the newer YouTube channels (Cozy Little World, The One Minute, Ikaw?).
const NEW_YT_ACCOUNTS = "87081,87083,87089";
const OLD_YT_CHANNELS = ["Robin Diaries"];
const CACHE_MS = 2 * 60 * 1000;      // reuse a result for 2 minutes
const FORCE_MIN_MS = 30 * 1000;      // "Refresh now" can force a new pull every 30 seconds at most
const TIMEOUT_MS = 25 * 1000;

let cache = null;      // { at, body }
let inflight = null;   // Promise of the pull that is running

const manilaToday = () => new Intl.DateTimeFormat("en-CA", { timeZone: "Asia/Manila", year: "numeric", month: "2-digit", day: "2-digit" }).format(new Date());
const sleep = ms => new Promise(r => setTimeout(r, ms));
const fail = (code, message, source) => Object.assign(new Error(message), { code, source });
const plainError = e => ({ code: (e && e.code) || "error", source: (e && e.source) || "", message: String((e && e.message) || "Unknown error").slice(0, 300) });

function sameSecret(a, b) {
  const h = s => crypto.createHash("sha256").update(String(s)).digest();
  return crypto.timingSafeEqual(h(a), h(b));
}

/* ---------- Windsor.ai ---------- */
async function windsor(connector, fields, preset, extra) {
  const key = process.env.WINDSOR_API_KEY;
  if (!key) throw fail("missing_key", "WINDSOR_API_KEY is not set in Vercel.", "Windsor.ai");
  const u = new URL(`${WINDSOR}/${connector}`);
  u.searchParams.set("api_key", key);
  u.searchParams.set("fields", fields.join(","));
  u.searchParams.set("date_preset", preset);
  Object.entries(extra || {}).forEach(([k, v]) => u.searchParams.set(k, v));
  let r;
  try { r = await fetch(u, { signal: AbortSignal.timeout(TIMEOUT_MS), headers: { accept: "application/json" } }); }
  catch (e) { throw fail("unreachable", `Could not reach Windsor.ai (${e.name === "TimeoutError" ? "timed out" : "network error"}).`, "Windsor.ai"); }
  const text = await r.text();
  let body = null; try { body = JSON.parse(text); } catch (e) { /* not JSON */ }
  const errMsg = body && body.error ? (typeof body.error === "string" ? body.error : body.error.message || body.error.code) : "";
  if (r.status === 401 || r.status === 403 || /not authori[sz]ed|invalid api key/i.test(errMsg))
    throw fail("auth", "Windsor.ai did not accept the API key. Check WINDSOR_API_KEY in Vercel.", "Windsor.ai");
  if (r.status === 429) throw fail("rate_limited", "Windsor.ai rate limit reached. It will work again shortly.", "Windsor.ai");
  if (!r.ok || errMsg) throw fail("upstream", `Windsor.ai error (${r.status}${errMsg ? ": " + errMsg : ""}).`, "Windsor.ai");
  if (Array.isArray(body)) return body;
  if (body && Array.isArray(body.data)) return body.data;
  throw fail("upstream", "Windsor.ai sent an answer this page does not understand.", "Windsor.ai");
}
const FB = (fields, preset) => windsor("facebook_organic", fields, preset);
const YT = (fields, preset, extra) => windsor("youtube", fields, preset, extra);

/* ---------- Notion ---------- */
const textOf = p => (p && (p.title || p.rich_text) || []).map(t => t.plain_text || "").join("");
async function notionRows(dataSourceId) {
  const token = process.env.NOTION_TOKEN;
  if (!token) throw fail("missing_key", "NOTION_TOKEN is not set in Vercel.", "Notion");
  const out = []; let cursor;
  for (let page = 0; page < 10; page++) {
    let r;
    try {
      r = await fetch(`${NOTION}/data_sources/${dataSourceId}/query`, {
        method: "POST", signal: AbortSignal.timeout(TIMEOUT_MS),
        headers: { Authorization: `Bearer ${token}`, "Notion-Version": NOTION_VERSION, "Content-Type": "application/json" },
        body: JSON.stringify(Object.assign({ page_size: 100, sorts: [{ property: "Date", direction: "ascending" }] }, cursor ? { start_cursor: cursor } : {}))
      });
    } catch (e) { throw fail("unreachable", `Could not reach Notion (${e.name === "TimeoutError" ? "timed out" : "network error"}).`, "Notion"); }
    const body = await r.json().catch(() => null);
    if (r.status === 401) throw fail("auth", "Notion did not accept the token. Check NOTION_TOKEN in Vercel.", "Notion");
    if (r.status === 404) throw fail("not_shared", "A task calendar is not shared with your Notion integration. In Notion, open each calendar, then ••• → Connections → add the integration.", "Notion");
    if (r.status === 429) throw fail("rate_limited", "Notion is busy. It will work again shortly.", "Notion");
    if (!r.ok || !body) throw fail("upstream", `Notion error (${r.status}${body && body.message ? ": " + body.message : ""}).`, "Notion");
    for (const pg of body.results || []) {
      const p = pg.properties || {};
      const pick = name => p[name];
      const sel = x => x ? ((x.select && x.select.name) || (x.status && x.status.name) || null) : null;
      out.push({
        Task: textOf(pick("Task")),
        d: pick("Date") && pick("Date").date ? pick("Date").date.start : null,
        who: sel(pick("Assigned To")),
        Status: sel(pick("Status")),
        link: pick("Video Link") ? pick("Video Link").url : null,
        Views: pick("Views") && typeof pick("Views").number === "number" ? pick("Views").number : null,
        parent: pick("Parent item") && Array.isArray(pick("Parent item").relation) && pick("Parent item").relation.length ? "yes" : null
      });
    }
    if (!body.has_more) break;
    cursor = body.next_cursor;
  }
  return out;
}

/* ---------- one full pull ---------- */
async function pull() {
  const today = manilaToday();
  const settle = async (obj) => {
    const keys = Object.keys(obj), res = await Promise.allSettled(keys.map(k => obj[k]));
    const ok = {}, errs = [];
    keys.forEach((k, i) => res[i].status === "fulfilled" ? (ok[k] = res[i].value) : errs.push(res[i].reason));
    return { ok, err: errs[0] || null };
  };
  const ytVideos = YT(["account_name", "video_title", "video_view_count", "published_at", "videourl"], "last_30dT", { select_accounts: NEW_YT_ACCOUNTS })
    .catch(() => YT(["account_name", "video_title", "video_view_count", "published_at", "videourl"], "last_30dT")
      .then(rows => rows.filter(r => !OLD_YT_CHANNELS.includes(r.account_name))));

  const [social, top, ed] = await Promise.all([
    settle({
      fbNow: FB(["account_name", "page_follows"], "last_3dT"),
      fbDaily: FB(["date", "account_name", "page_follows_daily", "page_video_views", "page_impressions", "page_post_engagements"], "last_15dT"),
      ytTot: YT(["account_name", "channel_id", "subscriber_count", "view_count", "video_count"], "last_30dT"),
      ytDaily: YT(["date", "account_name", "views"], "last_15dT"),
      ytSubs: YT(["date", "account_name", "subscribers_gained_channel", "subscribers_lost_channel"], "last_15dT").catch(() => [])
    }),
    settle({
      reels: FB(["account_name", "reels_description", "blue_reels_play_count", "reels_permalink_url"], "last_30dT"),
      ytVids: ytVideos
    }),
    settle({ gh: notionRows(CALENDARS.ghibli), ru: notionRows(CALENDARS.ruben), on: notionRows(CALENDARS.one) })
  ]);
  return {
    at: Date.now(), today,
    social: social.err ? null : social.ok, socialError: social.err ? plainError(social.err) : null,
    top: top.err ? null : top.ok, topError: top.err ? plainError(top.err) : null,
    ed: ed.err ? null : ed.ok, edError: ed.err ? plainError(ed.err) : null
  };
}

/* ---------- handler ---------- */
module.exports = async function handler(req, res) {
  const send = (status, body) => {
    res.statusCode = status;
    res.setHeader("Content-Type", "application/json; charset=utf-8");
    res.setHeader("Cache-Control", "private, no-store");
    res.setHeader("X-Robots-Tag", "noindex");
    res.end(JSON.stringify(body));
  };
  if (req.method !== "GET") return send(405, { error: "method", message: "Use GET." });

  const pin = process.env.DASHBOARD_PIN;
  if (!pin) return send(503, { error: "setup", message: "DASHBOARD_PIN is not set in Vercel yet, so the dashboard stays locked." });
  const given = req.headers["x-dashboard-pin"] || "";
  if (!given || !sameSecret(given, pin)) { await sleep(900); return send(401, { error: "pin", message: given ? "Wrong PIN." : "PIN needed." }); }

  const url = new URL(req.url, "http://x");
  const force = url.searchParams.get("fresh") === "1";
  const age = cache ? Date.now() - cache.at : Infinity;
  if (cache && (age < (force ? FORCE_MIN_MS : CACHE_MS))) return send(200, Object.assign({ cached: true }, cache.body));

  try {
    if (!inflight) inflight = pull().finally(() => { inflight = null; });
    const body = await inflight;
    if (body.social || body.ed) cache = { at: body.at, body };
    return send(200, body);
  } catch (e) {
    return send(500, { error: "server", message: plainError(e).message });
  }
};
