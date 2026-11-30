// End-to-end tests: loads the extension into a real Chromium-based browser,
// serves fake Teams / Stream pages at the real Teams and SharePoint URLs (so
// the manifest's host permissions and content-script matches apply), drives
// the popup and the in-panel Export bar, and checks the files it downloads.
//
//   npm test                       bundled Chromium (headless)
//   npm run test:edge              installed Microsoft Edge (or TTE_BROWSER=msedge)
//   TTE_HEADED=1 npm test          show the browser
//   TTE_EXT_DIR=path npm test      test another build (e.g. the unzipped package)
//   TTE_ONLY="Word" npm test       run only tests whose name contains this
//   TTE_KEEP_DOWNLOADS=1 npm test  keep the exported files to look at

const path = require("path");
const fs = require("fs");
const os = require("os");
const { execFileSync } = require("child_process");
const assert = require("assert/strict");
const { chromium } = require("playwright");
const fixture = require("./fixtures/transcript.js");

const ROOT = path.resolve(__dirname, "..");
const EXT = path.resolve(process.env.TTE_EXT_DIR || path.join(ROOT, "extension"));
const FIX = path.join(__dirname, "fixtures");
const BROWSER = (process.argv.find((a) => a.startsWith("--browser=")) || "").slice(10) || process.env.TTE_BROWSER || "chromium";

const TEAMS = "https://teams.microsoft.com/v2/";
const STREAM = "https://contoso.sharepoint.com/personal/alice_contoso_com/_layouts/15/stream.aspx?uniqueId=7f3c2a10-1111-4abc-9def-000000000042";

const ROWS = fixture.makeRows();
const SPEECH = ROWS.filter((r) => r.type === "speech");

function serve(route) {
  const url = new URL(route.request().url());
  const file = (name, type = "text/html") => route.fulfill({ status: 200, contentType: type, body: fs.readFileSync(path.join(FIX, name)) });
  if (url.pathname === "/_fixtures/transcript.js") return file("transcript.js", "application/javascript");
  if (/^teams\.(microsoft\.com|cloud\.microsoft)$/.test(url.hostname)) return file("teams.html");
  if (url.hostname.endsWith(".sharepoint.com")) {
    if (/stream\.aspx$/i.test(url.pathname)) return file("stream.html");
    if (/xplatplugins\.aspx$/i.test(url.pathname)) return file("recap-frame.html");
  }
  if (url.hostname === "example.com") return route.fulfill({ status: 200, contentType: "text/html", body: "<title>Example</title><p>Not Teams</p>" });
  return route.abort();
}

async function launch() {
  const args = [`--disable-extensions-except=${EXT}`, `--load-extension=${EXT}`];
  // Branded Chrome/Edge builds ignore --load-extension unless this is turned off.
  if (BROWSER !== "chromium") args.push("--disable-features=DisableLoadExtensionCommandLineSwitch");
  const userDataDir = fs.mkdtempSync(path.join(os.tmpdir(), "tte-profile-"));
  const context = await chromium.launchPersistentContext(userDataDir, {
    channel: BROWSER,
    headless: !process.env.TTE_HEADED,
    args,
    viewport: { width: 1400, height: 900 },
  });
  // Only web traffic is faked; the extension's own chrome-extension:// files load normally.
  await context.route((url) => /^https?:$/.test(url.protocol), serve);
  let [sw] = context.serviceWorkers();
  if (!sw) sw = await context.waitForEvent("serviceworker", { timeout: 15000 });
  const extId = new URL(sw.url()).host;
  return { context, sw, extId, userDataDir };
}

const OUT = fs.mkdtempSync(path.join(os.tmpdir(), "tte-out-"));

// Record what the extension asks chrome.downloads to save (name + contents),
// then let the real download go ahead. Installed again before each export in
// case the service worker was restarted.
async function watchDownloads(sw) {
  await sw.evaluate(() => {
    if (self.__tteWatched) return;
    self.__tteWatched = true;
    self.__tteDownloads = [];
    const real = chrome.downloads.download.bind(chrome.downloads);
    chrome.downloads.download = async (opts) => {
      const id = await real(opts);
      self.__tteDownloads.push({ id, filename: opts.filename, url: opts.url });
      return id;
    };
  });
}

// The newest download: the file name the extension chose, its contents, and
// confirmation from chrome.downloads that the browser finished saving it.
async function latestDownload(sw) {
  for (let i = 0; i < 100; i++) {
    const d = await sw.evaluate(async () => {
      const last = self.__tteDownloads.at(-1);
      if (!last) return null;
      const [item] = await chrome.downloads.search({ id: last.id });
      return { ...last, state: item?.state, error: item?.error };
    });
    if (d?.state === "interrupted") throw new Error(`Download interrupted: ${d.error}`);
    if (d?.state === "complete") {
      const m = d.url.match(/^data:[^,]*?(;base64)?,(.*)$/s);
      const buf = m[1] ? Buffer.from(m[2], "base64") : Buffer.from(decodeURIComponent(m[2]));
      const file = path.join(OUT, d.filename);
      fs.writeFileSync(file, buf);
      await sw.evaluate(() => (self.__tteDownloads.length = 0));
      return { name: d.filename, file, text: buf.toString("utf8") };
    }
    await new Promise((r) => setTimeout(r, 200));
  }
  throw new Error("No download appeared");
}

// Use the real popup page. A test can't click the toolbar button, so the popup
// is opened as a page and told which tab is "active" (the Teams tab), which
// is what chrome.tabs.query returns when the real popup opens over Teams.
async function exportFromPopup(env, targetPage, format, contents) {
  const popup = await env.context.newPage();
  if (process.env.TTE_DEBUG) {
    popup.on("console", (m) => console.log("    [popup]", m.text()));
    popup.on("pageerror", (e) => console.log("    [popup error]", e.message));
    popup.on("framenavigated", (f) => console.log("    [popup nav]", f.url()));
  }
  await popup.goto(`chrome-extension://${env.extId}/popup.html`);
  await popup.evaluate(async (url) => {
    const tab = (await chrome.tabs.query({})).find((t) => t.url === url);
    chrome.tabs.query = async () => [tab];
  }, targetPage.url());
  await popup.selectOption("#contents", contents);
  await targetPage.bringToFront(); // the real popup sits over the Teams tab, which stays in front
  await watchDownloads(env.sw);
  await popup.evaluate((id) => document.getElementById(id).click(), format === "docx" ? "docx" : "md");
  await popup.waitForFunction(() => document.getElementById("md").disabled, null, { timeout: 5000 }).catch(() => {});
  await popup.waitForFunction(() => !document.getElementById("md").disabled, null, { timeout: 120000 });
  const status = await popup.textContent("#status");
  const isError = await popup.evaluate(() => document.getElementById("status").classList.contains("error"));
  await popup.close();
  return { status, isError };
}

function checkTranscriptBody(md) {
  let missing = SPEECH.filter((r) => !md.includes(r.text));
  assert.equal(missing.length, 0, `${missing.length} transcript lines missing, e.g. ${missing[0]?.text}`);
  assert.ok(md.includes("_MEL Boardroom 4.14 started transcription_"), "transcription event line");
  // Consecutive lines from one speaker are merged under one heading.
  const headings = (md.match(/^\*\*[^*]+\*\* · \d+:\d{2}/gm) || []).length;
  const turns = SPEECH.filter((r, i) => i === 0 || SPEECH[i - 1].speaker !== r.speaker).length;
  assert.equal(headings, turns, "one speaker heading per turn");
}

function docxText(file) {
  return execFileSync("python3", ["-I", path.join(__dirname, "check_docx.py"), file], { encoding: "utf8" });
}

const tests = [];
const test = (name, fn) => tests.push({ name, fn });

test("extension loads (manifest, service worker, popup)", async (env) => {
  const manifest = await env.sw.evaluate(() => chrome.runtime.getManifest());
  assert.equal(manifest.manifest_version, 3);
  const page = await env.context.newPage();
  await page.goto(`chrome-extension://${env.extId}/popup.html`);
  assert.equal(await page.textContent("h1"), "Export meeting transcript");
  await page.close();
});

test("Teams popup → Markdown, summary + transcript (via Stream page)", async (env) => {
  const teams = await env.context.newPage();
  await teams.goto(TEAMS);
  await teams.waitForTimeout(800);
  const pagesBefore = env.context.pages().length;
  const r = await exportFromPopup(env, teams, "md", "both");
  assert.ok(!r.isError, `popup reported: ${r.status}`);
  assert.match(r.status, /Saved to Downloads:\nWeekly Delivery Sync - 2026-10-30 - Transcript\.md/);
  const dl = await latestDownload(env.sw);
  assert.equal(dl.name, "Weekly Delivery Sync - 2026-10-30 - Transcript.md");
  const md = dl.text;

  assert.ok(md.startsWith("# Weekly Delivery Sync\n"), "title");
  assert.ok(md.includes("**Date:** 30 October 2026 14:30 - 16:00"), "date from recap");
  // Durations use a non-breaking space ("1h 31m") so table cells don't wrap.
  assert.ok(md.includes("| **Meeting length** | 1h 31m |"), "meeting length from chat");
  assert.ok(md.includes("12 people, including external people"), "participant count");
  assert.ok(md.includes("| **Speakers** | 5 (of 12 people in the meeting chat) |"), "speaker count");
  assert.ok(md.includes("Talk time comes from the Teams speaker timeline.\n") || md.includes("_Talk time comes from the Teams speaker timeline._"), "talk time from timeline for every speaker (Ian Ah Po matched to Ian Po)");
  assert.ok(!/\| ~/.test(md), "no estimated talk times");
  for (const name of fixture.SPEAKERS) assert.ok(md.includes(`| ${name} |`), `speaker row ${name}`);
  assert.ok(md.includes("### Topics (from Copilot)") && md.includes("| 4 | Next steps |"), "topics table");
  assert.ok(md.includes("- **Delivery status:** The team is on track for the November release. (12:04)"), "Copilot note");
  assert.ok(md.includes("  - Two features moved to the next sprint."), "Copilot sub-note (expanded)");
  assert.ok(md.includes("- [ ] Alice to confirm vendor API limits"), "Copilot task");
  assert.ok(!md.includes("**Warning:**"), "no incomplete-transcript warning");
  assert.ok(md.includes("## Transcript"), "transcript section");
  checkTranscriptBody(md);

  // The Stream tab was opened and closed again; Teams is back in front with its tabs restored.
  await teams.waitForTimeout(300);
  assert.equal(env.context.pages().filter((p) => p.url().includes("stream.aspx")).length, 0, "Stream tab closed");
  assert.ok(env.context.pages().length <= pagesBefore + 1);
  const state = await teams.evaluate(() => ({ ...window.__fixtureState }));
  assert.equal(state.left, "Chapters", "left recap tab restored");
  // The right panel is left on Transcript: the extension opens it to find the
  // recording before it notes which tabs to restore (same as the Chrome build).
  // Its temporary switch to AI summary is undone.
  assert.equal(state.right, "Transcript", "right recap tab back on Transcript, not AI summary");
  await teams.close();
});

test("Teams popup → Word, summary only", async (env) => {
  const teams = await env.context.newPage();
  await teams.goto(TEAMS);
  await teams.waitForTimeout(800);
  const r = await exportFromPopup(env, teams, "docx", "summary");
  assert.ok(!r.isError, `popup reported: ${r.status}`);
  assert.match(r.status, /Weekly Delivery Sync - 2026-10-30 - Summary\.docx/);
  const dl = await latestDownload(env.sw);
  const text = docxText(dl.file);
  for (const s of ["Weekly Delivery Sync", "Meeting summary", "Who spoke", "Highlights", "Topics (from Copilot)", "Meeting notes (from Copilot)", "Follow-up tasks (from Copilot)", "Priya Raman"]) {
    assert.ok(text.includes(s), `docx contains "${s}"`);
  }
  assert.ok(!text.includes(SPEECH[10].text), "summary only: no transcript lines");
  await teams.close();
});

test("Teams popup → Word, summary + transcript", async (env) => {
  const teams = await env.context.newPage();
  await teams.goto(TEAMS);
  await teams.waitForTimeout(800);
  const r = await exportFromPopup(env, teams, "docx", "both");
  assert.ok(!r.isError, `popup reported: ${r.status}`);
  const dl = await latestDownload(env.sw);
  const text = docxText(dl.file);
  const missing = SPEECH.filter((s) => !text.includes(s.text));
  assert.equal(missing.length, 0, `${missing.length} transcript lines missing from the Word file`);
  await teams.close();
});

test("Teams (narrow window, no Stream link) → falls back to the recap's transcript frame", async (env) => {
  const teams = await env.context.newPage();
  await teams.goto(TEAMS + "?narrow=1&nostream=1");
  await teams.waitForTimeout(800);
  const r = await exportFromPopup(env, teams, "md", "transcript");
  assert.ok(!r.isError, `popup reported: ${r.status}`);
  assert.match(r.status, /Weekly Delivery Sync - \d{4}-\d{2}-\d{2} - Transcript\.md/);
  const md = (await latestDownload(env.sw)).text;
  assert.ok(!md.includes("## Meeting summary"), "transcript only: no summary");
  checkTranscriptBody(md);
  await teams.close();
});

test("Stream page → in-panel Export bar, Markdown", async (env) => {
  const page = await env.context.newPage();
  await page.goto(STREAM);
  await page.click("#transcriptButton");
  await page.waitForSelector("#OneTranscript .tte-bar", { timeout: 10000 });
  await watchDownloads(env.sw);
  await page.click(".tte-bar button:text('Markdown')");
  await page.waitForFunction(() => /^Saved|rror|failed/i.test(document.querySelector(".tte-bar span:last-child")?.textContent || ""), null, { timeout: 60000 });
  const status = await page.textContent(".tte-bar span:last-child");
  assert.equal(status, `Saved ${SPEECH.length} entries`);
  const dl = await latestDownload(env.sw);
  assert.equal(dl.name, "Weekly Delivery Sync - 2026-10-30 - Transcript.md");
  const md = dl.text;
  assert.ok(md.includes("## Meeting summary"), "summary from transcript figures");
  checkTranscriptBody(md);
  await page.close();
});

test("Popup on a non-Teams page shows a clear error", async (env) => {
  const page = await env.context.newPage();
  await page.goto("https://example.com/");
  const r = await exportFromPopup(env, page, "md", "both");
  assert.ok(r.isError);
  assert.equal(r.status, "Open the Teams meeting (or its recording in Stream) first.");
  await page.close();
});

test("Teams meeting with no recap shows a clear error", async (env) => {
  const page = await env.context.newPage();
  await page.goto(TEAMS + "?norecap=1");
  await page.waitForTimeout(500);
  const r = await exportFromPopup(env, page, "md", "both");
  assert.ok(r.isError);
  assert.match(r.status, /No transcript found here/);
  await page.close();
});

(async () => {
  console.log(`Extension: ${EXT}\nBrowser:   ${BROWSER}`);
  const env = await launch();
  console.log(`Version:   ${env.context.browser()?.version() ?? (await env.sw.evaluate(() => navigator.userAgent))}\n`);
  let failed = 0;
  const selected = tests.filter((t) => !process.env.TTE_ONLY || t.name.includes(process.env.TTE_ONLY));
  for (const t of selected) {
    const start = Date.now();
    try {
      await t.fn(env);
      console.log(`  ✓ ${t.name} (${((Date.now() - start) / 1000).toFixed(1)}s)`);
    } catch (e) {
      failed++;
      console.log(`  ✗ ${t.name}\n      ${e.message.split("\n").join("\n      ")}`);
    }
  }
  await env.context.close();
  fs.rmSync(env.userDataDir, { recursive: true, force: true });
  if (process.env.TTE_KEEP_DOWNLOADS) console.log(`Downloads kept in ${OUT}`);
  else fs.rmSync(OUT, { recursive: true, force: true });
  console.log(`\n${selected.length - failed} passed, ${failed} failed`);
  process.exit(failed ? 1 : 0);
})().catch((e) => {
  console.error(e);
  process.exit(1);
});
