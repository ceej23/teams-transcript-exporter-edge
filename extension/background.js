// The export runs in steps across frames and tabs:
//   1. Read the transcript. From Teams, open the recording's Stream page in a
//      tab next to it and read it there (the recap's embedded panel doesn't
//      scroll reliably), then close that tab. Otherwise, or if that fails, read
//      the transcript panel in this tab, opening Recap/Transcript if needed.
//   2. The tab's top frame reads the recap (switching its tabs as needed),
//      builds the file and downloads it.

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const progress = (text) => chrome.runtime.sendMessage({ type: "tte:progress", text }).catch(() => {});

async function probeFrames(tabId) {
  const results = await chrome.scripting.executeScript({
    target: { tabId, allFrames: true },
    func: () => globalThis.__tte?.probe?.() ?? null,
  });
  return results.filter((r) => r.result);
}

async function findTranscriptFrame(tabId) {
  let frames = await probeFrames(tabId);
  let ready = frames.find((r) => r.result.hasRoot);
  if (ready) return ready.frameId;

  const top = frames.find((r) => r.frameId === 0);
  if (!top?.result.hasTab) throw new Error("No transcript found here. Open the meeting in Teams (or its recording in Stream) first.");

  progress("Opening the Transcript tab…");
  const opened = await chrome.tabs.sendMessage(tabId, { type: "tte:openTranscript" }, { frameId: 0 });
  if (!opened?.ok) throw new Error("Couldn't open the Transcript tab. Open it manually and try again.");
  for (let i = 0; i < 50; i++) {
    await sleep(300);
    frames = await probeFrames(tabId);
    ready = frames.find((r) => r.result.hasRoot);
    if (ready) return ready.frameId;
  }
  throw new Error("The transcript didn't load. This meeting may not have one.");
}

async function scrapeInTab(tabId) {
  const frameId = await findTranscriptFrame(tabId);
  const scraped = await chrome.tabs.sendMessage(tabId, { type: "tte:scrape" }, { frameId });
  if (!scraped?.ok) throw new Error(scraped?.error || "Couldn't read the transcript.");
  return scraped.items;
}

// Teams only: read the transcript from the recording's Stream page. The tab is
// opened in front (background tabs throttle the scrolling) and closed after.
async function scrapeViaStream(teamsTabId) {
  progress("Finding the recording…");
  const res = await chrome.tabs.sendMessage(teamsTabId, { type: "tte:streamUrl" }, { frameId: 0 });
  if (!res?.url) return null;
  const teamsTab = await chrome.tabs.get(teamsTabId);
  const tab = await chrome.tabs.create({ url: res.url, active: true, index: teamsTab.index + 1, openerTabId: teamsTabId });
  try {
    let ready = false;
    for (let i = 0; i < 60 && !ready; i++) {
      await sleep(500);
      try {
        const [r] = await chrome.scripting.executeScript({ target: { tabId: tab.id }, func: () => globalThis.__tte?.probe?.() ?? null });
        ready = !!(r?.result && (r.result.hasRoot || r.result.hasTab));
      } catch {}
    }
    if (!ready) return null;
    const scraped = await chrome.tabs.sendMessage(tab.id, { type: "tte:scrape" }, { frameId: 0 });
    return scraped?.ok ? scraped.items : null;
  } finally {
    await chrome.tabs.remove(tab.id).catch(() => {});
    await chrome.tabs.update(teamsTabId, { active: true }).catch(() => {});
  }
}

async function runExport(tabId, format, contents) {
  const frames = await probeFrames(tabId);
  if (!frames.length) throw new Error("Reload the Teams page once so the extension can attach, then try again.");
  const top = frames.find((r) => r.frameId === 0)?.result;
  let items = null;
  if (top?.isTeams) {
    items = await scrapeViaStream(tabId).catch((e) => {
      console.warn("[TTE] Stream read failed, falling back to the recap panel", e);
      return null;
    });
  }
  if (!items) items = await scrapeInTab(tabId);
  return finishInTop(tabId, items, format, contents);
}

async function finishInTop(tabId, items, format, contents) {
  progress(contents === "transcript" ? "Saving…" : "Reading the recap's speakers, topics and notes…");
  const res = await chrome.tabs.sendMessage(tabId, { type: "tte:finish", items, format, contents }, { frameId: 0 });
  if (!res?.ok) throw new Error(res?.error || "Export failed.");
  return res;
}

// The popup closes when the Stream tab takes focus, so keep the outcome for it
// and reopen it once the export is done.
async function rememberResult(result) {
  await chrome.storage.session.set({ lastResult: { ...result, at: Date.now() } }).catch(() => {});
  chrome.action.openPopup?.().catch(() => {});
}

chrome.runtime.onMessage.addListener((msg, sender, sendResponse) => {
  // From the popup (tabId given) or the in-panel Export bar (sender's tab).
  if (msg?.type === "tte:run") {
    const tabId = msg.tabId ?? sender.tab?.id;
    runExport(tabId, msg.format, msg.contents)
      .then((r) => ({ ok: true, ...r }))
      .catch((e) => ({ ok: false, error: e.message }))
      .then((result) => {
        sendResponse(result);
        rememberResult(result);
      });
    return true;
  }

  // From the in-panel Export bar on a Stream page: it has already read the transcript.
  if (msg?.type === "tte:finishInTop") {
    finishInTop(sender.tab.id, msg.items, msg.format, msg.contents)
      .then((r) => sendResponse({ ok: true, ...r }))
      .catch((e) => sendResponse({ ok: false, error: e.message }));
    return true;
  }

  if (msg?.type === "tte:download") {
    chrome.downloads
      .download({ url: msg.url, filename: msg.filename, saveAs: false, conflictAction: "uniquify" })
      .then(() => sendResponse({ ok: true }))
      .catch((e) => sendResponse({ ok: false, error: e.message }));
    return true;
  }
});
