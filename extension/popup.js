const statusEl = document.getElementById("status");
const buttons = [...document.querySelectorAll("button")];
const contentsSelect = document.getElementById("contents");

try {
  const saved = localStorage.getItem("tte:contents");
  if (saved) contentsSelect.value = saved;
} catch {}
contentsSelect.addEventListener("change", () => {
  try {
    localStorage.setItem("tte:contents", contentsSelect.value);
  } catch {}
});

function setStatus(text, isError = false) {
  statusEl.textContent = text;
  statusEl.classList.toggle("error", isError);
}

let running = false;
chrome.runtime.onMessage.addListener((msg) => {
  if (running && msg?.type === "tte:progress") setStatus(msg.text);
});

function showResult(res) {
  if (!res?.ok) return setStatus(res?.error || "Export failed.", true);
  setStatus(`Saved to Downloads:\n${res.filename}` + (res.warning ? `\n\n${res.warning}` : ""), !!res.warning);
}

// From Teams the export opens the recording in a tab for a moment, which
// closes this popup; the background reopens it and leaves the outcome here.
chrome.storage.session.get("lastResult").then(({ lastResult }) => {
  if (lastResult && Date.now() - lastResult.at < 120000) {
    showResult(lastResult);
    chrome.storage.session.remove("lastResult");
  }
}).catch(() => {});

// The background script opens Recap/Transcript as needed, reads the transcript,
// then has the Teams page read the recap and save the file.
async function run(format) {
  buttons.forEach((b) => (b.disabled = true));
  running = true;
  try {
    const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
    if (!tab || !/^https:\/\/(teams\.(cloud\.)?microsoft(\.com)?|[^/]+\.sharepoint\.com)\//.test(tab.url || "")) {
      throw new Error("Open the Teams meeting (or its recording in Stream) first.");
    }
    setStatus("Finding the transcript…");
    const res = await chrome.runtime.sendMessage({ type: "tte:run", tabId: tab.id, format, contents: contentsSelect.value });
    chrome.storage.session.remove("lastResult").catch(() => {});
    showResult(res);
  } catch (e) {
    setStatus(e.message, true);
  } finally {
    running = false;
    buttons.forEach((b) => (b.disabled = false));
  }
}

document.getElementById("md").addEventListener("click", () => run("md"));
document.getElementById("docx").addEventListener("click", () => run("docx"));
