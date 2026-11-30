// Test fixture: a fake meeting transcript rendered the way Teams/Stream render
// it — a virtualised list where only the rows near the viewport exist in the
// DOM. Loaded by the fixture pages in the browser, and by the test runner in
// Node (to know what the export should contain).
(function (g) {
  const SPEAKERS = ["Alice Nguyen", "Ian Ah Po", "Priya Raman", "Tom O'Brien", "Sam Lee"];
  const ROWS = 320;

  // Deterministic pseudo-random sequence so every run gets the same meeting.
  function rng(seed) {
    let s = seed;
    return () => (s = (s * 1103515245 + 12345) % 2147483648) / 2147483648;
  }

  function spoken(sec) {
    const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = sec % 60;
    const parts = [];
    if (h) parts.push(`${h} hour${h === 1 ? "" : "s"}`);
    if (m) parts.push(`${m} minute${m === 1 ? "" : "s"}`);
    if (s || !parts.length) parts.push(`${s} second${s === 1 ? "" : "s"}`);
    return parts.join(" ");
  }

  function clock(sec) {
    const h = Math.floor(sec / 3600), m = Math.floor((sec % 3600) / 60), s = String(sec % 60).padStart(2, "0");
    return h ? `${h}:${String(m).padStart(2, "0")}:${s}` : `${m}:${s}`;
  }

  function makeRows() {
    const r = rng(42);
    const rows = [{ type: "event", speaker: "MEL Boardroom 4.14", text: "started transcription" }];
    let t = 4;
    let who = 0;
    for (let i = 1; i < ROWS; i++) {
      if (r() < 0.45) who = Math.floor(r() * SPEAKERS.length);
      const q = r() < 0.15;
      const words = 6 + Math.floor(r() * 30);
      const text = `Line ${i} from ${SPEAKERS[who].split(" ")[0]}: ` + Array.from({ length: words }, (_, k) => `word${(i * 7 + k) % 97}`).join(" ") + (q ? " right?" : ".");
      rows.push({ type: "speech", speaker: SPEAKERS[who], seconds: t, text });
      t += 8 + Math.floor(r() * 14);
    }
    return rows;
  }

  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);

  function rowHtml(row, i, top, height) {
    const style = `position:absolute;left:0;right:0;top:${top}px;height:${height}px;overflow:hidden;`;
    if (row.type === "event") {
      return `<div id="listItem-${i}" role="listitem" style="${style}"><div class="eventText-f3k2"><span class="eventSpeakerName-a91c">${esc(row.speaker)}</span> ${esc(row.text)}</div></div>`;
    }
    return (
      `<div id="listItem-${i}" role="listitem" style="${style}">` +
      `<div id="entry-${i}" aria-label="${esc(row.speaker)} ${spoken(row.seconds)}">` +
      `<span class="itemDisplayName-77ab">${esc(row.speaker)}</span> <span id="Header-timestamp-${i}">${clock(row.seconds)}</span>` +
      `<div id="sub-entry-${i}">${esc(row.text)}</div></div></div>`
    );
  }

  // Render into `host`. Only rows within `overscan` of the viewport are in the DOM.
  function renderTranscript(host, { rowHeight = 64, overscan = 6, height = 420 } = {}) {
    const rows = makeRows();
    const root = document.createElement("div");
    root.id = "OneTranscript";
    const scroller = document.createElement("div");
    scroller.className = "ms-FocusZone";
    scroller.style.cssText = `height:${height}px;overflow-y:auto;position:relative;`;
    const spacer = document.createElement("div");
    spacer.style.cssText = `position:relative;height:${rows.length * rowHeight}px;`;
    scroller.append(spacer);
    root.append(scroller);
    host.append(root);
    const render = () => {
      const first = Math.max(0, Math.floor(scroller.scrollTop / rowHeight) - overscan);
      const last = Math.min(rows.length - 1, Math.ceil((scroller.scrollTop + scroller.clientHeight) / rowHeight) + overscan);
      let html = "";
      for (let i = first; i <= last; i++) html += rowHtml(rows[i], i, i * rowHeight, rowHeight);
      spacer.innerHTML = html;
    };
    scroller.addEventListener("scroll", render);
    render();
    return root;
  }

  const api = { SPEAKERS, makeRows, renderTranscript, spoken, clock };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else g.TTEFixture = api;
})(typeof globalThis !== "undefined" ? globalThis : this);
