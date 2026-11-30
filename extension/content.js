// Runs in every frame on Teams and SharePoint.
// - The transcript list lives in a SharePoint frame (the Stream page, or the
//   recap iframe embedded in Teams). That frame does the scraping and export.
// - The Teams top frame owns the recap UI (speaker timeline, topics, Copilot
//   notes, participant count) and answers requests for those "insights".
(() => {
  if (globalThis.__tte) return;

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const TIME_PART = /\s+(\d+) (hours?|minutes?|seconds?)$/;
  const isTeams = /teams\.(cloud\.)?microsoft/.test(location.hostname);
  const isSharePoint = /sharepoint\.com$/.test(location.hostname);

  const getRoot = () => document.getElementById("OneTranscript");

  const textOf = (el) => (el?.innerText || el?.textContent || "").trim();

  function isVisible(el) {
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }

  // Teams pills render their label twice (one copy hidden for bold sizing),
  // so "Transcript" can read back as "TranscriptTranscript". Stream's buttons
  // also carry an icon-font glyph (private-use character) in their text.
  function hasLabel(el, label) {
    const t = textOf(el).replace(/[\s-]+/g, "");
    const l = label.replace(/\s+/g, "");
    return t === l || t === l + l || el.getAttribute("aria-label") === label;
  }

  function findClickable(label, scope = document) {
    return [...scope.querySelectorAll('button, [role="tab"], [role="menuitem"], [role="menuitemradio"], [role="option"]')].find(
      (el) => isVisible(el) && hasLabel(el, label)
    );
  }

  // "+3" style overflow button that hides extra recap tabs.
  function findOverflowButton(scope = document) {
    return [...scope.querySelectorAll("button")].find((el) => isVisible(el) && /^\+\d+$/.test(textOf(el)));
  }

  async function waitFor(fn, timeout = 8000) {
    const end = Date.now() + timeout;
    while (Date.now() < end) {
      const v = fn();
      if (v) return v;
      await sleep(200);
    }
    return null;
  }

  // Click a tab by label, looking behind the "+N" overflow menu if needed.
  async function clickTab(label, scope = document) {
    let tab = findClickable(label, scope);
    if (!tab) {
      const more = findOverflowButton(scope);
      if (!more) return false;
      more.click();
      tab = await waitFor(() => findClickable(label), 2000);
    }
    if (!tab) return false;
    tab.click();
    return true;
  }

  const transcriptReady = () => {
    const r = getRoot();
    return r && r.querySelector('[id^="listItem-"]') ? r : null;
  };

  async function openTranscriptPanel() {
    let root = transcriptReady();
    if (root) return root;
    if (!(await clickTab("Transcript"))) {
      throw new Error("Couldn't find the Transcript tab. Open it manually and try again.");
    }
    root = await waitFor(transcriptReady, 10000);
    if (!root) throw new Error("The transcript didn't load. Open the Transcript tab and try again.");
    return root;
  }

  function findScroller(root) {
    // Which element scrolls differs by host: on the Stream page it's a focus
    // zone inside the panel; in the Teams recap iframe it can be the frame's
    // own document. A candidate must be a real scroll container (overflow
    // auto/scroll; overflow:hidden boxes can be nudged from code but the list
    // doesn't react) and scrolling it must actually move the rows.
    const probe = root.querySelector('[id^="listItem-"]');
    if (!probe) return null;
    const candidates = [];
    for (let el = probe.parentElement; el; el = el.parentElement) {
      if (el.scrollHeight > el.clientHeight + 5 && /(auto|scroll|overlay)/.test(getComputedStyle(el).overflowY)) candidates.push(el);
    }
    const page = document.scrollingElement || document.documentElement;
    if (!candidates.includes(page)) candidates.push(page);
    for (const el of candidates) {
      const before = el.scrollTop;
      const top = probe.getBoundingClientRect().top;
      el.scrollTop = before + 40;
      const moved = el.scrollTop !== before && probe.getBoundingClientRect().top !== top;
      el.scrollTop = before;
      if (moved) return el;
    }
    return null;
  }

  // aria-label looks like "Jonathan Gomez 1 hour 2 minutes 3 seconds"; any unit
  // can be missing ("Ian Ah Po 44 minutes"), so peel units off the end.
  function splitSpeakerAndTime(aria) {
    let rest = aria.trim();
    let seconds = null;
    const mult = { h: 3600, m: 60, s: 1 };
    for (let m; (m = rest.match(TIME_PART)); rest = rest.slice(0, m.index)) {
      seconds = (seconds || 0) + +m[1] * mult[m[2][0]];
    }
    return { speaker: rest.trim(), seconds };
  }

  // "1 hour 9 minutes 20 seconds" -> 4160
  function parseSpoken(s) {
    let total = 0;
    const mult = { h: 3600, m: 60, s: 1 };
    for (const m of s.matchAll(/(\d+) (hour|minute|second)s?/g)) total += +m[1] * mult[m[2][0]];
    return total;
  }

  function formatTime(sec) {
    if (sec == null) return "";
    sec = Math.round(sec);
    const h = Math.floor(sec / 3600);
    const m = Math.floor((sec % 3600) / 60);
    const s = String(sec % 60).padStart(2, "0");
    return h ? `${h}:${String(m).padStart(2, "0")}:${s}` : `${m}:${s}`;
  }

  // 4160 -> "1h 9m", 925 -> "15m 25s", 42 -> "42s" (non-breaking space so table cells don't wrap)
  function formatDuration(sec) {
    sec = Math.round(sec || 0);
    const h = Math.floor(sec / 3600);
    const m = Math.floor((sec % 3600) / 60);
    const s = sec % 60;
    if (h) return `${h}h ${m}m`;
    if (m) return `${m}m ${String(s).padStart(2, "0")}s`;
    return `${s}s`;
  }

  function readItem(li) {
    const ev = li.querySelector('[class*="eventText"]');
    if (ev) {
      const speaker = textOf(ev.querySelector('[class*="eventSpeakerName"]'));
      const text = [...ev.childNodes]
        .filter((n) => n.nodeType === Node.TEXT_NODE)
        .map((n) => n.textContent)
        .join(" ")
        .trim();
      return { type: "event", speaker, text };
    }
    const entry = li.querySelector('[id^="entry-"]');
    const body = li.querySelector('[id^="sub-entry-"]');
    if (!entry || !body) return null;
    const aria = entry.getAttribute("aria-label") || textOf(li.querySelector('[id^="timestampSpeakerAriaLabel-"]'));
    const parsed = splitSpeakerAndTime(aria);
    const speaker = textOf(li.querySelector('[class*="itemDisplayName"]')) || parsed.speaker;
    const seconds = parsed.seconds;
    const headerTs = textOf(li.querySelector('[id^="Header-timestamp-"]'));
    return { type: "speech", speaker, seconds, time: headerTs || formatTime(seconds), text: textOf(body) };
  }

  // The list is virtualised: only ~20 rows exist in the DOM at once, so we
  // scroll through it and collect rows by their index.
  async function scrapeTranscript(onProgress) {
    const root = await openTranscriptPanel();
    const scroller = findScroller(root);
    const seen = new Map();

    const grab = () => {
      for (const li of root.querySelectorAll('[id^="listItem-"]')) {
        const i = +li.id.split("-")[1];
        if (seen.has(i)) continue;
        const item = readItem(li);
        if (item) seen.set(i, { ...item, index: i });
      }
    };

    const rendered = () => [...root.querySelectorAll('[id^="listItem-"]')];
    const startPos = scroller?.scrollTop;

    // Back to the top. Without a known scroller, keep bringing the first
    // rendered row into view until row 0 appears.
    if (scroller) {
      scroller.scrollTop = 0;
    } else {
      for (let i = 0; i < 300 && !root.querySelector("#listItem-0"); i++) {
        rendered()[0]?.scrollIntoView({ block: "end" });
        await sleep(80);
      }
    }
    await sleep(400);

    // Furthest row read with nothing missing before it. Bringing it to the top
    // of the view makes the list render the rows straight after it, so the
    // fallback can't skip any.
    const contiguous = () => {
      let k = -1;
      while (seen.has(k + 1)) k++;
      return k;
    };
    // If that row isn't rendered, use the nearest rendered row before it.
    const frontierRow = (k) => {
      const rows = rendered().filter((r) => +r.id.split("-")[1] <= k);
      return root.querySelector(`#listItem-${k}`) || rows.at(-1) || rendered()[0];
    };

    // Step down until the end, then a few more steps with no new rows. The list
    // keeps ~20 rows rendered ahead, so "no new rows" alone doesn't mean the
    // end. Without a scroller, or if it stops moving early, scroll the
    // frontier row into view, which works whichever element really scrolls.
    let stall = 0;
    let last = -1;
    let lastFront = -2;
    // The fallback can't see the scroll position, so it waits longer before deciding it's done.
    const patience = scroller ? 4 : 10;
    for (let step = 0; stall < patience && step < 5000; step++) {
      grab();
      onProgress?.(seen.size);
      const k = contiguous();
      let atEnd;
      if (scroller) {
        const before = scroller.scrollTop;
        scroller.scrollTop += Math.max(scroller.clientHeight * 0.8, 200);
        atEnd = scroller.scrollTop + scroller.clientHeight >= scroller.scrollHeight - 2;
        if (scroller.scrollTop === before && !atEnd) frontierRow(k)?.scrollIntoView({ block: "end" });
      } else {
        frontierRow(k)?.scrollIntoView({ block: "end" });
        atEnd = k === lastFront;
      }
      lastFront = k;
      await sleep(150);
      stall = atEnd && seen.size === last ? stall + 1 : 0;
      last = seen.size;
    }
    grab();
    if (scroller) scroller.scrollTop = startPos;

    const items = [...seen.entries()].sort((a, b) => a[0] - b[0]).map(([, v]) => v);
    if (!items.some((i) => i.type === "speech")) throw new Error("No transcript entries found.");
    return items;
  }

  // Merge consecutive lines from the same speaker into one block.
  function groupItems(items) {
    const groups = [];
    for (const it of items) {
      const prev = groups[groups.length - 1];
      if (it.type === "speech" && prev?.type === "speech" && prev.speaker === it.speaker) {
        prev.lines.push(it.text);
      } else if (it.type === "speech") {
        groups.push({ type: "speech", speaker: it.speaker, time: it.time, lines: [it.text] });
      } else {
        groups.push(it);
      }
    }
    return groups;
  }

  // ---------- meeting metadata (title / date) ----------

  function pageMeta() {
    if (isTeams) {
      const parts = document.title.split(" | ");
      let title = parts.length >= 3 ? parts[parts.length - 2] : parts[0];
      title = title.replace(/^\(\d+\)\s*/, "").replace(/\s*\(External\)\s*$/, "").trim();
      let date = "";
      const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
      const DATE_RE = /^\d{1,2} [A-Z][a-z]+ \d{4}\s+\d{1,2}:\d{2}/;
      for (let n, i = 0; (n = walker.nextNode()) && i < 20000; i++) {
        const t = n.textContent.trim();
        if (DATE_RE.test(t) && t.length < 60) { date = t.replace(/\s+/g, " "); break; }
      }
      return { title, date };
    }
    // Stream page: "<Title>-20261030_143713-Meeting Recording.mp4"
    const t = document.title;
    const m = t.match(/^(.*?)-(\d{4})(\d{2})(\d{2})_(\d{2})(\d{2})\d{2}-Meeting Recording/);
    if (m) {
      const d = new Date(+m[2], +m[3] - 1, +m[4], +m[5], +m[6]);
      const date = d.toLocaleString(undefined, { day: "numeric", month: "long", year: "numeric", hour: "2-digit", minute: "2-digit" });
      return { title: m[1].trim(), date, isoDate: `${m[2]}-${m[3]}-${m[4]}` };
    }
    return { title: t.replace(/\.mp4$/i, "").trim(), date: "" };
  }

  // ---------- recap insights (Teams top frame) ----------

  const q = (sel, scope = document) => scope.querySelector(sel);
  const qa = (sel, scope = document) => [...scope.querySelectorAll(sel)];
  const cleanBullet = (s) => s.replace(/^[\s.•·•]+/, "").replace(/\s+/g, " ").trim();

  function readParticipants() {
    const aria = q('[data-tid="chat-header-participant-count"]')?.getAttribute("aria-label") || "";
    const m = aria.match(/(\d+) participants?/i);
    return m ? { count: +m[1], includesExternal: /external/i.test(aria) } : null;
  }

  // The meeting chat's "Meeting ended: at Friday 15:59 after 1 hour 31 minutes
  // 19 seconds" message gives the real length. Only rendered on the Chat tab;
  // in a recurring meeting's chat the latest one is used.
  function readMeetingLength() {
    const text = document.body.innerText;
    const spoken = [...text.matchAll(/Meeting ended: at [^\n]*? after ((?:\d+ (?:hour|minute|second)s? ?)+)/g)].pop();
    if (spoken) return parseSpoken(spoken[1]);
    const short = [...text.matchAll(/Meeting ended: (?:(\d+)h )?(?:(\d+)m )?(\d+)s/g)].pop();
    return short ? (+short[1] || 0) * 3600 + (+short[2] || 0) * 60 + +short[3] : null;
  }

  async function readMeetingLengthFromChat() {
    const chatTab = q('[data-tid="tab-item-com.microsoft.chattabs.chat"]');
    if (!chatTab) return null;
    chatTab.click();
    return waitFor(readMeetingLength, 4000);
  }

  const speakerToolbars = () => qa('[role="toolbar"]').filter((t) => / speaks$/.test(t.getAttribute("aria-label") || ""));

  async function readSpeakerTimeline() {
    const footer = () => q('[data-tid="Meeting-Recap-Speakers-Renderer-footer"]');
    const footerButton = (re) => footer() && qa("button", footer()).find((b) => re.test(textOf(b)));
    const showAll = footerButton(/^Show all/);
    if (showAll) {
      const before = speakerToolbars().length;
      showAll.click();
      await waitFor(() => speakerToolbars().length > before || footerButton(/^Show less/), 3000);
    }
    const speakers = speakerToolbars().map((t) => {
      const segments = qa('button[aria-label^="from "]', t).map((b) => {
        const m = b.getAttribute("aria-label").match(/^from (.+?) to (.+)$/);
        return m ? { start: parseSpoken(m[1]), end: parseSpoken(m[2]) } : null;
      }).filter(Boolean);
      return {
        name: t.getAttribute("aria-label").replace(/ speaks$/, ""),
        segments: segments.length,
        seconds: segments.reduce((n, s) => n + Math.max(0, s.end - s.start), 0),
      };
    });
    if (showAll) footerButton(/^Show less/)?.click();
    return speakers;
  }

  function readTopics() {
    return qa('[data-tid="meeting-recap-topic-bar-list"] button[aria-label]').map((b) => {
      const m = b.getAttribute("aria-label").match(/^(.*) from (.+?) to (.+?), \d+ of \d+$/);
      return m ? { title: m[1].trim(), start: parseSpoken(m[2]), end: parseSpoken(m[3]) } : null;
    }).filter(Boolean);
  }

  async function readAiNotes() {
    const grid = q('[data-testid="ai-notes-tree-grid-renderer"]');
    if (!grid) return [];
    const toggle = q('[data-testid="ai-notes-expand-collapse-all-button"]');
    const expanded = toggle && /^Expand/.test(textOf(toggle));
    if (expanded) {
      toggle.click();
      await waitFor(() => qa('[role="row"][aria-level="2"]', grid).length, 2000);
    }
    const notes = [];
    for (const row of qa('[role="row"]', grid)) {
      const level = row.getAttribute("aria-level");
      const p = q("p", row);
      const text = cleanBullet(textOf(p) || textOf(row));
      if (!/[a-z]{3}/i.test(text)) continue; // image-count chips etc.
      if (level === "1") {
        const strong = textOf(q("strong", p || row)).replace(/:$/, "");
        const body = strong ? cleanBullet(text.slice(text.indexOf(strong) + strong.length).replace(/^:/, "")) : text;
        notes.push({ heading: strong, text: body, time: textOf(q('[data-testid="timestamp-link"]', row)), subs: [] });
      } else if (notes.length) {
        notes[notes.length - 1].subs.push(text);
      }
    }
    if (expanded) toggle.click();
    return notes;
  }

  function readTasks() {
    return qa('[data-testid="ai-tasks-tree-component"] [role="treeitem"]')
      .map((t) => cleanBullet(textOf(t)))
      .filter(Boolean);
  }

  const recapPanel = () => q('[data-tid="meeting-recap-main-panel"]');
  const rightPills = () => q('[data-tid="recap-right-panel-pill-list"]');

  const RECAP_TAB = '[data-tid="tab-item-com.microsoft.chattabs.recap"]';
  const RECAP_OVERFLOW_ITEM = '[data-tid="overflow-item-com.microsoft.chattabs.recap"]';
  const HEADER_OVERFLOW = '[data-tid="tab-overflow-button"]';

  // Switch the meeting to its Recap tab if the user is on Chat, Shared etc.
  // On narrow windows Recap hides behind the header's "+N" tab overflow.
  async function ensureRecap() {
    if (recapPanel()) return true;
    let tab = q(RECAP_TAB);
    if (!tab && q(HEADER_OVERFLOW)) {
      q(HEADER_OVERFLOW).click();
      tab = await waitFor(() => q(RECAP_OVERFLOW_ITEM), 2000);
    }
    if (!tab) return false;
    tab.click();
    return !!(await waitFor(recapPanel, 8000));
  }

  // Teams top frame: open Recap, then the Transcript pill in the recap's right
  // panel. Scoped to that pill list so its "+N" overflow is used, not the
  // meeting header's own "+N" tab overflow.
  async function openTranscriptFromTeams() {
    if (!(await ensureRecap())) return false;
    await waitFor(rightPills, 4000);
    return clickTab("Transcript", rightPills() || document);
  }

  // The recap's transcript panel is a SharePoint page loaded by posting a form
  // into the recap iframe. Its URL names the recording, so the same recording
  // can be opened on its Stream page, where the transcript reads reliably.
  async function streamUrlFromTeams() {
    if (!(await ensureRecap())) return null;
    const recapForm = () =>
      qa("form").find((f) => f.target === "RecapxPlatIframe" && /\/_layouts\/15\/xplatplugins\.aspx/i.test(f.action));
    let form = await waitFor(recapForm, 4000);
    if (!form) {
      await openTranscriptFromTeams();
      form = await waitFor(recapForm, 6000);
    }
    if (!form) return null;
    const u = new URL(form.action);
    const id = u.searchParams.get("uniqueId");
    if (!id) return null;
    return `${u.origin}${u.pathname.replace(/xplatplugins\.aspx$/i, "stream.aspx")}?uniqueId=${encodeURIComponent(id)}`;
  }

  // Walks the recap's left (Speakers/Topics) and right (AI summary) panels,
  // then puts the tabs back the way the user had them.
  async function collectRecapInsights() {
    const meetingLength = readMeetingLength() ?? (await readMeetingLengthFromChat().catch(() => null));
    await ensureRecap();
    const out = { ...pageMeta(), participants: readParticipants(), meetingLength, speakers: [], topics: [], notes: [], tasks: [] };
    if (!recapPanel()) return out;

    const left = q('[data-tid="recap-left-panel-pill-list"]');
    const right = q('[data-tid="recap-right-panel-pill-list"]');
    const selectedLabel = (list) => {
      const sel = list && qa('[role="tab"]', list).find((t) => t.getAttribute("aria-selected") === "true");
      return sel ? textOf(sel).replace(/(.+)\1$/, "$1").replace(/\s*\(\d+\)$/, "") : null;
    };
    const leftWas = selectedLabel(left);
    const rightWas = selectedLabel(right);

    try {
      if (left) {
        await clickTab("Speakers", left);
        await waitFor(() => speakerToolbars().length, 3000);
        out.speakers = await readSpeakerTimeline();
        await clickTab("Topics", left);
        await waitFor(() => q('[data-tid="meeting-recap-topic-bar-list"]'), 3000);
        out.topics = readTopics();
      }
    } catch (e) {
      console.warn("[TTE] speaker/topic read failed", e);
    }

    try {
      if (right && !q('[data-testid="ai-notes-tree-grid-renderer"]')) {
        await clickTab("AI summary", right);
        await waitFor(() => q('[data-testid="ai-notes-tree-grid-renderer"]'), 4000);
      }
      out.notes = await readAiNotes();
      out.tasks = readTasks();
    } catch (e) {
      console.warn("[TTE] AI notes read failed", e);
    }

    if (left && leftWas) await clickTab(leftWas, left);
    if (right && rightWas && rightWas !== selectedLabel(right)) await clickTab(rightWas, right);
    return out;
  }

  // ---------- analysis ----------

  const wordCount = (s) => (s.match(/\S+/g) || []).length;
  const tokens = (s) => s.toLowerCase().replace(/\(.*?\)/g, "").split(/\s+/).filter(Boolean);

  // Recap and transcript sometimes spell names differently ("Ian Po" vs
  // "Ian Ah Po"); treat them as the same person if one's words are a subset.
  function sameName(a, b) {
    if (a === b) return true;
    const [x, y] = [tokens(a), tokens(b)].sort((p, q) => p.length - q.length);
    return x.length > 1 && x.every((t) => y.includes(t));
  }

  function analyse(items, insights) {
    const speech = items.filter((i) => i.type === "speech" && i.seconds != null);
    const stats = new Map();
    const turns = [];

    speech.forEach((it, k) => {
      const words = wordCount(it.text);
      const next = speech[k + 1];
      // Time until the next line starts, capped so a long silence isn't counted as talking.
      const est = next ? Math.min(Math.max(next.seconds - it.seconds, 0), words / 1.5) : words / 2.5;
      const s = stats.get(it.speaker) || { name: it.speaker, words: 0, lines: 0, questions: 0, est: 0, turns: 0 };
      s.words += words;
      s.lines += 1;
      s.questions += (it.text.match(/\?/g) || []).length;
      s.est += est;
      stats.set(it.speaker, s);

      const prev = turns[turns.length - 1];
      if (prev && prev.speaker === it.speaker) {
        prev.words += words;
        prev.end = it.seconds + est;
      } else {
        turns.push({ speaker: it.speaker, start: it.seconds, end: it.seconds + est, words });
        s.turns += 1;
      }
    });

    const recap = insights?.speakers || [];
    const timelineMatched = recap.length > 0;
    const speakers = [...stats.values()].map((s) => {
      const r = recap.find((x) => sameName(x.name, s.name));
      return { ...s, talk: r ? r.seconds : s.est, fromTimeline: !!r };
    });
    const totalTalk = speakers.reduce((n, s) => n + s.talk, 0) || 1;
    const totalWords = speakers.reduce((n, s) => n + s.words, 0);
    speakers.forEach((s) => (s.share = s.talk / totalTalk));
    speakers.sort((a, b) => b.talk - a.talk);

    const first = speech[0]?.seconds || 0;
    const lastTurn = turns[turns.length - 1];
    const span = lastTurn ? lastTurn.end - first : 0;
    const estTalk = speakers.reduce((n, s) => n + s.est, 0) || 1;

    const topics = (insights?.topics || []).map((t) => {
      const inside = speech.filter((i) => i.seconds >= t.start && i.seconds < t.end);
      const byWords = new Map();
      inside.forEach((i) => byWords.set(i.speaker, (byWords.get(i.speaker) || 0) + wordCount(i.text)));
      const total = [...byWords.values()].reduce((a, b) => a + b, 0) || 1;
      const voices = [...byWords.entries()].sort((a, b) => b[1] - a[1]);
      const changes = turns.filter((x) => x.start > t.start && x.start < t.end).length;
      return { ...t, voices: voices.map(([n, w]) => ({ name: n, share: w / total })), speakers: voices.length, changes };
    });

    const longest = turns.reduce((a, b) => (b.end - b.start > (a ? a.end - a.start : -1) ? b : a), null);
    const mostQuestions = speakers.reduce((a, b) => (b.questions > (a?.questions ?? -1) ? b : a), null);
    const totalQuestions = speakers.reduce((n, s) => n + s.questions, 0);
    const brief = speakers.filter((s) => s.talk < 60);

    return {
      speakers,
      topics,
      turns: turns.length,
      totalWords,
      totalQuestions,
      span,
      wpm: totalWords / ((timelineMatched ? totalTalk : estTalk) / 60),
      changesPerMin: span ? (turns.length - 1) / (span / 60) : 0,
      longest,
      mostQuestions,
      brief,
      timelineMatched,
    };
  }

  // ---------- report model (rendered to Markdown or Word) ----------
  // Blocks: {h:1|2|3, text} | {p: runs|string} | {kv: [[k, v]]} | {table: {head, rows, align}} | {bullets: [{text, bold, subs}]}

  const pct = (x) => (x > 0 && x < 0.005 ? "<1%" : `${Math.round(x * 100)}%`);
  const num = (n) => Math.round(n).toLocaleString();

  function buildReport(meta, insights, a) {
    const B = [];
    const people = insights?.participants;
    B.push({ h: 2, text: "Meeting summary" });

    const kv = [];
    if (meta.date) kv.push(["Scheduled", meta.date]);
    if (insights?.meetingLength) kv.push(["Meeting length", formatDuration(insights.meetingLength)]);
    kv.push(["Transcript length", formatDuration(a.span)]);
    if (people) kv.push(["In meeting chat", `${people.count} people${people.includesExternal ? ", including external people" : ""} (chat membership, not attendance)`]);
    kv.push(["Speakers", people ? `${a.speakers.length} (of ${people.count} people in the meeting chat)` : String(a.speakers.length)]);
    kv.push(["Words spoken", `${num(a.totalWords)} (about ${num(a.wpm)} words per minute)`]);
    kv.push(["Speaker changes", `${num(a.turns - 1)} (${a.changesPerMin.toFixed(1)} per minute)`]);
    kv.push(["Questions asked", num(a.totalQuestions)]);
    if (a.speakers[0]) {
      const top3 = a.speakers.slice(0, 3).reduce((n, s) => n + s.share, 0);
      kv.push(["Talk concentration", `${a.speakers[0].name} held ${pct(a.speakers[0].share)} of talk time; the top 3 held ${pct(top3)}`]);
    }
    B.push({ kv });

    B.push({ h: 3, text: "Who spoke" });
    B.push({
      table: {
        head: ["Speaker", "Talk time", "Share", "Words", "Turns", "Questions"],
        align: ["l", "r", "r", "r", "r", "r"],
        rows: a.speakers.map((s) => [s.name, (s.fromTimeline ? "" : "~") + formatDuration(s.talk), pct(s.share), num(s.words), num(s.turns), num(s.questions)]),
      },
    });
    B.push({
      p: [{
        text: !a.timelineMatched
          ? "Talk time is estimated from transcript timestamps."
          : a.speakers.every((s) => s.fromTimeline)
            ? "Talk time comes from the Teams speaker timeline."
            : "Talk time comes from the Teams speaker timeline. A ~ marks a speaker estimated from the transcript.",
        italic: true,
        color: "7F7F7F",
        size: 18,
      }],
    });

    const hl = [];
    if (a.longest) hl.push({ text: `Longest uninterrupted turn: ${a.longest.speaker} at ${formatTime(a.longest.start)}, about ${formatDuration(a.longest.end - a.longest.start)} (${num(a.longest.words)} words).` });
    if (a.mostQuestions?.questions) hl.push({ text: `Most questions: ${a.mostQuestions.name} (${a.mostQuestions.questions}).` });
    if (a.topics.length) {
      const busiest = [...a.topics].sort((x, y) => y.changes / Math.max(y.end - y.start, 1) - x.changes / Math.max(x.end - x.start, 1))[0];
      const longestTopic = [...a.topics].sort((x, y) => y.end - y.start - (x.end - x.start))[0];
      hl.push({ text: `Most back-and-forth: "${busiest.title}" (${busiest.changes} speaker changes in ${formatDuration(busiest.end - busiest.start)}, ${busiest.speakers} voices).` });
      hl.push({ text: `Longest topic: "${longestTopic.title}" (${formatDuration(longestTopic.end - longestTopic.start)}).` });
    }
    if (a.brief.length) hl.push({ text: `${a.brief.length} speaker${a.brief.length === 1 ? "" : "s"} spoke for under a minute: ${a.brief.map((s) => s.name).join(", ")}.` });
    if (people && people.count > a.speakers.length) hl.push({ text: `${people.count - a.speakers.length} of the ${people.count} people in the meeting chat didn't speak (not all of them necessarily joined).` });
    if (hl.length) {
      B.push({ h: 3, text: "Highlights" });
      B.push({ bullets: hl });
    }

    if (a.topics.length) {
      B.push({ h: 3, text: "Topics (from Copilot)" });
      B.push({
        table: {
          head: ["#", "Topic", "Starts", "Length", "Main voices"],
          align: ["r", "l", "r", "r", "l"],
          rows: a.topics.map((t, i) => [
            String(i + 1),
            t.title,
            formatTime(t.start),
            formatDuration(t.end - t.start),
            t.voices.slice(0, 2).map((v) => `${v.name} ${pct(v.share)}`).join(", ") || "-",
          ]),
        },
      });
    }

    if (insights?.notes?.length) {
      B.push({ h: 3, text: "Meeting notes (from Copilot)" });
      B.push({
        bullets: insights.notes.map((n) => ({
          bold: n.heading,
          text: n.text + (n.time ? ` (${n.time})` : ""),
          subs: n.subs,
        })),
      });
    }

    if (insights?.tasks?.length) {
      B.push({ h: 3, text: "Follow-up tasks (from Copilot)" });
      B.push({ bullets: insights.tasks.map((t) => ({ text: t, check: true })) });
    }
    return B;
  }

  const mdEsc = (s) => String(s).replace(/\|/g, "\\|");

  function reportToMarkdown(blocks) {
    const out = [];
    for (const b of blocks) {
      if (b.h) out.push(`${"#".repeat(b.h)} ${b.text}`, "");
      else if (b.p) out.push(typeof b.p === "string" ? b.p : b.p.map((r) => (r.italic ? `_${r.text}_` : r.bold ? `**${r.text}**` : r.text)).join(""), "");
      else if (b.kv) {
        out.push("| | |", "|---|---|");
        b.kv.forEach(([k, v]) => out.push(`| **${mdEsc(k)}** | ${mdEsc(v)} |`));
        out.push("");
      } else if (b.table) {
        const { head, rows, align } = b.table;
        out.push(`| ${head.map(mdEsc).join(" | ")} |`);
        out.push(`| ${head.map((_, i) => (align?.[i] === "r" ? "---:" : "---")).join(" | ")} |`);
        rows.forEach((r) => out.push(`| ${r.map(mdEsc).join(" | ")} |`));
        out.push("");
      } else if (b.bullets) {
        for (const it of b.bullets) {
          out.push(`- ${it.check ? "[ ] " : ""}${it.bold ? `**${it.bold}:** ` : ""}${it.text}`);
          (it.subs || []).forEach((s) => out.push(`  - ${s}`));
        }
        out.push("");
      }
    }
    return out.join("\n");
  }

  function reportToDocx(blocks) {
    const P = [];
    for (const b of blocks) {
      if (b.h) P.push({ style: `Heading${b.h - 1}`, runs: [{ text: b.text }] });
      else if (b.p) P.push({ runs: typeof b.p === "string" ? [{ text: b.p }] : b.p });
      else if (b.kv) P.push({ table: { rows: b.kv.map(([k, v]) => [[{ text: k, bold: true }], v]), widths: [2600, 6426], borders: false } });
      else if (b.table) P.push({ table: { head: b.table.head, rows: b.table.rows, align: b.table.align } });
      else if (b.bullets) {
        for (const it of b.bullets) {
          const runs = [];
          if (it.bold) runs.push({ text: `${it.bold}: `, bold: true });
          runs.push({ text: it.text });
          P.push({ bullet: 0, check: it.check, runs });
          (it.subs || []).forEach((s) => P.push({ bullet: 1, runs: [{ text: s }] }));
        }
      }
    }
    return P;
  }

  // ---------- output formats ----------

  function headerBlock(meta, groups) {
    const speakers = [...new Set(groups.filter((g) => g.type === "speech").map((g) => g.speaker))];
    return { speakers, exported: new Date().toLocaleString() };
  }

  function toMarkdown(meta, groups, report, { transcript = true, warning = null } = {}) {
    const { speakers, exported } = headerBlock(meta, groups);
    const out = [`# ${meta.title || "Meeting transcript"}`, ""];
    if (meta.date) out.push(`**Date:** ${meta.date}  `);
    out.push(`**Speakers:** ${speakers.join(", ")}  `);
    out.push(`**Exported:** ${exported}`, "");
    if (warning) out.push(`> **Warning:** ${warning}`, "");
    out.push("---", "");
    if (report) out.push(reportToMarkdown(report));
    if (!transcript) return new Blob([out.join("\n")], { type: "text/markdown;charset=utf-8" });
    if (report) out.push("---", "", "## Transcript", "");
    for (const g of groups) {
      if (g.type === "event") {
        out.push(`_${[g.speaker, g.text].filter(Boolean).join(" ")}_`, "");
      } else {
        out.push(`**${g.speaker}** · ${g.time}`, "");
        for (const line of g.lines) out.push(line, "");
      }
    }
    return new Blob([out.join("\n")], { type: "text/markdown;charset=utf-8" });
  }

  function toDocx(meta, groups, report, { transcript = true, warning = null } = {}) {
    const { speakers, exported } = headerBlock(meta, groups);
    const P = [];
    P.push({ style: "Title", runs: [{ text: meta.title || "Meeting transcript" }] });
    if (meta.date) P.push({ style: "Meta", runs: [{ text: "Date: ", bold: true }, { text: meta.date }] });
    P.push({ style: "Meta", runs: [{ text: "Speakers: ", bold: true }, { text: speakers.join(", ") }] });
    P.push({ style: "Meta", runs: [{ text: "Exported: ", bold: true }, { text: exported }] });
    if (warning) P.push({ runs: [{ text: "Warning: ", bold: true, color: "C4314B" }, { text: warning, color: "C4314B" }] });
    if (report) P.push(...reportToDocx(report));
    if (!transcript) return globalThis.TTEDocx.buildDocx(P);
    if (report) P.push({ style: "Heading1", pageBreak: true, runs: [{ text: "Transcript" }] });
    for (const g of groups) {
      if (g.type === "event") {
        P.push({ runs: [{ text: [g.speaker, g.text].filter(Boolean).join(" "), italic: true, color: "7F7F7F" }] });
      } else {
        P.push({ style: "Speaker", runs: [{ text: g.speaker, bold: true }, { text: "   " + g.time, color: "7F7F7F", size: 18 }] });
        for (const line of g.lines) P.push({ runs: [{ text: line }] });
      }
    }
    return globalThis.TTEDocx.buildDocx(P);
  }

  const safeName = (s) => s.replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, " ").trim().slice(0, 120);

  function blobToDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(r.result);
      r.onerror = () => reject(r.error);
      r.readAsDataURL(blob);
    });
  }

  // Progress for the popup, if it's open. Nobody may be listening, so ignore failures.
  const progress = (text) => chrome.runtime.sendMessage({ type: "tte:progress", text }).catch(() => {});

  // Runs in the tab's top frame (the Teams page, or the Stream page itself),
  // after the transcript frame has handed over its items. Reading the recap
  // here may switch the recap's tabs and reload the transcript frame, which
  // is fine because the transcript has already been read.
  // contents: "both" (summary + transcript), "transcript" or "summary".
  async function finishExport(items, format, contents = "both") {
    const analysis = contents !== "transcript";
    const transcript = contents !== "summary";
    if (analysis && isTeams) progress("Reading the recap's speakers, topics and notes…");
    const info = analysis && isTeams ? await collectRecapInsights() : pageMeta();
    if (!info.isoDate) {
      const d = info.date ? new Date(info.date.replace(/\s+\d{1,2}:\d{2}.*$/, "")) : NaN;
      const base = isNaN(d) ? new Date() : d;
      info.isoDate = `${base.getFullYear()}-${String(base.getMonth() + 1).padStart(2, "0")}-${String(base.getDate()).padStart(2, "0")}`;
    }
    const groups = groupItems(items);
    const report = analysis ? buildReport(info, info, analyse(items, info)) : null;
    const warning = completenessWarning(items, info);
    const opts = { transcript, warning };
    const blob = format === "docx" ? toDocx(info, groups, report, opts) : toMarkdown(info, groups, report, opts);
    const kind = transcript ? "Transcript" : "Summary";
    const filename = `${safeName(info.title || "Meeting")} - ${info.isoDate} - ${kind}.${format === "docx" ? "docx" : "md"}`;
    const url = await blobToDataUrl(blob);
    const res = await chrome.runtime.sendMessage({ type: "tte:download", url, filename });
    if (!res?.ok) throw new Error(res?.error || "Download failed");
    return { count: items.filter((i) => i.type === "speech").length, filename, warning };
  }

  // Catch a partial read rather than silently reporting wrong numbers: gaps in
  // the row indices, or a transcript that stops well before the recap's topics do.
  function completenessWarning(items, info) {
    const idx = items.map((i) => i.index).filter((i) => i != null);
    const gaps = idx.length ? idx[idx.length - 1] - idx[0] + 1 - idx.length + idx[0] : 0;
    const speech = items.filter((i) => i.type === "speech" && i.seconds != null);
    const transcriptEnd = speech.length ? speech[speech.length - 1].seconds : 0;
    const recapEnd = Math.max(0, ...(info?.topics || []).map((t) => t.end));
    const problems = [];
    if (gaps > 0) problems.push(`${gaps} transcript row${gaps === 1 ? " was" : "s were"} skipped while scrolling`);
    if (recapEnd && transcriptEnd < recapEnd * 0.85) {
      problems.push(`the transcript stops at ${formatTime(transcriptEnd)} but the recap runs to ${formatTime(recapEnd)}`);
    }
    return problems.length ? `This transcript looks incomplete: ${problems.join("; ")}. Try the export again with the Teams window in front.` : null;
  }

  // ---------- in-page buttons (inside the transcript panel) ----------

  function injectButtons() {
    const root = getRoot();
    if (!root || root.querySelector(".tte-bar")) return;
    const bar = document.createElement("div");
    bar.className = "tte-bar";
    bar.style.cssText =
      "display:flex;flex-wrap:wrap;gap:6px;align-items:center;padding:6px 8px;font:12px 'Segoe UI',sans-serif;";
    const status = document.createElement("span");
    status.style.cssText = "opacity:.75;margin-left:4px;";
    const contents = document.createElement("select");
    contents.title = "What to include";
    contents.style.cssText =
      "border:1px solid #8a8886;background:transparent;color:inherit;border-radius:4px;padding:2px 4px;font:inherit;";
    for (const [value, text] of [["both", "Summary + transcript"], ["summary", "Summary only"], ["transcript", "Transcript only"]]) {
      const o = document.createElement("option");
      o.value = value;
      o.textContent = text;
      o.style.color = "#000";
      contents.append(o);
    }
    const mk = (label, format) => {
      const b = document.createElement("button");
      b.textContent = label;
      b.type = "button";
      b.style.cssText =
        "cursor:pointer;border:1px solid #8a8886;background:transparent;color:inherit;border-radius:4px;padding:3px 10px;font:inherit;";
      b.addEventListener("click", async () => {
        bar.querySelectorAll("button").forEach((x) => (x.disabled = true));
        try {
          let r;
          if (window !== window.top) {
            // Inside the Teams recap: the panel here doesn't scroll reliably, so
            // let the background read it from the recording's Stream page.
            status.textContent = "Reading transcript from the recording…";
            r = await chrome.runtime.sendMessage({ type: "tte:run", format, contents: contents.value });
          } else {
            const items = await scrapeTranscript((n) => (status.textContent = `Reading… ${n} entries`));
            status.textContent = contents.value === "transcript" ? "Saving…" : "Reading recap…";
            r = await chrome.runtime.sendMessage({ type: "tte:finishInTop", items, format, contents: contents.value });
          }
          if (!r?.ok) throw new Error(r?.error || "Export failed");
          status.textContent = (contents.value === "summary" ? "Saved summary" : `Saved ${r.count} entries`) + (r.warning ? ` — ${r.warning}` : "");
        } catch (e) {
          status.textContent = e.message;
        } finally {
          bar.querySelectorAll("button").forEach((x) => (x.disabled = false));
        }
      });
      return b;
    };
    const label = document.createElement("span");
    label.textContent = "Export:";
    label.style.fontWeight = "600";
    bar.append(label, contents, mk("Markdown", "md"), mk("Word", "docx"), status);
    root.prepend(bar);
  }

  if (isSharePoint) {
    setInterval(injectButtons, 1500);
  }

  // ---------- messaging ----------

  chrome.runtime.onMessage.addListener((msg, _sender, sendResponse) => {
    if (msg?.type === "tte:openTranscript") {
      (isTeams ? openTranscriptFromTeams() : clickTab("Transcript")).then((ok) => sendResponse({ ok }));
      return true;
    }
    if (msg?.type === "tte:streamUrl") {
      streamUrlFromTeams()
        .then((url) => sendResponse({ url }))
        .catch(() => sendResponse({ url: null }));
      return true;
    }
    if (msg?.type === "tte:scrape") {
      let last = 0;
      scrapeTranscript((n) => {
        if (n - last >= 25) progress(`Reading transcript… ${(last = n)} entries`);
      })
        .then((items) => sendResponse({ ok: true, items }))
        .catch((e) => sendResponse({ ok: false, error: e.message }));
      return true;
    }
    if (msg?.type === "tte:finish") {
      finishExport(msg.items, msg.format, msg.contents || "both")
        .then((r) => sendResponse({ ok: true, ...r }))
        .catch((e) => sendResponse({ ok: false, error: e.message }));
      return true;
    }
  });

  globalThis.__tte = {
    probe: () => ({
      hasRoot: !!transcriptReady(),
      // Teams: a meeting with a Recap tab. Stream: the Transcript button in the side rail.
      hasTab: isTeams
        ? !!(recapPanel() || q(RECAP_TAB) || q(HEADER_OVERFLOW))
        : !!findClickable("Transcript"),
      isTeams,
      isSharePoint,
      isTop: window === window.top,
    }),
    scrapeTranscript,
    groupItems,
    analyse,
    buildReport,
    reportToMarkdown,
    collectRecapInsights,
    toMarkdown,
    toDocx,
    pageMeta,
  };
})();
