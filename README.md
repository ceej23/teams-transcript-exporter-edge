# Teams Transcript Exporter for Microsoft Edge

The Microsoft Edge edition of [Teams Transcript Exporter](https://github.com/ceej23/teams-transcript-exporter), a browser extension that saves the transcript shown in a Teams meeting **Recap** as Markdown (`.md`) or Word (`.docx`). It also works on the recording's Stream page.

It only reads what the Transcript panel already shows you, the same text you could select and copy by hand. It scrolls through the panel to collect every line, then builds the file locally. No transcript data is sent anywhere.

This edition is version **1.1.1**, matching Chrome version 1.1.1. The two have the same features and code (see [How this differs from the Chrome version](#how-this-differs-from-the-chrome-version)).

## Install (Wesfarmers Edge profile)

1. Download this repository (**Code → Download ZIP**) and unzip it, or clone it.
2. Open `edge://extensions` in your work profile.
3. Turn on **Developer mode** (toggle in the left-hand sidebar; on a narrow window, open the ☰ menu first).
4. Click **Load unpacked** and select the **`extension`** folder inside this repository (the folder that contains `manifest.json`).
5. Put the button on the toolbar: click the **Extensions** (puzzle-piece) button, then the **eye** icon next to *Teams Transcript Exporter* ("Show in toolbar").
6. **Reload any Teams tab that was already open**, so the extension can attach to it.

Edge sometimes shows a "Turn off extensions in developer mode" prompt on start-up. Choose **Keep** (or close the prompt) to keep using the extension.

If Developer mode or Load unpacked is greyed out, your organisation's Edge policy blocks unpacked extensions (`ExtensionDeveloperModeSettings` / `ExtensionInstallBlocklist`). IT can either allow it, or install it for you from a package (see [Packaging](#packaging)).

### Use Teams in the browser

The extension only works on Teams **in Edge** (`teams.microsoft.com` or `teams.cloud.microsoft`). It can't see the Teams desktop app. If Edge offers to open meeting links in the Teams app, choose to stay in the browser, or open `https://teams.microsoft.com` directly.

## Use

From Teams:

1. Open the meeting in Teams. Any of its tabs will do (Chat, Shared, Recap…).
2. Either:
   - click the toolbar button, pick what to include, then choose **Markdown** or **Word**, or
   - open the **Transcript** tab inside the recap and use the **Export:** bar at the top of the panel (same choices).

What to include:

| Option | You get |
| --- | --- |
| **Summary + transcript** (default) | Meeting summary & analysis, then the full transcript. Saved as `… - Transcript.md/docx`. |
| **Summary only** | Just the summary & analysis. Saved as `… - Summary.md/docx`. The transcript is still read in the background, because the stats come from it. |
| **Transcript only** | Just the transcript, without reading the recap. |

From Teams, the transcript is read from the meeting recording's Stream page. The panel embedded in the recap doesn't scroll reliably, so the extension opens the recording in a tab beside Teams for about 20 seconds, reads it there, closes it, and returns to Teams. That closes the toolbar popup; it reopens with the result when the export finishes. Opening the Stream page may add one to the recording's view count. If the meeting has no Stream recording, it falls back to the recap's panel. If a transcript looks cut short compared with the recap, the file starts with a warning.

You don't need to select anything first. The toolbar button switches the meeting to **Recap** and opens the recap's **Transcript** tab, even when either is hidden behind a `+N` overflow button. It also opens the panels the summary needs (Speakers, Topics, AI summary), then puts your tabs back.

The panel scrolls itself while it reads (a 90-minute meeting takes about 20 seconds), then returns to where it was. The file goes to your Downloads folder as
`<Meeting title> - <YYYY-MM-DD> - Transcript.md|docx`.

## Output

Consecutive lines from the same speaker are merged into one block:

```markdown
# GenAI in Engineering Forum

**Date:** 30 October 2026 14:30 - 16:00
**Speakers:** Jonathan Gomez, Ian Po, …
**Exported:** 31/10/2026, 10:12:00

---

_MEL MR Boonde-Mak (Boardroom) 4.14 started transcription_

**Jonathan Gomez** · 0:04

The setup, like, we're pretty lean, …
```

The Word version has the same content, with a title, a metadata block, bold speaker headings and grey timestamps.

### Meeting summary & analysis

With **Summary + transcript** or **Summary only** selected, the file includes a summary section:

- **At a glance:** scheduled time, actual meeting length, transcript length, how many people are in the meeting chat (and whether that includes external people), how many people spoke, words spoken and pace, speaker changes per minute, questions asked, and how concentrated the talk time was.
- **Who spoke:** a table of talk time, share, words, turns and questions for each speaker.
- **Highlights:** longest uninterrupted turn, who asked the most questions, the topic with the most back-and-forth, the longest topic, who spoke for under a minute, and how many people in the meeting chat never spoke.
- **Topics (from Copilot):** each topic's start time, length and its two main voices.
- **Meeting notes** and **Follow-up tasks** (from Copilot), when the recap has them.

Where each piece comes from:

| Data | Source |
| --- | --- |
| People in the meeting chat | Teams meeting header ("View and add participants, 59 participants…"). This is chat membership (invitees and anyone added), not attendance. The real attendance report is only shown to the organiser and co-organisers, so the extension can't read it. |
| Meeting length | The meeting chat's "Meeting ended … after 1 hour 31 minutes" message. The extension briefly opens the Chat tab to read it if you started elsewhere. If the message has scrolled out of view in a busy chat, the line is left out. |
| Talk time | The recap's **Speakers** timeline (exact speaking segments). If a speaker can't be matched to it, their time is estimated from the transcript and shown with a `~`. |
| Topics, notes, tasks | The recap's Copilot **Topics** tab and **AI summary** panel. These only exist if the meeting had Copilot/Intelligent Recap. |
| Words, turns, questions, longest turn | Computed from the transcript. A "question" is a `?` in the transcript text. |

To read these, the extension briefly switches the recap's tabs (Speakers → Topics, and AI summary on the right) and then puts them back the way you had them. On a Stream recording page there's no recap, so the summary contains only the transcript-based figures.

## Files

| File | Purpose |
| --- | --- |
| `extension/manifest.json` | MV3 manifest. Runs on `teams.cloud.microsoft`, `teams.microsoft.com` and `*.sharepoint.com` (the recap transcript is a SharePoint frame embedded in Teams). Needs Edge 102 or later. |
| `extension/content.js` | Finds and opens the transcript panel, scrolls the virtualised list, reads the recap insights (top frame), runs the analysis, builds Markdown/Word, and adds the in-panel export bar. |
| `extension/docx.js` | Small `.docx` writer with no dependencies (paragraphs, headings, bullets and tables; zipped uncompressed). |
| `extension/background.js` | Runs the export in steps: opens Recap/Transcript via the Teams top frame, asks the transcript frame to read the list, then hands the items to the top frame, which reads the recap and builds the file. Saves files with the `downloads` API. |
| `extension/popup.html/js` | Toolbar popup. |
| `tests/` | End-to-end tests and the mock Teams/Stream pages they use. |
| `scripts/package.sh` | Builds the zip for Edge Add-ons or for sharing. |

## How this differs from the Chrome version

Edge is built on Chromium and runs Chrome's Manifest V3 extensions, including the `chrome.*` APIs this extension uses (`scripting`, `downloads`, `storage.session`, `action.openPopup`). So the extension code (`background.js`, `content.js`, `docx.js`, `popup.*`) is **the same as Chrome version 1.1.1**. The Edge edition changes:

- **Install steps and wording** for Edge (`edge://extensions`, the "Show in toolbar" eye icon, Edge policy names).
- **`manifest.json`:** the description says it's the Edge edition, and `minimum_chrome_version` is set to `102` (the first Chromium/Edge release with `storage.session`). Edge reads this as its own version number.
- **Layout:** the extension files live in `extension/`, so the tests and packaging script aren't loaded into the browser or shipped in the package.
- **Tests and packaging** (below), which the Chrome repo doesn't have.

When the Chrome version changes, copy its `background.js`, `content.js`, `docx.js`, `popup.html` and `popup.js` into `extension/`, bump the version in `extension/manifest.json` and `package.json`, and run the tests.

## Testing

`tests/e2e.cjs` loads the extension into a real browser and checks the whole export:

- The Teams pages (with recap, Stream link, speaker timeline, topics, Copilot notes and participant count) and the Stream recording page are mocks in `tests/fixtures/`. They're served at the real `teams.microsoft.com` and `*.sharepoint.com` addresses, so the manifest's permissions and content-script matching apply as they do live.
- The mock transcript has 320 rows in a virtualised list, so only the rows near the viewport exist in the page at once, as in Teams.
- Tests cover:
  - the toolbar popup on Teams: Markdown and Word; summary + transcript, and summary only
  - the fallback when there's no Stream link (with Recap hidden behind the `+N` overflow)
  - the Export bar on a Stream page
  - error messages on non-Teams pages and on meetings without a recap
- Each file is checked for every transcript line, the summary figures, and (for Word) a valid `.docx` package. The checker uses Python 3.

```bash
npm install              # installs Playwright
npx playwright install chromium
npm test                 # bundled Chromium, headless
npm run test:edge        # your installed Microsoft Edge (Windows/macOS/Linux)
TTE_HEADED=1 npm test    # watch it run
```

The mocks only copy the parts of the Teams markup the extension reads, as they were when it was written. The tests show that the extension works in Edge's engine and that its logic is right. They can't show whether Microsoft has since changed the live Teams pages, so check against a real meeting after Teams updates.

Recent branded Edge (and Chrome) builds can refuse to load extensions from the command line. If `npm run test:edge` can't find the extension's service worker, load it with **Load unpacked** and test it by hand instead.

## Packaging

```bash
npm run package          # -> dist/teams-transcript-exporter-edge-1.1.1.zip
```

The zip contains only the `extension/` folder's contents. You can:

- **Share it with a colleague:** they unzip it and use **Load unpacked** on the unzipped folder.
- **Publish it on Microsoft Edge Add-ons:** upload the zip in [Partner Center](https://partner.microsoft.com/dashboard/microsoftedge/). You can make the listing hidden, so only people with the link can find it. Microsoft's store policies may not allow "Teams" in the extension name, so you may need to rename it.
- **Install it for everyone:** IT can force-install it with the `ExtensionInstallForcelist` policy, once it's on Edge Add-ons or hosted internally.

## If it breaks

Microsoft changes the transcript markup from time to time. The selectors the extension depends on are at the top of `readItem()` in `content.js`:
`#OneTranscript`, `[id^="listItem-"]`, `[id^="entry-"]` (its `aria-label` holds the speaker name and spoken time), `[id^="sub-entry-"]` (the text), and `[class*="eventText"]` for "started transcription" style events.

The recap selectors are in the "recap insights" section of `content.js`. They're mostly `data-tid`/`data-testid` attributes: `chat-header-participant-count`, `recap-left-panel-pill-list`, `Meeting-Recap-Speakers-Renderer-footer`, toolbars labelled `"<name> speaks"` with `"from X to Y"` segment buttons, `meeting-recap-topic-bar-list`, `ai-notes-tree-grid-renderer` and `ai-tasks-tree-component`. Each piece is read separately, so if one breaks the rest of the summary still comes through.
