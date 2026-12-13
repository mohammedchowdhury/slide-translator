# Chelsea's Slide Translator (web)

A fully client-side rewrite of `translate_pptx.py`: translate PowerPoint `.pptx`
decks in the browser while keeping every font, size, color and shape. Nothing is
uploaded — the deck is unzipped in the browser, only the text strings are sent to
free translation endpoints, and the translated deck is re-zipped locally.

## Deploy to Netlify

The site is static — no build step, no server code.

**Option A — drag & drop (fastest):**
Go to <https://app.netlify.com/drop> and drag the `website` folder onto it.

**Option B — Netlify CLI:**

```bash
npm install -g netlify-cli
netlify deploy --prod --dir website
```

**Option C — Git:** push this repo to GitHub/GitLab, then in Netlify choose
"Import from Git". The included `netlify.toml` already points the publish
directory at `website`; leave the build command empty.

## Run locally

Serve the folder (opening `index.html` from `file://` also mostly works, but a
local server is the reliable way):

```bash
cd website
python3 -m http.server 8080
# open http://localhost:8080
```

## How it works

- `vendor/jszip.min.js` unzips the deck; `ppt/slides/slideN.xml` and
  `ppt/notesSlides/notesSlideN.xml` are parsed with the browser's XML parser.
- Paragraph by paragraph, the same logic as the Python tool runs:
  bold label runs ("Learning Target: …") keep their formatting, multi-run
  paragraphs merge into the dominant run, leading/trailing whitespace and tab
  alignment are preserved, strings without letters are skipped.
- Free translation endpoints, tried in order: Google translate (`gtx`
  endpoint), Lingva mirrors, MyMemory. Whichever works in your browser is used.
- Strings are translated in parallel (5 at a time). Any failure retries that
  string with exponential backoff (up to 4 attempts), and providers that keep
  failing are put on a growing cooldown instead of being hammered, so a flaky
  network slows the deck down but never breaks or stalls it.
- Identical strings are deduped in memory within a run; nothing is
  persisted anywhere — no server, no storage, no cookies. Reloading the page
  starts fresh.
- `MANUAL` corrections in `app.js` override the APIs, same as in the Python
  tool. They are keyed by target language; the existing list is English →
  Spanish. Other language pairs rely on the APIs alone.

## Notes & limits

- While a deck is translating, a progress overlay shows what's happening
  (spinner, per-file progress, "file N of M"). Requests time out after 15 s;
  if a translation service keeps failing it is skipped for the session, and
  any string that couldn't be translated is reported on the file row (amber
  "Done ⚠") and left in the original language.
- Any pair of the 23 UI languages works in either direction; the default is
  English → Spanish.

- Speaker notes are translated; SmartArt and embedded chart text are not
  (same behavior as the Python tool).
- MyMemory's anonymous quota is ~5,000 chars/day per IP; it is only used as a
  last-resort fallback. Quota errors show up in the activity log.
- Because nothing is cached between visits, re-running the same deck hits the
  translation APIs again (in-run duplicates are still translated once).
- `vendor/jszip.min.js` is served with a 1-year immutable cache header
  (`_headers`); other assets cache for an hour, so repeat visits load fast
  while updates still go out promptly.
