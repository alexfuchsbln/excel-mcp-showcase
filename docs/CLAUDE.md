# docs/ – handbook and video

`handbook.html` (tools, flow, measurement, rules), `watch.html` (player for the video), shared style and language switch in
`page.css` and `page.js`, `fonts/`, `video/`. Both pages start with a link back to GitHub.

- Bilingual: German in the markup, English as a dictionary via `data-i18n`. A new text gets its English version right away.
- Readable from 360 px without sideways scrolling, light and dark, with a jump to the top. Before committing, check in the
  browser at 360 px and on the desktop. Nothing is loaded from other servers.
- Measured values come unchanged from `evals/measurement.json`; tests compare the handbook and `README.md` with it.
- New tool or rule → update the handbook in the same commit.
- Under every page, in `README.md` and `LICENSE`: "© 2026 Alexander Fuchs · Alle Rechte vorbehalten".
- The video is a real session with made-up data, waits sped up, the user name in the path blurred. One recording per language:
  `session.mp4` (German) and `session-en.mp4`, switched with the page.
