# OneDown

**Convert Markdown into native OneNote formatting — and export OneNote pages back to Markdown — right inside OneNote on the Web.**

[Download manifest.xml](https://scheblein.github.io/onedown/manifest.xml) · [Try Interactive Preview](https://scheblein.github.io/onedown/taskpane.html) · [Report an Issue](https://github.com/scheblein/onedown/issues)

---

## Install in OneNote on the Web

1. Download **[manifest.xml](https://scheblein.github.io/onedown/manifest.xml)**.
2. Open [OneNote on the Web](https://www.onenote.com) and open any notebook page.
3. Go to **Insert → Add-ins** (or **More Add-ins**) → **My Add-ins**.
4. Click **Upload My Add-in**, select `manifest.xml`, and click **Upload**.

Two buttons will appear on the **Home** tab:
- **OneDown** — opens the side pane.
- **Convert MD** — converts Markdown pasted on the page in one click.

> *Tip:* OneNote on the Web stores uploaded add-ins in your browser's local storage. If you clear your browser data or switch browsers, just upload `manifest.xml` again.

---

## How to Use

### 1. Convert Markdown pasted straight onto a page (1-click)
Paste raw Markdown onto any OneNote page, keep your cursor in that text block, and click **Home → Convert MD** (or **Convert Page** inside the OneDown pane). OneDown replaces the raw Markdown with native OneNote formatting in place — and leaves existing tables or images untouched.

### 2. Paste, preview & insert from the OneDown pane
Open **Home → OneDown** on the **MD → OneNote** tab:
- Paste into either **Edit** or **Preview** mode.
- Turn on **Auto-insert on paste** to send Markdown straight into your active page as soon as you paste it.
- Choose where content goes: **At cursor / active outline**, **New outline below content**, **Replace active page body**, or **New page in current section** (optionally using a leading `# H1` as the page title).

### 3. Export a OneNote page to Markdown
Switch to the **OneNote → MD** tab and click **Pull Active Page to Markdown**:
- Optionally include the page title as `# H1` or embed images.
- Choose how indented lines should export via **Indented lines (Web fallback)**: **Bullets (`- `)** (default), **Numbered (`1. `)**, or **Plain paragraphs**.
- **Copy**, **Download .md**, **Clear**, or send the output back to the editor for round-tripping.

---

## Supported Formatting

| Formatting | MD → OneNote | OneNote → MD |
| --- | :---: | :---: |
| Headings (`H1`–`H6`) | Yes | Yes |
| Bold, italic, strikethrough | Yes | Yes |
| Links & images | Yes | Yes |
| Bullet, numbered & nested lists | Yes | Yes (see note below) |
| Task checkboxes | Yes (`☑` / `☐`) | Yes (`- [x]` / `- [ ]`) |
| Tables (with shaded headers) | Yes | Yes |
| Code blocks (shaded, indentation preserved) | Yes | Yes |
| Inline code | Yes | Yes |
| Blockquotes | Yes | Yes |
| Horizontal rules | Yes | Yes |
| Leading `# H1` as page title | Optional | Optional |

---

## Privacy

OneDown runs 100% client-side in your browser via GitHub Pages. There is no server, no account, and no analytics — your notes never leave OneNote or your device.

---

## Good to Know (OneNote on the Web)

- **Why isn't typing/pasting converted automatically?** OneNote on the Web doesn't let add-ins watch live typing or paste events inside the page canvas. Use **Home → Convert MD** after pasting, or turn on **Auto-insert on paste** in the OneDown pane.
- **Lists when exporting from OneNote Web:** OneNote on the Web doesn't tell add-ins whether a list item is bulleted or numbered, so OneDown uses the **Indented lines (Web fallback)** dropdown (**Bullets** by default, or **Numbered** / **Plain**). Task checkboxes (`☑` / `☐`) always export as `- [x]` / `- [ ]`.
- **Ribbon tooltips:** Rich multi-line hover tooltips only appear in desktop OneNote; OneNote on the Web shows only short button labels.

---

## Self-Hosting & Development

Want to fork OneDown, customize it, or run it locally?

- **Fork & deploy:** Update the `https://scheblein.github.io/onedown/` URLs in `manifest.xml` and `scripts/validate-manifest.mjs`, push to `main`, and set **Settings → Pages → Source** to **GitHub Actions**.
- **Run locally:**
  ```bash
  npm install
  npm run dev              # HTTPS dev server at https://localhost:3000/
  ```
  Visit `https://localhost:3000/taskpane.html` once to trust the local certificate, then upload `manifest.dev.xml` in OneNote on the Web.
- **Checks & build:**
  ```bash
  npm run typecheck         # TypeScript check
  npm run validate:manifest # Validate manifests, versions, and icon assets
  npm test                  # Run Vitest unit & round-trip tests
  npm run build             # Build production bundle into dist/
  ```
- **Manual smoke tests:** See [docs/MANUAL_TESTS.md](docs/MANUAL_TESTS.md) for the live OneNote on the Web checklist.

---

## License

MIT — see [LICENSE](LICENSE).
