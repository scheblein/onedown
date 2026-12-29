# OneDown

An Office Add-in for **OneNote on the Web** that converts GitHub-Flavored Markdown into native OneNote formatting and converts OneNote pages back to Markdown — hosted completely free on **GitHub Pages** with zero backend.

## Why not automatic paste conversion?

OneNote's Office Add-in JavaScript API does not expose paste, typing, or selection-change events (`DocumentSelectionChanged` is not supported in OneNote). That means an add-in cannot intercept `Ctrl+V` / `Cmd+V` directly inside the OneNote canvas.

OneDown provides the two closest frictionless alternatives:

1. **Paste onto a OneNote page → 1-click convert**: Paste raw Markdown straight into OneNote, then click the **Convert MD** button on the **Home** tab (or **Convert Page** inside the task pane) to replace it with native OneNote formatting in place.
2. **Auto-insert on paste** (Task Pane): Open the **OneDown** task pane, toggle **Auto-insert on paste**, and pasting Markdown into the editor immediately converts and inserts it into the active OneNote page.

## Features

| Feature | MD → OneNote | OneNote → MD |
| --- | :---: | :---: |
| Headings (`H1`–`H6`) | Yes (`<h1>`–`<h6>`) | Yes (`#`–`######`) |
| Bold, italic, strikethrough | Yes (`<b>`, `<i>`, `<del>`) | Yes (`**`, `*`, `~~`) |
| Links & images | Yes (sanitized URLs) | Yes (optional base64 embed) |
| Bullet, numbered & nested lists | Yes (`<ul>`, `<ol>`, `<li>`) | Yes (`- `, `1. `, 2-space indent) |
| Task lists | Yes (`☐` / `☑` Unicode boxes) | Yes (`- [ ]` / `- [x]`) |
| GFM Tables | Yes (`<table><tr><td>` + optional header shading) | Yes (pipe-escaped GFM) |
| Fenced code blocks | Yes (1×1 monospace table + optional shading) | Yes (```` ``` ```` fences) |
| Inline code | Yes (styled monospace `<span>`) | Yes (`` `code` ``) |
| Blockquotes | Yes (italic `▎ ` prefix) | Yes (`> quote`) |
| Horizontal rules | Yes (box-drawing rule line) | Yes (`---`) |
| Leading `# H1` → Page title | Optional | Optional |

> **OneNote HTML subset:** `markdownToOneNoteHtml` intentionally avoids tags that OneNote's JS API strips or rejects (`<thead>`, `<tbody>`, `<th>`, `<pre>`, `<code>`, `<blockquote>`, `<hr>`, `<input>`) and escapes raw HTML blocks to prevent broken output or XSS.
>
> **OneNote on the Web platform notes:**
> - `Paragraph.getParagraphInfo()` currently returns `null` in OneNote on the Web and `RichText.getHtml()` omits `<ol>`/`<ul>`/`<li>` wrappers, so native bulleted and numbered lists cannot be distinguished via the JS API. However, OneNote Web still preserves paragraph nesting depth, so **OneNote → MD** provides an **Indented lines (Web fallback)** selector (`Bullets (- )` default, `Numbered (1. )`, or `Plain paragraphs`). Real list metadata always takes precedence whenever the host returns it, and task checkboxes (`☑`/`☐`) always export as `- [x]`/`- [ ]`.
> - OneNote on the Web ignores `<Supertip><Description>` on custom ribbon buttons (full rich tooltips appear in desktop Office only).

## Hosting via GitHub Pages

1. Push this repository to `main`.
2. In GitHub, go to **Settings → Pages**.
3. Under **Build and deployment**, set **Source** to **GitHub Actions**.
4. The workflow in `.github/workflows/deploy.yml` runs typecheck, manifest validation, tests, builds `dist/`, and publishes to:
   - Landing page: `https://scheblein.github.io/onedown/`
   - Manifest download: `https://scheblein.github.io/onedown/manifest.xml`
   - Task pane preview: `https://scheblein.github.io/onedown/taskpane.html`

> If you fork this repository under a different GitHub username or repo name, update the `https://scheblein.github.io/onedown/` URLs in `manifest.xml` and `scripts/validate-manifest.mjs`.

## Sideloading into OneNote on the Web

1. Download `manifest.xml` from `https://scheblein.github.io/onedown/manifest.xml` (or directly from this repo).
2. Open [OneNote on the Web](https://www.onenote.com) and open any notebook page.
3. Go to **Insert → Add-ins** (or **File / More Add-ins**) → **My Add-ins**.
4. Click **Upload My Add-in**, select `manifest.xml`, and click **Upload**.
5. Two buttons appear in the **OneDown** group on the **Home** tab:
   - **OneDown** — opens the task pane.
   - **Convert MD** — converts pasted Markdown in the active outline (or entire page) in one click.

> Note: Sideloaded manifests on OneNote on the Web are stored in browser local storage. Clearing cookies/storage or switching browsers requires uploading `manifest.xml` again.

## Local Development

```bash
npm install
npm run dev              # HTTPS dev server at https://localhost:3000/ (via @vitejs/plugin-basic-ssl)
```

For local sideloading, trust the self-signed certificate by visiting `https://localhost:3000/taskpane.html` once in your browser, then upload `manifest.dev.xml` to OneNote on the Web.

### Useful Scripts

```bash
npm run typecheck         # TypeScript strict check
npm run validate:manifest # Validate manifest.xml & manifest.dev.xml structure and assets
npm test                  # Run Vitest unit & round-trip tests
npm run build             # Production build + copy manifest.xml into dist/
npm run icons             # Regenerate public/assets/icon-*.png using pure Node + zlib
```

## License

MIT — see [LICENSE](LICENSE).
