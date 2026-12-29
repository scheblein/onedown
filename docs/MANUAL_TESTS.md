# Manual Smoke Tests (OneNote on the Web)

Automated unit and round-trip tests live in [`tests/`](../tests/) (`npm test`). Because OneNote on the Web has rendering and API quirks that jsdom cannot simulate, run these 5 manual checks live inside OneNote on the Web after major changes.

---

## Test 1: Paste onto a OneNote Page → 1-Click **Convert MD** (Home Ribbon)

1. Click inside a blank OneNote page body and paste this as plain text (`Cmd+Shift+V` / `Ctrl+Shift+V`):

```markdown
## Quick Standup Notes

Today we shipped **OneDown** with *in-place* conversion and ~~manual formatting~~ `auto-magic`.

- Finished GitHub Pages deployment
  - Verified `manifest.xml` upload
  - Tested ribbon buttons
- [x] Build Markdown converter
- [ ] Try exporting back to Markdown

> One-click formatting right from the Home tab.

---

Check the [repo](https://github.com/scheblein/onedown) for updates.
```

2. Leave your cursor in that outline and click **Home → Convert MD**.
3. Switch to **OneNote → MD**, leave **Indented lines (Web fallback)** on **Bullets (`- `)**, and click **Pull Active Page to Markdown**.

**Expected:**
- Heading, bold, italic, strikethrough, inline code (`Courier New` + light shading), nested bullets, `☑` / `☐` tasks, italic `▎` quote, divider line, and clickable link convert in place at the same position.
- Exporting back produces nested `- ` bullets, `- [x]` / `- [ ]` task items, `> One-click...`, `---` with blank lines above and below, and preserved inline code backticks.

---

## Test 2: Tables, Code Blocks, & `# H1` Title Extraction (Task Pane)

1. Open **Home → OneDown** → **MD → OneNote** tab.
2. Set **Insert target** to **New page in current section**, keep **Use leading `# H1` as page title** and **Apply native shading** checked (optionally toggle **Auto-insert on paste**).
3. Paste this into the editor (or click **Insert into OneNote**):

```markdown
# API Release Checklist

### Service Matrix

| Service | Owner | Latency | Status |
| --- | --- | --- | --- |
| Auth | Alex | 12ms | **Ready** |
| Billing | Sam | 45ms | *In QA* |
| Search | Jordan | 28ms | `Pending` |

### Sample Request

```typescript
async function fetchStatus(endpoint: string) {
  const res = await fetch(endpoint);
  if (!res.ok) {
    throw new Error(`HTTP ${res.status}`);
  }
  return res.json();
}
```

1. Run smoke tests
2. Tag `v1.0.0`
3. Announce in `#releases`
```

**Expected:**
- A new page titled **API Release Checklist** is created and activated with **no** `inactive page` error and **no** duplicate H1 in the body.
- The table has visible borders and a lightly shaded header row (`#F3F2F1`).
- The code block is a tight, single-spaced shaded 1×1 box in `Courier New` with exact 2-space and 4-space indentation.
- The numbered list renders as `1.`, `2.`, `3.` with inline code preserved.

---

## Test 3: **OneNote → MD** Export, Fallback Modes, & Round-Trip

1. Stay on the **API Release Checklist** page created in Test 2.
2. Switch to **OneNote → MD** and click **Pull Active Page to Markdown** three times—once with each **Indented lines (Web fallback)** option:
   - **Bullets (`- `)** *(default)*
   - **Numbered (`1. `)**
   - **Plain paragraphs**
3. Verify the action buttons: **Copy**, **Download .md**, and **Clear**.
4. Pull once with **Numbered (`1. `)** (or **Bullets (`- `)**), click **Send to MD → OneNote Editor**, set **Insert target** to **New outline below content**, and click **Insert into OneNote**.

**Expected:**
- Page title exports as `# API Release Checklist`.
- Table header row exports cleanly without redundant bolding: `| Service | Owner | Latency | Status |`.
- Inline code inside the table (`` `Pending` ``) and list (`` `v1.0.0` ``, `` `#releases` ``) keeps its backticks.
- Shaded 1×1 code box exports back as a fenced ```` ``` ```` code block with single line spacing (no extra blank lines between lines).
- **Bullets (`- `)** outputs `- Run smoke tests`...; **Numbered (`1. `)** outputs `1. Run smoke tests`...; **Plain paragraphs** outputs separate paragraphs separated by blank lines (not merged onto one line).
- **Copy**, **Download .md**, and **Clear** all work cleanly.
- Re-inserting with **New outline below content** places the second outline below the first with **no overlap**.

---

## Test 4: Mixed-Content In-Place Conversion (Non-Destructive Check)

1. On any page, insert a native OneNote **Table** (or paste an **Image**).
2. Press Enter right below it *inside the same outline* and paste this raw Markdown:

```markdown
### Notes Below Table

- First **bullet**
- Second *bullet*
```

3. Click **Home → Convert MD**.

**Expected:**
- Your original native table or image stays untouched while only the pasted Markdown paragraphs below it convert.

---

## Test 5: Paste in **Preview** Mode, Escaping, & Security Edge Cases

1. On the **MD → OneNote** tab, click **Clear**, then select the **Preview** tab (do **not** switch back to **Edit**).
2. Paste this directly while **Preview** is active:

```markdown
## Edge Cases

- Inline HTML tags in code: `<div class="x">&amp;</div>`
- Backticks inside code: ``use `backticks` safely``
- Unsafe link (should become plain text): [don't click](javascript:alert(1))
- Raw script tag (should render as escaped text): <script>alert("hi")</script>

| Expression | Notes |
| --- | --- |
| `a \| b` | Pipe inside table cell |
| `<T>` | Angle brackets |
```

3. Review the preview, then insert into OneNote.

**Expected:**
- Pasting while **Preview** is selected immediately populates and renders the preview (and triggers auto-insert if enabled).
- Inline code shows `<div class="x">&amp;</div>` literally (not decoded to `&`).
- Backticks inside code display cleanly.
- The `javascript:` link renders as plain text (`don't click`) with no clickable `href`.
- `<script>alert("hi")</script>` renders literally as escaped text.
- Pipe (`a | b`) and angle brackets (`<T>`) render cleanly inside the table.
