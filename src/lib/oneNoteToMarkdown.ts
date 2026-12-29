export type OneNoteListType = 'None' | 'Bullet' | 'Number';

export interface OneNoteRichTextParagraph {
  type: 'richText';
  text: string;
  html: string;
  listType: OneNoteListType;
  listIndex?: number;
  headingLevel?: number;
  isQuote?: boolean;
  isCodeStyle?: boolean;
  children: OneNoteParagraphNode[];
}

export interface OneNoteTableCell {
  shadingColor?: string;
  paragraphs: OneNoteParagraphNode[];
}

export interface OneNoteTableRow {
  cells: OneNoteTableCell[];
}

export interface OneNoteTableParagraph {
  type: 'table';
  rows: OneNoteTableRow[];
  children: OneNoteParagraphNode[];
}

export interface OneNoteImageParagraph {
  type: 'image';
  description?: string;
  hyperlink?: string;
  base64?: string;
  children: OneNoteParagraphNode[];
}

export interface OneNoteOtherParagraph {
  type: 'other';
  children: OneNoteParagraphNode[];
}

export type OneNoteParagraphNode =
  | OneNoteRichTextParagraph
  | OneNoteTableParagraph
  | OneNoteImageParagraph
  | OneNoteOtherParagraph;

export interface OneNoteOutlineContent {
  type: 'outline';
  left: number;
  top: number;
  isTitle: boolean;
  paragraphs: OneNoteParagraphNode[];
}

export interface OneNoteImageContent {
  type: 'image';
  left: number;
  top: number;
  description?: string;
  hyperlink?: string;
  base64?: string;
}

export interface OneNoteOtherContent {
  type: 'other';
  left: number;
  top: number;
}

export type OneNoteContentNode =
  | OneNoteOutlineContent
  | OneNoteImageContent
  | OneNoteOtherContent;

export interface OneNotePageSnapshot {
  title: string;
  contents: OneNoteContentNode[];
}

export type IndentedLineFallback = 'bullet' | 'number' | 'plain';

export interface OneNoteToMarkdownOptions {
  /** Include the page title as a top-level `# Title` heading. Defaults to true. */
  includeTitle?: boolean;
  /** Embed base64 image data URIs when present. Defaults to false. */
  embedImages?: boolean;
  /** Fallback format for indented child paragraphs when OneNote returns no list metadata (e.g. OneNote on the Web). Defaults to `'bullet'`. */
  indentedFallback?: IndentedLineFallback;
}

const CODE_BG_COLORS = new Set(['#f3f2f1', '#f5f5f5', '#eeeeee', '#f4f4f4', '#f6f8fa']);
const INLINE_CODE_BG_RE =
  /^(?:#f3f2f1|#f5f5f5|rgb\(\s*243\s*,\s*242\s*,\s*241\s*\)|rgb\(\s*245\s*,\s*245\s*,\s*245\s*\))$/i;
const MONO_FAMILY_RE = /consolas|courier|monospace|menlo|monaco|fira\s*code|sf\s*mono/i;
const HR_LINE_RE = /^─{10,}$/;
const QUOTE_PREFIX_RE = /^▎\s?/;
const CHECKED_PREFIX_RE = /^☑\s+/;
const UNCHECKED_PREFIX_RE = /^☐\s+/;

function normalizeSpaces(str: string): string {
  return str.replace(/\u00a0/g, ' ');
}

function wrapInlineCode(content: string): string {
  const clean = normalizeSpaces(content);
  if (!clean) return '';
  if (clean.includes('`')) {
    const needsPad = clean.startsWith('`') || clean.endsWith('`');
    return needsPad ? `\`\` ${clean} \`\`` : `\`\`${clean}\`\``;
  }
  return `\`${clean}\``;
}

function hasStyleProp(styleAttr: string, prop: string, valueRe: RegExp): boolean {
  const decls = styleAttr.split(';');
  for (const decl of decls) {
    const colonIdx = decl.indexOf(':');
    if (colonIdx === -1) continue;
    const key = decl.slice(0, colonIdx).trim().toLowerCase();
    const val = decl.slice(colonIdx + 1).trim();
    if (key === prop && valueRe.test(val)) {
      return true;
    }
  }
  return false;
}

function hasCodeBackground(styleAttr: string): boolean {
  return (
    hasStyleProp(styleAttr, 'background-color', INLINE_CODE_BG_RE) ||
    hasStyleProp(styleAttr, 'background', INLINE_CODE_BG_RE)
  );
}

function isMonospaceElement(el: Element): boolean {
  const tag = el.tagName.toLowerCase();
  if (tag === 'code' || tag === 'pre' || tag === 'tt') return true;
  const style = el.getAttribute('style') ?? '';
  if (style && hasStyleProp(style, 'font-family', MONO_FAMILY_RE)) {
    return true;
  }
  return false;
}

function isInlineCodeElement(el: Element): boolean {
  if (isMonospaceElement(el)) return true;
  const tag = el.tagName.toLowerCase();
  if (tag === 'span') {
    const style = el.getAttribute('style') ?? '';
    if (style && hasCodeBackground(style)) {
      return true;
    }
  }
  return false;
}

export function detectListTypeFromHtml(html: string): OneNoteListType {
  if (!html || !html.trim()) return 'None';
  if (/<ol\b/i.test(html)) return 'Number';
  if (/<ul\b/i.test(html)) return 'Bullet';
  // OneNote sometimes emits list-style-type directly on <li> or inline wrapper
  const listStyleMatch = html.match(/list-style(?:-type)?\s*:\s*([^;"']+)/i);
  if (listStyleMatch) {
    const styleVal = listStyleMatch[1].trim().toLowerCase();
    if (/decimal|roman|alpha|latin|greek|armenian|georgian|leading-zero/.test(styleVal)) {
      return 'Number';
    }
    if (/disc|circle|square/.test(styleVal)) {
      return 'Bullet';
    }
  }
  return 'None';
}

function isHtmlEntirelyMonospace(html: string): boolean {
  if (!html || !html.trim()) return false;
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const body = doc.body;
  const textContent = normalizeSpaces(body.textContent ?? '').trim();
  if (!textContent) return false;

  const checkNode = (node: Node, inheritedMono: boolean): boolean => {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = normalizeSpaces(node.textContent ?? '').trim();
      return !txt || inheritedMono;
    }
    if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as Element;
      const tag = el.tagName.toLowerCase();
      if (tag === 'br') return true;
      const mono = inheritedMono || isMonospaceElement(el);
      for (const child of Array.from(el.childNodes)) {
        if (!checkNode(child, mono)) return false;
      }
      return true;
    }
    return true;
  };

  return checkNode(body, false);
}

interface ParsedRichText {
  markdown: string;
  headingLevel?: number;
}

function nodesToMarkdown(nodes: NodeListOf<ChildNode> | ChildNode[]): string {
  let out = '';
  for (const node of Array.from(nodes)) {
    out += nodeToMarkdown(node);
  }
  return out;
}

function wrapDelimiter(inner: string, delim: string): string {
  if (!inner) return '';
  const lead = inner.match(/^\s*/)?.[0] ?? '';
  const trail = inner.match(/\s*$/)?.[0] ?? '';
  const core = inner.trim();
  if (!core) return inner;
  return `${lead}${delim}${core}${delim}${trail}`;
}

function nodeToMarkdown(node: Node): string {
  if (node.nodeType === Node.TEXT_NODE) {
    return normalizeSpaces(node.textContent ?? '');
  }
  if (node.nodeType !== Node.ELEMENT_NODE) {
    return '';
  }

  const el = node as Element;
  const tag = el.tagName.toLowerCase();
  const style = el.getAttribute('style') ?? '';

  if (tag === 'br') {
    return '\n';
  }

  if (tag === 'img') {
    const alt = el.getAttribute('alt') ?? '';
    const src = el.getAttribute('src') ?? '';
    return src ? `![${alt}](${src})` : '';
  }

  if (tag === 'a') {
    const href = el.getAttribute('href') ?? '';
    const inner = nodesToMarkdown(el.childNodes).trim();
    if (!href) return inner;
    if (!inner || inner === href) return `<${href}>`;
    return `[${inner}](${href})`;
  }

  if (tag === 'code') {
    return wrapInlineCode(el.textContent ?? '');
  }

  // Handle inline monospace or code-shaded spans (OneNote Web strips font-family on inline spans)
  if (tag === 'span' && isInlineCodeElement(el)) {
    const raw = el.textContent ?? '';
    return wrapInlineCode(raw);
  }

  let content = nodesToMarkdown(el.childNodes);

  if (tag === 'b' || tag === 'strong') {
    return wrapDelimiter(content, '**');
  }
  if (tag === 'i' || tag === 'em') {
    return wrapDelimiter(content, '*');
  }
  if (tag === 'del' || tag === 's' || tag === 'strike') {
    return wrapDelimiter(content, '~~');
  }

  if (tag === 'span' || tag === 'font') {
    if (hasStyleProp(style, 'text-decoration', /line-through/i)) {
      content = wrapDelimiter(content, '~~');
    }
    if (hasStyleProp(style, 'font-style', /^italic|oblique/i)) {
      content = wrapDelimiter(content, '*');
    }
    if (hasStyleProp(style, 'font-weight', /^(bold|bolder|[6-9]00)$/i)) {
      content = wrapDelimiter(content, '**');
    }
    return content;
  }

  return content;
}

function parseRichTextHtml(html: string, fallbackText: string): ParsedRichText {
  if (!html || !html.trim()) {
    return { markdown: normalizeSpaces(fallbackText) };
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const body = doc.body;

  let headingLevel: number | undefined;
  const firstEl = body.children.length === 1 ? body.children[0] : null;
  if (firstEl) {
    const tag = firstEl.tagName.toLowerCase();
    const hMatch = tag.match(/^h([1-6])$/);
    if (hMatch) {
      headingLevel = Number(hMatch[1]);
    }
  } else {
    const headingEl = body.querySelector('h1, h2, h3, h4, h5, h6');
    if (headingEl && body.textContent?.trim() === headingEl.textContent?.trim()) {
      headingLevel = Number(headingEl.tagName[1]);
    }
  }

  const markdown = nodesToMarkdown(body.childNodes).trim();
  if (!markdown && fallbackText.trim()) {
    return { markdown: normalizeSpaces(fallbackText), headingLevel };
  }
  return { markdown, headingLevel };
}

function htmlToPlainLines(html: string, fallbackText: string): string {
  if (!html || !html.trim()) {
    const rawFallback = fallbackText === '\u00a0' ? '' : fallbackText;
    return normalizeSpaces(rawFallback);
  }
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const walk = (node: Node): string => {
    if (node.nodeType === Node.TEXT_NODE) {
      return node.textContent ?? '';
    }
    if (node.nodeType !== Node.ELEMENT_NODE) {
      return '';
    }
    const el = node as Element;
    const tag = el.tagName.toLowerCase();
    if (tag === 'br') return '\n';
    let inner = '';
    for (const child of Array.from(el.childNodes)) {
      inner += walk(child);
    }
    return inner;
  };
  const result = walk(doc.body);
  // Treat a single non-breaking space line (emitted for blank code lines) as empty
  if (result === '\u00a0') return '';
  if (result) {
    return result
      .split('\n')
      .map((line) => (line === '\u00a0' ? '' : normalizeSpaces(line)))
      .join('\n');
  }
  return fallbackText === '\u00a0' ? '' : normalizeSpaces(fallbackText);
}

function formatImageMarkdown(
  node: { description?: string; hyperlink?: string; base64?: string },
  embedImages: boolean
): string {
  const alt = (node.description ?? '').replace(/[\r\n]+/g, ' ').trim();
  if (embedImages && node.base64) {
    const src = node.base64.startsWith('data:')
      ? node.base64
      : `data:image/png;base64,${node.base64}`;
    return `![${alt}](${src})`;
  }
  if (node.hyperlink) {
    return `![${alt}](${node.hyperlink})`;
  }
  return `![${alt || 'image'}]()`;
}

function isCodeBlockTable(table: OneNoteTableParagraph): boolean {
  if (table.rows.length !== 1) return false;
  const row = table.rows[0];
  if (row.cells.length !== 1) return false;

  const cell = row.cells[0];
  const shading = (cell.shadingColor ?? '').trim().toLowerCase();
  if (shading && CODE_BG_COLORS.has(shading)) {
    return true;
  }

  // Fallback: check if all non-empty paragraphs inside the 1x1 cell are monospace
  const richParagraphs = cell.paragraphs.filter(
    (p): p is OneNoteRichTextParagraph =>
      p.type === 'richText' && normalizeSpaces(p.text).trim().length > 0
  );
  if (richParagraphs.length === 0) return false;

  return richParagraphs.every(
    (p) => p.isCodeStyle || isHtmlEntirelyMonospace(p.html)
  );
}

function tableToCodeBlock(table: OneNoteTableParagraph): string {
  const cell = table.rows[0].cells[0];
  const lines: string[] = [];
  for (const p of cell.paragraphs) {
    if (p.type === 'richText') {
      const line = htmlToPlainLines(p.html, p.text).replace(/[\r\n]+$/, '');
      lines.push(line);
    }
  }
  const code = lines.join('\n').replace(/\n+$/, '');
  const fence = code.includes('```') ? '````' : '```';
  return `${fence}\n${code}\n${fence}`;
}

function escapeTableCell(value: string): string {
  return value.replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>');
}

function tableToGfm(
  table: OneNoteTableParagraph,
  embedImages: boolean
): string {
  if (table.rows.length === 0) return '';

  const maxCols = Math.max(1, ...table.rows.map((r) => r.cells.length));
  const rowCellsMatrix = table.rows.map((row) => {
    const cells: string[] = [];
    for (let c = 0; c < maxCols; c++) {
      const cell = row.cells[c];
      if (!cell) {
        cells.push('');
        continue;
      }
      const parts: string[] = [];
      for (const p of cell.paragraphs) {
        if (p.type === 'richText') {
          const parsed = parseRichTextHtml(p.html, p.text);
          const trimmed = parsed.markdown.trim();
          if (trimmed) parts.push(trimmed);
        } else if (p.type === 'image') {
          parts.push(formatImageMarkdown(p, embedImages));
        }
      }
      cells.push(escapeTableCell(parts.join('<br>')));
    }
    return cells;
  });

  // Unwrap redundant whole-cell **...** on header row when every non-empty header cell is bold
  if (rowCellsMatrix.length > 0) {
    const headerRow = rowCellsMatrix[0];
    const nonEmptyHeaders = headerRow.filter((c) => c.trim().length > 0);
    const allBold =
      nonEmptyHeaders.length > 0 &&
      nonEmptyHeaders.every((c) => /^\*\*[^*][\s\S]*\*\*$/.test(c.trim()));
    if (allBold) {
      rowCellsMatrix[0] = headerRow.map((c) => {
        const trimmed = c.trim();
        return /^\*\*[^*][\s\S]*\*\*$/.test(trimmed)
          ? trimmed.slice(2, -2)
          : c;
      });
    }
  }

  const rowStrings = rowCellsMatrix.map((cells) => `| ${cells.join(' | ')} |`);

  const separator = `| ${Array(maxCols).fill('---').join(' | ')} |`;
  if (rowStrings.length === 1) {
    return `${rowStrings[0]}\n${separator}`;
  }
  return [rowStrings[0], separator, ...rowStrings.slice(1)].join('\n');
}

function unwrapItalicIfWhole(text: string): string {
  const trimmed = text.trim();
  if (
    trimmed.startsWith('*') &&
    trimmed.endsWith('*') &&
    !trimmed.startsWith('**') &&
    trimmed.length >= 2
  ) {
    return trimmed.slice(1, -1);
  }
  return trimmed;
}

function renderParagraphs(
  paragraphs: OneNoteParagraphNode[],
  listDepth: number,
  treeDepth: number,
  embedImages: boolean,
  indentedFallback: IndentedLineFallback
): string[] {
  const lines: string[] = [];
  let runningNumberIndex = 1;
  let lastWasNumber = false;
  const indent = '  '.repeat(listDepth);

  for (const para of paragraphs) {
    if (para.type === 'richText') {
      const parsed = parseRichTextHtml(para.html, para.text);
      const headingLevel = para.headingLevel ?? parsed.headingLevel;
      const rawLine = parsed.markdown.trim();

      if (!rawLine) {
        lastWasNumber = false;
        runningNumberIndex = 1;
        if (para.children.length === 0) {
          lines.push('');
        } else {
          // Preserve block separation without emitting an empty bullet/number for empty container paragraphs
          lines.push('');
          lines.push(
            ...renderParagraphs(
              para.children,
              listDepth,
              treeDepth + 1,
              embedImages,
              indentedFallback
            )
          );
        }
        continue;
      }

      const isHeading = Boolean(headingLevel && headingLevel >= 1 && headingLevel <= 6);
      const isHr = HR_LINE_RE.test(rawLine);
      const unwrapped = unwrapItalicIfWhole(rawLine);
      const isQuoteLine = Boolean(para.isQuote || QUOTE_PREFIX_RE.test(unwrapped));
      const isTask = CHECKED_PREFIX_RE.test(rawLine) || UNCHECKED_PREFIX_RE.test(rawLine);

      let effectiveListType: OneNoteListType;
      if (para.listType !== 'None') {
        effectiveListType = para.listType;
      } else if (treeDepth >= 1 && !isHeading && !isHr && !isQuoteLine) {
        if (isTask) {
          effectiveListType = 'Bullet';
        } else if (indentedFallback === 'bullet') {
          effectiveListType = 'Bullet';
        } else if (indentedFallback === 'number') {
          effectiveListType = 'Number';
        } else {
          effectiveListType = 'None';
        }
      } else {
        effectiveListType = 'None';
      }

      if (effectiveListType === 'Number') {
        const idx =
          typeof para.listIndex === 'number' && para.listIndex > 0
            ? para.listIndex
            : lastWasNumber
              ? runningNumberIndex + 1
              : 1;
        runningNumberIndex = idx;
        lastWasNumber = true;
        lines.push(`${indent}${idx}. ${rawLine}`);
      } else {
        lastWasNumber = false;
        runningNumberIndex = 1;

        if (effectiveListType === 'Bullet') {
          if (CHECKED_PREFIX_RE.test(rawLine)) {
            lines.push(`${indent}- [x] ${rawLine.replace(CHECKED_PREFIX_RE, '')}`);
          } else if (UNCHECKED_PREFIX_RE.test(rawLine)) {
            lines.push(`${indent}- [ ] ${rawLine.replace(UNCHECKED_PREFIX_RE, '')}`);
          } else {
            lines.push(`${indent}- ${rawLine}`);
          }
        } else if (isHeading && headingLevel) {
          // Strip wrapping bold if OneNote exported heading as bold text
          const cleanHeading = rawLine.replace(/^\*\*(.+)\*\*$/, '$1');
          lines.push(`${indent}${'#'.repeat(headingLevel)} ${cleanHeading}`);
        } else if (isHr) {
          lines.push(`${indent}---`);
        } else if (isQuoteLine) {
          const quoteText = unwrapped.replace(QUOTE_PREFIX_RE, '').trim();
          lines.push(`${indent}> ${quoteText}`);
        } else if (CHECKED_PREFIX_RE.test(rawLine)) {
          lines.push(`${indent}- [x] ${rawLine.replace(CHECKED_PREFIX_RE, '')}`);
        } else if (UNCHECKED_PREFIX_RE.test(rawLine)) {
          lines.push(`${indent}- [ ] ${rawLine.replace(UNCHECKED_PREFIX_RE, '')}`);
        } else {
          lines.push(`${indent}${rawLine}`);
        }
      }

      if (para.children.length > 0) {
        const nextListDepth = effectiveListType !== 'None' ? listDepth + 1 : listDepth;
        lines.push(
          ...renderParagraphs(
            para.children,
            nextListDepth,
            treeDepth + 1,
            embedImages,
            indentedFallback
          )
        );
      }
      continue;
    }

    lastWasNumber = false;
    runningNumberIndex = 1;

    if (para.type === 'table') {
      const tableMd = isCodeBlockTable(para)
        ? tableToCodeBlock(para)
        : tableToGfm(para, embedImages);
      if (tableMd) {
        lines.push('');
        lines.push(tableMd);
        lines.push('');
      }
      if (para.children.length > 0) {
        lines.push(
          ...renderParagraphs(
            para.children,
            listDepth,
            treeDepth + 1,
            embedImages,
            indentedFallback
          )
        );
      }
      continue;
    }

    if (para.type === 'image') {
      lines.push(`${indent}${formatImageMarkdown(para, embedImages)}`);
      if (para.children.length > 0) {
        lines.push(
          ...renderParagraphs(
            para.children,
            listDepth,
            treeDepth + 1,
            embedImages,
            indentedFallback
          )
        );
      }
      continue;
    }

    if (para.children.length > 0) {
      lines.push(
        ...renderParagraphs(
          para.children,
          listDepth,
          treeDepth + 1,
          embedImages,
          indentedFallback
        )
      );
    }
  }

  return lines;
}

function tidyBlankLines(lines: string[]): string {
  const result: string[] = [];
  let prevBlank = false;
  let prevList = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i];
    const isBlank = line.trim() === '';
    if (isBlank) {
      if (!prevBlank && result.length > 0) {
        result.push('');
      }
      prevBlank = true;
      continue;
    }

    const isList = /^\s*(?:[-*+]|\d+\.)\s+/.test(line);
    const isQuote = /^\s*>\s?/.test(line);

    if (result.length > 0 && !prevBlank) {
      const prevLine = result[result.length - 1];
      const prevQuote = /^\s*>\s?/.test(prevLine);

      // Add blank line between consecutive non-blank blocks except within a list or blockquote
      const keepTight = (prevList && isList) || (prevQuote && isQuote);
      if (!keepTight) {
        result.push('');
      }
    }

    result.push(line);
    prevBlank = false;
    prevList = isList;
  }

  return result.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

export function oneNotePageToMarkdown(
  snapshot: OneNotePageSnapshot,
  options: OneNoteToMarkdownOptions = {}
): string {
  const includeTitle = options.includeTitle !== false;
  const embedImages = options.embedImages === true;
  const indentedFallback: IndentedLineFallback = options.indentedFallback ?? 'bullet';

  const sections: string[] = [];

  if (includeTitle && snapshot.title.trim()) {
    sections.push(`# ${snapshot.title.trim()}`);
  }

  const bodyContents = snapshot.contents
    .filter((item) => !(item.type === 'outline' && item.isTitle))
    .slice()
    .sort((a, b) => (a.top !== b.top ? a.top - b.top : a.left - b.left));

  for (const content of bodyContents) {
    if (content.type === 'outline') {
      const rawLines = renderParagraphs(content.paragraphs, 0, 0, embedImages, indentedFallback);
      const md = tidyBlankLines(rawLines);
      if (md) {
        sections.push(md);
      }
    } else if (content.type === 'image') {
      sections.push(formatImageMarkdown(content, embedImages));
    }
  }

  return sections.join('\n\n').trim();
}

/**
 * Reconstruct raw pasted Markdown text from an outline's paragraph tree,
 * restoring indentation and list prefixes if OneNote auto-formatted pasted bullets/numbers.
 */
export function extractRawMarkdownFromOutline(
  paragraphs: OneNoteParagraphNode[]
): string {
  const lines: string[] = [];

  const walk = (nodes: OneNoteParagraphNode[], depth: number): void => {
    const indent = '  '.repeat(depth);
    let listNum = 1;
    let lastWasNumber = false;

    for (const node of nodes) {
      if (node.type === 'richText') {
        const text = normalizeSpaces(node.text ?? '');
        const trimmed = text.trim();

        if (!trimmed) {
          lastWasNumber = false;
          listNum = 1;
          lines.push('');
        } else if (node.listType === 'Bullet') {
          lastWasNumber = false;
          listNum = 1;
          const alreadyPrefixed = /^[-*+]\s+/.test(trimmed);
          lines.push(alreadyPrefixed ? `${indent}${trimmed}` : `${indent}- ${trimmed}`);
        } else if (node.listType === 'Number') {
          const idx =
            typeof node.listIndex === 'number' && node.listIndex > 0
              ? node.listIndex
              : lastWasNumber
                ? listNum + 1
                : 1;
          listNum = idx;
          lastWasNumber = true;
          const alreadyPrefixed = /^\d+\.\s+/.test(trimmed);
          lines.push(alreadyPrefixed ? `${indent}${trimmed}` : `${indent}${idx}. ${trimmed}`);
        } else {
          lastWasNumber = false;
          listNum = 1;
          // Preserve intentional leading spaces (e.g., indented code blocks or nested markdown)
          lines.push(depth > 0 ? `${indent}${text}` : text);
        }

        if (node.children.length > 0) {
          walk(node.children, depth + 1);
        }
      } else if (node.children.length > 0) {
        walk(node.children, depth + 1);
      }
    }
  };

  walk(paragraphs, 0);
  return lines.join('\n').replace(/\n+$/, '');
}
