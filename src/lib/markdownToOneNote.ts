import { Marked, type RendererObject, type Token, type Tokens } from 'marked';

export interface MarkdownToOneNoteOptions {
  /** If true and the first non-whitespace token is an H1 heading, extract it as `title` and omit it from `html`. */
  extractTitle?: boolean;
  /** If true, include a language label line at the top of fenced code blocks when specified. */
  includeCodeLanguageHeader?: boolean;
}

export interface OneNoteConversionResult {
  /** HTML strictly conforming to the OneNote JS API supported subset. */
  html: string;
  /** Extracted H1 title if `extractTitle` was enabled and a leading H1 existed. */
  title?: string;
  /** True if the converted output contains any data table (non-code-block). */
  hasTables: boolean;
  /** True if the converted output contains any fenced code block (rendered as a 1x1 table). */
  hasCodeBlocks: boolean;
  /** First-line markers for fenced code blocks (helps optional post-insert cell shading). */
  codeBlockMarkers: string[];
  /** Header row plain-text cells for data tables (helps optional post-insert header shading). */
  tableHeaderRows: string[][];
}

const HR_MARKER = '──────────────────────────────';
const MONO_FONT = 'Courier New';

export function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function unescapeHtmlEntities(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#x27;/gi, "'")
    .replace(/&nbsp;/g, ' ')
    .replace(/&amp;/g, '&');
}

function stripTags(html: string): string {
  return unescapeHtmlEntities(html.replace(/<[^>]+>/g, '')).trim();
}

export function sanitizeHref(raw: string | null | undefined): string | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;
  // Block dangerous schemes (including whitespace/control-char obfuscated ones)
  const normalized = trimmed.replace(/[\u0000-\u001F\s]+/g, '').toLowerCase();
  if (
    normalized.startsWith('javascript:') ||
    normalized.startsWith('vbscript:') ||
    normalized.startsWith('data:')
  ) {
    return null;
  }
  if (
    trimmed.startsWith('http://') ||
    trimmed.startsWith('https://') ||
    trimmed.startsWith('mailto:') ||
    trimmed.startsWith('#') ||
    trimmed.startsWith('/') ||
    trimmed.startsWith('./') ||
    trimmed.startsWith('../') ||
    !/^[a-z][a-z0-9+.-]*:/i.test(trimmed)
  ) {
    return trimmed;
  }
  return null;
}

export function sanitizeImageSrc(raw: string | null | undefined): string | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;
  const normalized = trimmed.replace(/[\u0000-\u001F\s]+/g, '').toLowerCase();
  if (
    normalized.startsWith('http://') ||
    normalized.startsWith('https://') ||
    normalized.startsWith('data:image/')
  ) {
    return trimmed;
  }
  return null;
}

function formatCodeParagraphs(code: string): string {
  const normalized = code.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const lines = normalized.split('\n');
  // Emit one <p> per line (OneNote Web inflates <br/> inside <td> into extra blank lines)
  return lines
    .map((line) => {
      if (line.length === 0) {
        return `<p><span style="font-family:${MONO_FONT};">&nbsp;</span></p>`;
      }
      const escaped = escapeHtml(line);
      const withSpaces = escaped
        .replace(/^ +/, (spaces) => '&nbsp;'.repeat(spaces.length))
        .replace(/ {2,}/g, (spaces) => '&nbsp;'.repeat(spaces.length));
      return `<p><span style="font-family:${MONO_FONT};">${withSpaces}</span></p>`;
    })
    .join('');
}

function inlineTokensToPlainText(tokens: Token[] | undefined): string {
  if (!tokens) return '';
  let out = '';
  for (const token of tokens) {
    if ('tokens' in token && Array.isArray(token.tokens)) {
      out += inlineTokensToPlainText(token.tokens);
    } else if ('text' in token && typeof token.text === 'string') {
      out += unescapeHtmlEntities(token.text);
    } else if ('raw' in token && typeof token.raw === 'string') {
      out += unescapeHtmlEntities(token.raw);
    }
  }
  return out.trim();
}

export function markdownToOneNoteHtml(
  markdown: string,
  options: MarkdownToOneNoteOptions = {}
): OneNoteConversionResult {
  const normalizedInput = markdown.replace(/\r\n/g, '\n').replace(/\r/g, '\n');

  let hasTables = false;
  let hasCodeBlocks = false;
  const codeBlockMarkers: string[] = [];
  const tableHeaderRows: string[][] = [];
  let extractedTitle: string | undefined;

  const markedInstance = new Marked({
    gfm: true,
    breaks: false,
  });

  const renderer: RendererObject = {
    heading(this, { tokens, depth }: Tokens.Heading): string {
      const clampedDepth = Math.min(Math.max(depth, 1), 6);
      const inner = this.parser.parseInline(tokens);
      return `<h${clampedDepth}>${inner}</h${clampedDepth}>\n`;
    },

    paragraph(this, { tokens }: Tokens.Paragraph): string {
      const inner = this.parser.parseInline(tokens);
      return `<p>${inner}</p>\n`;
    },

    strong(this, { tokens }: Tokens.Strong): string {
      return `<b>${this.parser.parseInline(tokens)}</b>`;
    },

    em(this, { tokens }: Tokens.Em): string {
      return `<i>${this.parser.parseInline(tokens)}</i>`;
    },

    del(this, { tokens }: Tokens.Del): string {
      return `<del>${this.parser.parseInline(tokens)}</del>`;
    },

    codespan({ text }: Tokens.Codespan): string {
      // In marked v15, Tokens.Codespan.text is already raw (do not unescape HTML entities)
      return `<span style="font-family:${MONO_FONT};background-color:#f3f2f1;">${escapeHtml(text)}</span>`;
    },

    code({ text, lang }: Tokens.Code): string {
      hasCodeBlocks = true;
      const cleanLang = (lang ?? '').trim().split(/\s+/)[0] ?? '';
      const rawCode = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
      const firstLine = rawCode.split('\n')[0]?.trim() ?? '';
      if (options.includeCodeLanguageHeader && cleanLang) {
        codeBlockMarkers.push(cleanLang);
      } else {
        codeBlockMarkers.push(firstLine);
      }

      const headerHtml =
        options.includeCodeLanguageHeader && cleanLang
          ? `<p><span style="font-family:${MONO_FONT};color:#605e5c;"><b>${escapeHtml(cleanLang)}</b></span></p>`
          : '';
      const bodyHtml = formatCodeParagraphs(rawCode);

      return `<table><tr><td>${headerHtml}${bodyHtml}</td></tr></table>\n`;
    },

    blockquote(this, { tokens }: Tokens.Blockquote): string {
      const innerHtml = this.parser.parse(tokens).trim();
      // Convert inner block HTML into lines prefixed with `▎ ` in italics for clean OneNote display & round-tripping
      const lines: string[] = [];
      const blockMatches = innerHtml.match(/<(?:p|h[1-6]|li)[^>]*>[\s\S]*?<\/(?:p|h[1-6]|li)>/gi);
      if (blockMatches && blockMatches.length > 0) {
        for (const block of blockMatches) {
          const content = block
            .replace(/^<(?:p|h[1-6]|li)[^>]*>/i, '')
            .replace(/<\/(?:p|h[1-6]|li)>$/i, '')
            .trim();
          const splitLines = content.split(/<br\s*\/?>|\n/i);
          for (const part of splitLines) {
            const trimmed = part.trim();
            if (trimmed) {
              lines.push(`<p><i>▎ ${trimmed}</i></p>`);
            }
          }
        }
      } else if (innerHtml) {
        const plain = innerHtml.split(/<br\s*\/?>|\n/i);
        for (const part of plain) {
          const trimmed = part.trim();
          if (trimmed) {
            lines.push(`<p><i>▎ ${trimmed}</i></p>`);
          }
        }
      }
      return lines.length > 0 ? `${lines.join('\n')}\n` : '';
    },

    list(this, token: Tokens.List): string {
      const tag = token.ordered ? 'ol' : 'ul';
      const body = token.items.map((item) => this.listitem(item)).join('');
      return `<${tag}>${body}</${tag}>\n`;
    },

    listitem(this, item: Tokens.ListItem): string {
      let checkboxPrefix = '';
      if (item.task) {
        checkboxPrefix = item.checked ? '☑ ' : '☐ ';
      }

      // Render child tokens cleanly without wrapping direct text in extra <p> inside <li>
      let content = '';
      for (const child of item.tokens) {
        if (child.type === 'checkbox') {
          continue;
        }
        if (child.type === 'list') {
          content += this.list(child as Tokens.List).trimEnd();
        } else if (child.type === 'text') {
          const textToken = child as Tokens.Text;
          if (textToken.tokens) {
            content += this.parser.parseInline(textToken.tokens);
          } else {
            content += escapeHtml(textToken.text);
          }
        } else if (child.type === 'paragraph') {
          const pToken = child as Tokens.Paragraph;
          content += this.parser.parseInline(pToken.tokens);
        } else {
          content += this.parser.parse([child]).trim();
        }
      }

      return `<li>${checkboxPrefix}${content}</li>`;
    },

    checkbox(): string {
      // Handled in listitem using Unicode ballot boxes (OneNote strips <input>)
      return '';
    },

    table(this, token: Tokens.Table): string {
      hasTables = true;
      const headerCells: string[] = [];
      const headerRowHtml = token.header
        .map((cell) => {
          const cellInner = this.parser.parseInline(cell.tokens);
          headerCells.push(stripTags(cellInner));
          return `<td><b>${cellInner}</b></td>`;
        })
        .join('');
      tableHeaderRows.push(headerCells);

      const bodyRowsHtml = token.rows
        .map((row) => {
          const cellsHtml = row
            .map((cell) => `<td>${this.parser.parseInline(cell.tokens)}</td>`)
            .join('');
          return `<tr>${cellsHtml}</tr>`;
        })
        .join('');

      return `<table><tr>${headerRowHtml}</tr>${bodyRowsHtml}</table>\n`;
    },

    tablerow({ text }: Tokens.TableRow): string {
      return `<tr>${text}</tr>`;
    },

    tablecell(this, token: Tokens.TableCell): string {
      const inner = this.parser.parseInline(token.tokens);
      return token.header ? `<td><b>${inner}</b></td>` : `<td>${inner}</td>`;
    },

    hr(): string {
      return `<p>${HR_MARKER}</p>\n`;
    },

    br(): string {
      return '<br/>';
    },

    link(this, { href, title, tokens }: Tokens.Link): string {
      const text = this.parser.parseInline(tokens);
      const safeHref = sanitizeHref(href);
      if (!safeHref) {
        return text;
      }
      const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
      return `<a href="${escapeHtml(safeHref)}"${titleAttr}>${text}</a>`;
    },

    image({ href, title, text }: Tokens.Image): string {
      const safeSrc = sanitizeImageSrc(href);
      if (!safeSrc) {
        const label = text ? `[image: ${escapeHtml(text)}]` : '[image]';
        return `<span>${label}</span>`;
      }
      const altAttr = text ? ` alt="${escapeHtml(text)}"` : '';
      const titleAttr = title ? ` title="${escapeHtml(title)}"` : '';
      return `<img src="${escapeHtml(safeSrc)}"${altAttr}${titleAttr}/>`;
    },

    html({ text }: Tokens.HTML | Tokens.Tag): string {
      // Escape raw HTML so unsafe tags (<script>, <iframe>, <style>, etc.) never reach OneNote
      const trimmed = text.trim();
      if (!trimmed) return '';
      return escapeHtml(text);
    },

    text(this, token: Tokens.Text | Tokens.Escape): string {
      if ('tokens' in token && token.tokens) {
        return this.parser.parseInline(token.tokens);
      }
      return escapeHtml(unescapeHtmlEntities(token.text));
    },
  };

  markedInstance.use({ renderer });

  const tokens = markedInstance.lexer(normalizedInput);

  if (options.extractTitle) {
    const firstContentIdx = tokens.findIndex((t) => t.type !== 'space');
    if (firstContentIdx !== -1 && tokens[firstContentIdx].type === 'heading') {
      const hToken = tokens[firstContentIdx] as Tokens.Heading;
      if (hToken.depth === 1) {
        extractedTitle = inlineTokensToPlainText(hToken.tokens);
        tokens.splice(firstContentIdx, 1);
      }
    }
  }

  const html = markedInstance.parser(tokens).trim();

  return {
    html,
    title: extractedTitle,
    hasTables,
    hasCodeBlocks,
    codeBlockMarkers,
    tableHeaderRows,
  };
}

/**
 * Heuristic check to detect whether plain text contains Markdown syntax.
 */
export function looksLikeMarkdown(text: string): boolean {
  const trimmed = text.trim();
  if (!trimmed) return false;
  const patterns = [
    /^#{1,6}\s+\S/m, // Headings
    /```[\s\S]*?```/, // Fenced code blocks
    /^\s*[-*+]\s+\[[ xX]\]\s+/m, // Task lists
    /^\s*[-*+]\s+\S/m, // Bullet lists
    /^\s*\d+\.\s+\S/m, // Ordered lists
    /^\s*>\s+\S/m, // Blockquotes
    /^\s*\|?.+\|.+\n\s*\|?\s*:?-{2,}:?\s*\|/m, // GFM tables
    /\[[^\]]+\]\([^)]+\)/, // Links
    /\*\*[^*\n]+\*\*/, // Bold
    /`[^`\n]+`/, // Inline code
    /^\s*---+\s*$/m, // Horizontal rule
  ];
  return patterns.some((re) => re.test(trimmed));
}
