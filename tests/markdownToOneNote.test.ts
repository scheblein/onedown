import { describe, expect, it } from 'vitest';
import {
  looksLikeMarkdown,
  markdownToOneNoteHtml,
  sanitizeHref,
  sanitizeImageSrc,
} from '../src/lib/markdownToOneNote';

describe('markdownToOneNoteHtml', () => {
  it('renders headings, emphasis, bold, and strikethrough using OneNote-safe tags', () => {
    const md = '# Title\n\n## Sub\n\nHello **bold** *italic* ~~gone~~.';
    const result = markdownToOneNoteHtml(md);

    expect(result.html).toContain('<h1>Title</h1>');
    expect(result.html).toContain('<h2>Sub</h2>');
    expect(result.html).toContain('<b>bold</b>');
    expect(result.html).toContain('<i>italic</i>');
    expect(result.html).toContain('<del>gone</del>');
    expect(result.title).toBeUndefined();
  });

  it('extracts leading H1 title when extractTitle is true', () => {
    const md = '\n\n# My Page Title\n\nBody paragraph.';
    const result = markdownToOneNoteHtml(md, { extractTitle: true });

    expect(result.title).toBe('My Page Title');
    expect(result.html).not.toContain('<h1>');
    expect(result.html).toContain('<p>Body paragraph.</p>');
  });

  it('renders nested unordered and ordered lists and task lists without <input>', () => {
    const md = [
      '- Parent',
      '  - Child',
      '- [x] Done',
      '- [ ] Pending',
      '',
      '1. First',
      '2. Second',
    ].join('\n');
    const result = markdownToOneNoteHtml(md);

    expect(result.html).toContain('<ul>');
    expect(result.html).toContain('<ol>');
    expect(result.html).toContain('<li>Parent<ul><li>Child</li></ul></li>');
    expect(result.html).toContain('<li>☑ Done</li>');
    expect(result.html).toContain('<li>☐ Pending</li>');
    expect(result.html).not.toMatch(/<input\b/i);
  });

  it('renders GFM tables using only table/tr/td (no thead, tbody, or th)', () => {
    const md = [
      '| Name | Score |',
      '| --- | --- |',
      '| Alice | 100 |',
      '| Bob | 95 |',
    ].join('\n');
    const result = markdownToOneNoteHtml(md);

    expect(result.hasTables).toBe(true);
    expect(result.hasCodeBlocks).toBe(false);
    expect(result.tableHeaderRows).toEqual([['Name', 'Score']]);
    expect(result.html).toContain('<table><tr><td><b>Name</b></td><td><b>Score</b></td></tr>');
    expect(result.html).toContain('<tr><td>Alice</td><td>100</td></tr>');
    expect(result.html).not.toMatch(/<\/?(?:thead|tbody|th)\b/i);
  });

  it('renders fenced code blocks as 1x1 monospace tables with one <p> per line preserving indentation and blank lines', () => {
    const md = '```ts\nfunction hi() {\n\n  return "ok";\n}\n```';
    const result = markdownToOneNoteHtml(md);

    expect(result.hasCodeBlocks).toBe(true);
    expect(result.codeBlockMarkers).toEqual(['function hi() {']);
    expect(result.html).toContain(
      '<table><tr><td><p><span style="font-family:Courier New;">function hi() {</span></p><p><span style="font-family:Courier New;">&nbsp;</span></p><p><span style="font-family:Courier New;">&nbsp;&nbsp;return &quot;ok&quot;;</span></p><p><span style="font-family:Courier New;">}</span></p></td></tr></table>'
    );
    expect(result.html).not.toMatch(/<br\s*\/?>/i);
    expect(result.html).not.toMatch(/<\/?(?:pre|code)\b/i);
  });

  it('renders inline code, blockquotes, and horizontal rules without unsupported tags', () => {
    const md = 'Use `npm test`.\n\n> Quoted line\n\n---';
    const result = markdownToOneNoteHtml(md);

    expect(result.html).toContain(
      '<span style="font-family:Courier New;background-color:#f3f2f1;">npm test</span>'
    );
    expect(result.html).toContain('<p><i>▎ Quoted line</i></p>');
    expect(result.html).toContain('<p>──────────────────────────────</p>');
    expect(result.html).not.toMatch(/<\/?(?:code|pre|blockquote|hr)\b/i);
  });

  it('sanitizes unsafe URLs and escapes raw HTML blocks', () => {
    expect(sanitizeHref('javascript:alert(1)')).toBeNull();
    expect(sanitizeHref('  java\nscript:alert(1)')).toBeNull();
    expect(sanitizeHref('data:text/html,<script>')).toBeNull();
    expect(sanitizeHref('https://example.com')).toBe('https://example.com');
    expect(sanitizeHref('mailto:a@b.com')).toBe('mailto:a@b.com');

    expect(sanitizeImageSrc('javascript:alert(1)')).toBeNull();
    expect(sanitizeImageSrc('data:text/html;base64,abc')).toBeNull();
    expect(sanitizeImageSrc('data:image/png;base64,abc')).toBe('data:image/png;base64,abc');
    expect(sanitizeImageSrc('https://example.com/a.png')).toBe('https://example.com/a.png');

    const md = '<script>alert("xss")</script>\n\n[Click](javascript:alert(1))';
    const result = markdownToOneNoteHtml(md);
    expect(result.html).not.toContain('<script>');
    expect(result.html).not.toContain('href="javascript:');
    expect(result.html).toContain('&lt;script&gt;');
  });

  it('escapes HTML entities inside inline code and fenced code blocks without unescaping &amp;', () => {
    const md = 'Inline `<div class="x">&amp;</div>` and:\n\n```html\n<a href="x">&amp;</a>\n```';
    const result = markdownToOneNoteHtml(md);
    expect(result.html).toContain('&lt;div class=&quot;x&quot;&gt;&amp;amp;&lt;/div&gt;');
    expect(result.html).toContain('&lt;a href=&quot;x&quot;&gt;&amp;amp;&lt;/a&gt;');
  });
});

describe('looksLikeMarkdown', () => {
  it('detects common markdown constructs and ignores plain prose', () => {
    expect(looksLikeMarkdown('# Heading')).toBe(true);
    expect(looksLikeMarkdown('Some **bold** text')).toBe(true);
    expect(looksLikeMarkdown('- item 1\n- item 2')).toBe(true);
    expect(looksLikeMarkdown('| a | b |\n| --- | --- |\n| 1 | 2 |')).toBe(true);
    expect(looksLikeMarkdown('Just a plain sentence with nothing special.')).toBe(false);
    expect(looksLikeMarkdown('')).toBe(false);
  });
});
