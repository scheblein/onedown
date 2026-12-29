import { describe, expect, it } from 'vitest';
import { markdownToOneNoteHtml } from '../src/lib/markdownToOneNote';
import {
  oneNotePageToMarkdown,
  type OneNoteParagraphNode,
} from '../src/lib/oneNoteToMarkdown';

/**
 * Simulates OneNote's internal storage by parsing emitted HTML into a simplified
 * OneNoteParagraphNode tree (one paragraph per block, recursive lists, tables, etc.).
 */
function simulateOneNoteFromHtml(html: string): OneNoteParagraphNode[] {
  const parser = new DOMParser();
  const doc = parser.parseFromString(html, 'text/html');
  const nodes: OneNoteParagraphNode[] = [];

  const listItemsToNodes = (
    listEl: Element,
    listType: 'Bullet' | 'Number'
  ): OneNoteParagraphNode[] => {
    const out: OneNoteParagraphNode[] = [];
    let idx = 1;
    for (const child of Array.from(listEl.children)) {
      if (child.tagName.toLowerCase() !== 'li') continue;
      const clone = child.cloneNode(true) as Element;
      const nestedLists = Array.from(clone.children).filter((el) =>
        ['ul', 'ol'].includes(el.tagName.toLowerCase())
      );
      nestedLists.forEach((n) => n.remove());

      const childNodes: OneNoteParagraphNode[] = [];
      for (const origChild of Array.from(child.children)) {
        const tag = origChild.tagName.toLowerCase();
        if (tag === 'ul') childNodes.push(...listItemsToNodes(origChild, 'Bullet'));
        if (tag === 'ol') childNodes.push(...listItemsToNodes(origChild, 'Number'));
      }

      out.push({
        type: 'richText',
        text: clone.textContent ?? '',
        html: clone.innerHTML,
        listType,
        listIndex: listType === 'Number' ? idx++ : undefined,
        children: childNodes,
      });
    }
    return out;
  };

  for (const el of Array.from(doc.body.children)) {
    const tag = el.tagName.toLowerCase();
    if (tag === 'ul') {
      nodes.push(...listItemsToNodes(el, 'Bullet'));
    } else if (tag === 'ol') {
      nodes.push(...listItemsToNodes(el, 'Number'));
    } else if (tag === 'table') {
      const trEls = Array.from(el.querySelectorAll('tr'));
      const is1x1 = trEls.length === 1 && trEls[0].querySelectorAll('td').length === 1;
      nodes.push({
        type: 'table',
        rows: trEls.map((tr) => ({
          cells: Array.from(tr.querySelectorAll('td')).map((td) => ({
            shadingColor: is1x1 ? '#F3F2F1' : undefined,
            paragraphs: [
              {
                type: 'richText',
                text: td.textContent ?? '',
                html: td.innerHTML,
                listType: 'None',
                children: [],
              },
            ],
          })),
        })),
        children: [],
      });
    } else {
      nodes.push({
        type: 'richText',
        text: el.textContent ?? '',
        html: el.outerHTML,
        listType: 'None',
        children: [],
      });
    }
  }

  return nodes;
}

describe('Markdown ↔ OneNote round-trip', () => {
  it('preserves document structure, formatting, lists, tasks, quotes, HR, tables, and code blocks', () => {
    const input = [
      '# Sprint Plan',
      '',
      'Summary with **bold**, *italic*, ~~old~~, inline `code`, and [docs](https://example.com).',
      '',
      '## Checklist',
      '',
      '- [x] Ship converter',
      '- [ ] Add extra polish',
      '- Parent item',
      '  - Nested item',
      '',
      '> Stay focused',
      '',
      '---',
      '',
      '| Item | Owner |',
      '| --- | --- |',
      '| Build | Alex |',
      '',
      '```js',
      'const a = 1;',
      '  console.log(a);',
      '```',
    ].join('\n');

    const converted = markdownToOneNoteHtml(input, { extractTitle: true });
    expect(converted.title).toBe('Sprint Plan');

    const snapshotParagraphs = simulateOneNoteFromHtml(converted.html);
    const roundTripped = oneNotePageToMarkdown({
      title: converted.title ?? '',
      contents: [
        {
          type: 'outline',
          left: 36,
          top: 90,
          isTitle: false,
          paragraphs: snapshotParagraphs,
        },
      ],
    });

    expect(roundTripped).toContain('# Sprint Plan');
    expect(roundTripped).toContain('**bold**');
    expect(roundTripped).toContain('*italic*');
    expect(roundTripped).toContain('~~old~~');
    expect(roundTripped).toContain('`code`');
    expect(roundTripped).toContain('[docs](https://example.com)');
    expect(roundTripped).toContain('## Checklist');
    expect(roundTripped).toContain('- [x] Ship converter');
    expect(roundTripped).toContain('- [ ] Add extra polish');
    expect(roundTripped).toContain('- Parent item\n  - Nested item');
    expect(roundTripped).toContain('> Stay focused');
    expect(roundTripped).toContain('---');
    expect(roundTripped).toContain('| **Item** | **Owner** |');
    expect(roundTripped).toContain('| Build | Alex |');
    expect(roundTripped).toContain('```\nconst a = 1;\n  console.log(a);\n```');
  });
});
