import { describe, expect, it } from 'vitest';
import {
  detectListTypeFromHtml,
  extractRawMarkdownFromOutline,
  oneNotePageToMarkdown,
  type OneNotePageSnapshot,
  type OneNoteParagraphNode,
} from '../src/lib/oneNoteToMarkdown';

describe('oneNotePageToMarkdown', () => {
  it('includes page title, skips title outlines, and sorts outlines by (top, left)', () => {
    const snapshot: OneNotePageSnapshot = {
      title: 'Meeting Notes',
      contents: [
        {
          type: 'outline',
          left: 36,
          top: 20,
          isTitle: true,
          paragraphs: [
            { type: 'richText', text: 'Meeting Notes', html: '<p>Meeting Notes</p>', listType: 'None', children: [] },
          ],
        },
        {
          type: 'outline',
          left: 200,
          top: 100,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: 'Right block', html: '<p>Right block</p>', listType: 'None', children: [] },
          ],
        },
        {
          type: 'outline',
          left: 36,
          top: 100,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: 'Left block', html: '<p>Left block</p>', listType: 'None', children: [] },
          ],
        },
        {
          type: 'outline',
          left: 36,
          top: 300,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: 'Bottom block', html: '<p>Bottom block</p>', listType: 'None', children: [] },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot);
    expect(md).toBe('# Meeting Notes\n\nLeft block\n\nRight block\n\nBottom block');

    const mdNoTitle = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(mdNoTitle).toBe('Left block\n\nRight block\n\nBottom block');
  });

  it('converts rich text HTML tags and inline styles to Markdown', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: 'Section', html: '<h2>Section</h2>', listType: 'None', children: [] },
            {
              type: 'richText',
              text: 'Bold Italic Strike Code Link',
              html: '<p><span style="font-weight:bold">Bold</span> <span style="font-style:italic">Italic</span> <span style="text-decoration:line-through">Strike</span> <span style="font-family:Consolas,monospace;background-color:#f3f2f1;">a`b</span> <a href="https://example.com">Link</a></p>',
              listType: 'None',
              children: [],
            },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(md).toContain('## Section');
    expect(md).toContain('**Bold** *Italic* ~~Strike~~ ``a`b`` [Link](https://example.com)');
  });

  it('converts nested bullet, numbered, and task lists', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            {
              type: 'richText',
              text: 'Top',
              html: '<p>Top</p>',
              listType: 'Bullet',
              children: [
                { type: 'richText', text: 'Nested', html: '<p>Nested</p>', listType: 'Bullet', children: [] },
              ],
            },
            { type: 'richText', text: '☑ Done', html: '<p>☑ Done</p>', listType: 'Bullet', children: [] },
            { type: 'richText', text: '☐ Todo', html: '<p>☐ Todo</p>', listType: 'Bullet', children: [] },
            { type: 'richText', text: 'One', html: '<p>One</p>', listType: 'Number', listIndex: 1, children: [] },
            { type: 'richText', text: 'Two', html: '<p>Two</p>', listType: 'Number', listIndex: 2, children: [] },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(md).toContain('- Top\n  - Nested');
    expect(md).toContain('- [x] Done');
    expect(md).toContain('- [ ] Todo');
    expect(md).toContain('1. One\n2. Two');
  });

  it('converts blockquotes and horizontal rules back to Markdown syntax', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: '▎ Hello quote', html: '<p><i>▎ Hello quote</i></p>', listType: 'None', children: [] },
            { type: 'richText', text: '──────────────────────────────', html: '<p>──────────────────────────────</p>', listType: 'None', children: [] },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(md).toBe('> Hello quote\n\n---');
  });

  it('adds blank lines around horizontal rules when followed by a paragraph', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: 'Before rule', html: '<p>Before rule</p>', listType: 'None', children: [] },
            { type: 'richText', text: '──────────────────────────────', html: '<p>──────────────────────────────</p>', listType: 'None', children: [] },
            { type: 'richText', text: 'After rule', html: '<p>Check the <a href="https://example.com">repo</a>.</p>', listType: 'None', children: [] },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(md).toBe('Before rule\n\n---\n\nCheck the [repo](https://example.com).');
  });

  it('separates consecutive plain paragraphs with blank lines while keeping lists and quotes tight', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            { type: 'richText', text: 'Run smoke tests', html: '<p>Run smoke tests</p>', listType: 'None', children: [] },
            { type: 'richText', text: 'Tag v1.0.0', html: '<p>Tag <span style="font-family:Courier New">v1.0.0</span></p>', listType: 'None', children: [] },
            { type: 'richText', text: 'Announce in #releases', html: '<p>Announce in <span style="font-family:Courier New">#releases</span></p>', listType: 'None', children: [] },
            {
              type: 'richText',
              text: 'Item 1',
              html: '<p>Item 1</p>',
              listType: 'Bullet',
              children: [
                { type: 'richText', text: 'Nested', html: '<p>Nested</p>', listType: 'Bullet', children: [] },
              ],
            },
            { type: 'richText', text: 'Item 2', html: '<p>Item 2</p>', listType: 'Bullet', children: [] },
            { type: 'richText', text: '▎ Quote A', html: '<p><i>▎ Quote A</i></p>', listType: 'None', children: [] },
            { type: 'richText', text: '▎ Quote B', html: '<p><i>▎ Quote B</i></p>', listType: 'None', children: [] },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(md).toBe(
      [
        'Run smoke tests',
        '',
        'Tag `v1.0.0`',
        '',
        'Announce in `#releases`',
        '',
        '- Item 1',
        '  - Nested',
        '- Item 2',
        '',
        '> Quote A',
        '> Quote B',
      ].join('\n')
    );
  });

  it('converts 1x1 shaded or monospace tables to fenced code blocks and data tables to GFM', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            {
              type: 'table',
              rows: [
                {
                  cells: [
                    {
                      shadingColor: '#F3F2F1',
                      paragraphs: [
                        {
                          type: 'richText',
                          text: 'const x = 1;',
                          html: '<p><span style="font-family:Consolas;">const x = 1;<br/>&nbsp;&nbsp;return x;</span></p>',
                          listType: 'None',
                          children: [],
                        },
                      ],
                    },
                  ],
                },
              ],
              children: [],
            },
            {
              type: 'table',
              rows: [
                {
                  cells: [
                    { paragraphs: [{ type: 'richText', text: 'Col A', html: '<p><b>Col A</b></p>', listType: 'None', children: [] }] },
                    { paragraphs: [{ type: 'richText', text: 'Col B', html: '<p><b>Col B</b></p>', listType: 'None', children: [] }] },
                  ],
                },
                {
                  cells: [
                    { paragraphs: [{ type: 'richText', text: 'a | b', html: '<p>a | b</p>', listType: 'None', children: [] }] },
                    {
                      paragraphs: [
                        { type: 'richText', text: 'line1', html: '<p>line1</p>', listType: 'None', children: [] },
                        { type: 'richText', text: 'line2', html: '<p>line2</p>', listType: 'None', children: [] },
                      ],
                    },
                  ],
                },
              ],
              children: [],
            },
          ],
        },
      ],
    };

    const md = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(md).toContain('```\nconst x = 1;\n  return x;\n```');
    expect(md).toContain('| Col A | Col B |');
    expect(md).toContain('| --- | --- |');
    expect(md).toContain('| a \\| b | line1<br>line2 |');
  });

  it('converts images with optional base64 embedding', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'image',
          left: 0,
          top: 0,
          description: 'Logo',
          hyperlink: 'https://example.com/logo.png',
          base64: 'AAA=',
        },
      ],
    };

    expect(oneNotePageToMarkdown(snapshot, { embedImages: false })).toBe(
      '![Logo](https://example.com/logo.png)'
    );
    expect(oneNotePageToMarkdown(snapshot, { embedImages: true })).toBe(
      '![Logo](data:image/png;base64,AAA=)'
    );
  });

  it('converts inline code spans with only background-color (when OneNote strips font-family)', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            {
              type: 'richText',
              text: 'Pending and Ready',
              html: '<p><span style="background-color:#f3f2f1">Pending</span> and <span style="background-color: rgb(243, 242, 241)">Ready</span></p>',
              listType: 'None',
              children: [],
            },
          ],
        },
      ],
    };

    expect(oneNotePageToMarkdown(snapshot, { includeTitle: false })).toBe(
      '`Pending` and `Ready`'
    );
  });

  it('handles children attached beneath a table or heading according to indentedFallback while respecting real metadata', () => {
    const snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 0,
          top: 0,
          isTitle: false,
          paragraphs: [
            {
              type: 'richText',
              text: 'Heading',
              html: '<h2>Heading</h2>',
              listType: 'None',
              children: [
                {
                  type: 'richText',
                  text: 'Paragraph under heading',
                  html: '<p>Paragraph under heading</p>',
                  listType: 'None',
                  children: [],
                },
              ],
            },
            {
              type: 'table',
              rows: [
                {
                  cells: [
                    {
                      shadingColor: '#F3F2F1',
                      paragraphs: [
                        { type: 'richText', text: 'const a = 1;', html: '<p>const a = 1;</p>', listType: 'None', children: [] },
                        { type: 'richText', text: '\u00a0', html: '<p>&nbsp;</p>', listType: 'None', children: [] },
                        { type: 'richText', text: 'const b = 2;', html: '<p>const b = 2;</p>', listType: 'None', children: [] },
                      ],
                    },
                  ],
                },
              ],
              children: [
                {
                  type: 'richText',
                  text: 'Run smoke tests',
                  html: '<p>Run smoke tests</p>',
                  listType: 'Number',
                  listIndex: 1,
                  children: [],
                },
                {
                  type: 'richText',
                  text: 'Tag release',
                  html: '<p>Tag release</p>',
                  listType: 'Number',
                  listIndex: 2,
                  children: [],
                },
              ],
            },
          ],
        },
      ],
    };

    // With plain fallback: no synthetic bullet on 'Paragraph under heading', real Number list still wins
    const mdPlain = oneNotePageToMarkdown(snapshot, {
      includeTitle: false,
      indentedFallback: 'plain',
    });
    expect(mdPlain).toContain('## Heading\n\nParagraph under heading');
    expect(mdPlain).toContain('```\nconst a = 1;\n\nconst b = 2;\n```');
    expect(mdPlain).toContain('\n1. Run smoke tests\n2. Tag release');
    expect(mdPlain).not.toContain('  1. Run smoke tests');

    // With default bullet fallback: real Number list still renders as 1./2., missing metadata becomes bullet
    const mdBullet = oneNotePageToMarkdown(snapshot, { includeTitle: false });
    expect(mdBullet).toContain('## Heading\n\n- Paragraph under heading');
    expect(mdBullet).toContain('\n1. Run smoke tests\n2. Tag release');
  });

  it('supports indentedFallback modes (bullet, number, plain) on OneNote Web trees with null list metadata', () => {
    const test1Snapshot: OneNotePageSnapshot = {
      title: 'Test 1',
      contents: [
        {
          type: 'outline',
          left: 36,
          top: 90,
          isTitle: false,
          paragraphs: [
            {
              type: 'richText',
              text: 'Intro paragraph',
              html: '<p>Intro paragraph</p>',
              listType: 'None',
              children: [
                {
                  type: 'richText',
                  text: 'Finished GitHub Pages deployment',
                  html: '<p>Finished GitHub Pages deployment</p>',
                  listType: 'None',
                  children: [
                    {
                      type: 'richText',
                      text: 'Verified manifest.xml upload',
                      html: '<p>Verified <span style="font-family:Courier New">manifest.xml</span> upload</p>',
                      listType: 'None',
                      children: [],
                    },
                    {
                      type: 'richText',
                      text: 'Tested ribbon buttons',
                      html: '<p>Tested ribbon buttons</p>',
                      listType: 'None',
                      children: [],
                    },
                  ],
                },
                {
                  type: 'richText',
                  text: '☑ Build Markdown converter',
                  html: '<p>☑ Build Markdown converter</p>',
                  listType: 'None',
                  children: [],
                },
                {
                  type: 'richText',
                  text: '☐ Try exporting back to Markdown',
                  html: '<p>☐ Try exporting back to Markdown</p>',
                  listType: 'None',
                  children: [],
                },
              ],
            },
          ],
        },
      ],
    };

    expect(oneNotePageToMarkdown(test1Snapshot, { indentedFallback: 'bullet' })).toBe(
      [
        '# Test 1',
        '',
        'Intro paragraph',
        '',
        '- Finished GitHub Pages deployment',
        '  - Verified `manifest.xml` upload',
        '  - Tested ribbon buttons',
        '- [x] Build Markdown converter',
        '- [ ] Try exporting back to Markdown',
      ].join('\n')
    );

    const test3Snapshot: OneNotePageSnapshot = {
      title: '',
      contents: [
        {
          type: 'outline',
          left: 36,
          top: 90,
          isTitle: false,
          paragraphs: [
            {
              type: 'table',
              rows: [
                {
                  cells: [
                    {
                      shadingColor: '#F3F2F1',
                      paragraphs: [
                        { type: 'richText', text: 'const ok = true;', html: '<p>const ok = true;</p>', listType: 'None', children: [] },
                      ],
                    },
                  ],
                },
              ],
              children: [
                { type: 'richText', text: 'Run smoke tests', html: '<p>Run smoke tests</p>', listType: 'None', children: [] },
                { type: 'richText', text: 'Tag v1.0.0', html: '<p>Tag <span style="font-family:Courier New">v1.0.0</span></p>', listType: 'None', children: [] },
                { type: 'richText', text: 'Announce in #releases', html: '<p>Announce in <span style="font-family:Courier New">#releases</span></p>', listType: 'None', children: [] },
              ],
            },
            // Empty container paragraph like OneNote Web emits before manually typed bullets
            {
              type: 'richText',
              text: '',
              html: '',
              listType: 'None',
              children: [
                { type: 'richText', text: 'Banana', html: '<p>Banana</p>', listType: 'None', children: [] },
                { type: 'richText', text: '', html: '', listType: 'None', children: [] },
              ],
            },
          ],
        },
      ],
    };

    expect(
      oneNotePageToMarkdown(test3Snapshot, { includeTitle: false, indentedFallback: 'bullet' })
    ).toBe(
      [
        '```',
        'const ok = true;',
        '```',
        '',
        '- Run smoke tests',
        '- Tag `v1.0.0`',
        '- Announce in `#releases`',
        '',
        '- Banana',
      ].join('\n')
    );

    expect(
      oneNotePageToMarkdown(test3Snapshot, { includeTitle: false, indentedFallback: 'number' })
    ).toBe(
      [
        '```',
        'const ok = true;',
        '```',
        '',
        '1. Run smoke tests',
        '2. Tag `v1.0.0`',
        '3. Announce in `#releases`',
        '',
        '1. Banana',
      ].join('\n')
    );

    expect(
      oneNotePageToMarkdown(test3Snapshot, { includeTitle: false, indentedFallback: 'plain' })
    ).toBe(
      [
        '```',
        'const ok = true;',
        '```',
        '',
        'Run smoke tests',
        '',
        'Tag `v1.0.0`',
        '',
        'Announce in `#releases`',
        '',
        'Banana',
      ].join('\n')
    );
  });
});

describe('detectListTypeFromHtml', () => {
  it('detects ordered and unordered list tags and list-style-type as fallback', () => {
    expect(detectListTypeFromHtml('<ol><li>Item</li></ol>')).toBe('Number');
    expect(detectListTypeFromHtml('<ul><li>Item</li></ul>')).toBe('Bullet');
    expect(detectListTypeFromHtml('<li style="list-style-type:decimal">Item</li>')).toBe('Number');
    expect(detectListTypeFromHtml('<li style="list-style-type:disc">Item</li>')).toBe('Bullet');
    expect(detectListTypeFromHtml('<p>Plain paragraph</p>')).toBe('None');
  });
});

describe('extractRawMarkdownFromOutline', () => {
  it('restores indentation, spaces, and list prefixes for pasted Markdown', () => {
    const paragraphs: OneNoteParagraphNode[] = [
      { type: 'richText', text: '# Title', html: '', listType: 'None', children: [] },
      { type: 'richText', text: '', html: '', listType: 'None', children: [] },
      {
        type: 'richText',
        text: 'Item A',
        html: '',
        listType: 'Bullet',
        children: [
          { type: 'richText', text: 'Nested B', html: '', listType: 'Bullet', children: [] },
        ],
      },
      { type: 'richText', text: 'Step one', html: '', listType: 'Number', listIndex: 1, children: [] },
      { type: 'richText', text: '\u00a0\u00a0indented code', html: '', listType: 'None', children: [] },
    ];

    expect(extractRawMarkdownFromOutline(paragraphs)).toBe(
      ['# Title', '', '- Item A', '  - Nested B', '1. Step one', '  indented code'].join('\n')
    );
  });
});
