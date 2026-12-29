import type { OneNotePageSnapshot } from '../lib/oneNoteToMarkdown';

export const SAMPLE_MARKDOWN = `# Project Kickoff Notes

Welcome to **OneDown**! Paste any *GitHub-Flavored Markdown* here to convert it into native OneNote formatting.

## Agenda

- Review timeline and milestones
- Assign owners for each track
  - Design & prototyping
  - Backend integration
- Confirm launch checklist

## Action Items

- [x] Register OneNote add-in manifest
- [ ] Share updated spec with team
- [ ] Schedule Friday demo

## Status Summary

| Track | Owner | Status |
| --- | --- | --- |
| Frontend | Alex | On Track |
| API | Jordan | In Review |
| Docs | Sam | Ready |

## Quick Snippet

\`\`\`ts
export function greet(name: string): string {
  return \`Hello, \${name}!\`;
}
\`\`\`

> Tip: Use inline \`code\`, ~~strikethrough~~, or [Markdown links](https://github.com/scheblein/onedown).

---

Final note after the divider.
`;

export function createDemoPageSnapshot(): OneNotePageSnapshot {
  return {
    title: 'Sample OneNote Page',
    contents: [
      {
        type: 'outline',
        left: 36,
        top: 90,
        isTitle: false,
        paragraphs: [
          {
            type: 'richText',
            text: 'Overview',
            html: '<h2>Overview</h2>',
            listType: 'None',
            headingLevel: 2,
            children: [],
          },
          {
            type: 'richText',
            text: 'This is a demo page showing how OneDown exports native OneNote content back to Markdown.',
            html: '<p>This is a <b>demo page</b> showing how <i>OneDown</i> exports native OneNote content back to <span style="font-family:Consolas,monospace;background-color:#f3f2f1;">Markdown</span>.</p>',
            listType: 'None',
            children: [],
          },
          {
            type: 'richText',
            text: 'Key highlights:',
            html: '<p>Key highlights:</p>',
            listType: 'None',
            children: [],
          },
          {
            type: 'richText',
            text: 'Supports headings, bold, italic, and links',
            html: '<p>Supports headings, bold, italic, and <a href="https://github.com/scheblein/onedown">links</a></p>',
            listType: 'Bullet',
            children: [
              {
                type: 'richText',
                text: 'Preserves nested list indentation',
                html: '<p>Preserves nested list indentation</p>',
                listType: 'Bullet',
                children: [],
              },
            ],
          },
          {
            type: 'richText',
            text: '☑ Shipped Task Pane UI',
            html: '<p>☑ Shipped Task Pane UI</p>',
            listType: 'Bullet',
            children: [],
          },
          {
            type: 'richText',
            text: '☐ Try sideloading in OneNote on the Web',
            html: '<p>☐ Try sideloading in OneNote on the Web</p>',
            listType: 'Bullet',
            children: [],
          },
          {
            type: 'table',
            rows: [
              {
                cells: [
                  {
                    shadingColor: '#F3F2F1',
                    paragraphs: [{ type: 'richText', text: 'Feature', html: '<p><b>Feature</b></p>', listType: 'None', children: [] }],
                  },
                  {
                    shadingColor: '#F3F2F1',
                    paragraphs: [{ type: 'richText', text: 'Supported', html: '<p><b>Supported</b></p>', listType: 'None', children: [] }],
                  },
                ],
              },
              {
                cells: [
                  {
                    paragraphs: [{ type: 'richText', text: 'Tables', html: '<p>Tables</p>', listType: 'None', children: [] }],
                  },
                  {
                    paragraphs: [{ type: 'richText', text: 'Yes', html: '<p>Yes</p>', listType: 'None', children: [] }],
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
                  {
                    shadingColor: '#F3F2F1',
                    paragraphs: [
                      {
                        type: 'richText',
                        text: 'const mode = "OneNote -> MD";\nconsole.log(mode);',
                        html: '<p><span style="font-family:Consolas,monospace;">const mode = "OneNote -&gt; MD";<br/>console.log(mode);</span></p>',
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
        ],
      },
    ],
  };
}
