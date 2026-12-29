import {
  looksLikeMarkdown,
  markdownToOneNoteHtml,
} from '../lib/markdownToOneNote';
import {
  detectListTypeFromHtml,
  extractRawMarkdownFromOutline,
  oneNotePageToMarkdown,
  type OneNoteContentNode,
  type OneNoteListType,
  type OneNotePageSnapshot,
  type OneNoteParagraphNode,
  type OneNoteTableCell,
  type OneNoteTableRow,
  type OneNoteToMarkdownOptions,
} from '../lib/oneNoteToMarkdown';
import { createDemoPageSnapshot } from './mockOneNoteService';

export type InsertTarget =
  | 'active-outline'
  | 'new-outline'
  | 'replace-page'
  | 'new-page';

export interface InsertMarkdownOptions {
  target: InsertTarget;
  extractTitle?: boolean;
  applyNativeStyling?: boolean;
  includeCodeLanguageHeader?: boolean;
}

export interface InsertMarkdownResult {
  title?: string;
  targetUsed: InsertTarget;
  demoMode: boolean;
  previewHtml: string;
}

export type InPlaceConvertScope = 'auto' | 'active-outline' | 'entire-page';

export interface InPlaceConvertOptions {
  scope: InPlaceConvertScope;
  applyNativeStyling?: boolean;
  includeCodeLanguageHeader?: boolean;
}

export interface InPlaceConvertResult {
  convertedOutlines: number;
  convertedParagraphs: number;
  demoMode: boolean;
  message: string;
}

export interface ReadPageResult {
  snapshot: OneNotePageSnapshot;
  markdown: string;
  demoMode: boolean;
}

export function isRunningInOneNote(): boolean {
  try {
    return (
      typeof Office !== 'undefined' &&
      typeof OneNote !== 'undefined' &&
      Boolean(Office.context) &&
      Office.context.host === Office.HostType.OneNote
    );
  } catch {
    return false;
  }
}

function supportsApi18(): boolean {
  try {
    return Boolean(
      Office.context?.requirements?.isSetSupported?.('OneNoteApi', '1.8')
    );
  } catch {
    return false;
  }
}

function mapParagraphStyle(style: unknown): {
  headingLevel?: number;
  isQuote?: boolean;
  isCodeStyle?: boolean;
} {
  if (typeof OneNote === 'undefined' || !('ParagraphStyle' in OneNote)) {
    return {};
  }
  const ps = OneNote.ParagraphStyle;
  switch (style) {
    case ps.heading1:
      return { headingLevel: 1 };
    case ps.heading2:
      return { headingLevel: 2 };
    case ps.heading3:
      return { headingLevel: 3 };
    case ps.heading4:
      return { headingLevel: 4 };
    case ps.heading5:
      return { headingLevel: 5 };
    case ps.heading6:
      return { headingLevel: 6 };
    case ps.quote:
      return { isQuote: true };
    case ps.code:
      return { isCodeStyle: true };
    default:
      return {};
  }
}

function readInfoField(
  obj: Record<string, unknown>,
  camelKey: string,
  pascalKey: string
): unknown {
  if (camelKey in obj && obj[camelKey] !== undefined) return obj[camelKey];
  if (pascalKey in obj && obj[pascalKey] !== undefined) return obj[pascalKey];
  return undefined;
}

export function normalizeParagraphListInfo(
  info: unknown,
  html: string
): { listType: OneNoteListType; listIndex?: number } {
  let listType: OneNoteListType = 'None';
  let listIndex: number | undefined;

  let payload: unknown = info;

  // Handle JSON-stringified or plain-string payloads from Office.js runtimes
  if (typeof payload === 'string') {
    const trimmed = payload.trim();
    if (trimmed.startsWith('{')) {
      try {
        payload = JSON.parse(trimmed);
      } catch {
        // Fall through to string matching below
      }
    }
    if (typeof payload === 'string') {
      if (/number|decimal|roman|alpha|ordered/i.test(payload)) {
        listType = 'Number';
      } else if (/bullet|disc|circle|square|unordered/i.test(payload)) {
        listType = 'Bullet';
      }
    }
  }

  // Unwrap nested { value: ... } if present
  if (
    payload &&
    typeof payload === 'object' &&
    'value' in payload &&
    (payload as Record<string, unknown>).value !== undefined
  ) {
    const inner = (payload as Record<string, unknown>).value;
    if (inner && typeof inner === 'object') {
      payload = inner;
    } else if (typeof inner === 'string') {
      return normalizeParagraphListInfo(inner, html);
    }
  }

  if (payload && typeof payload === 'object') {
    const rec = payload as Record<string, unknown>;
    const rawListType =
      readInfoField(rec, 'listType', 'ListType') ??
      readInfoField(rec, 'type', 'Type') ??
      readInfoField(rec, 'listStyle', 'ListStyle');
    const rawNumberType = readInfoField(rec, 'numberType', 'NumberType');
    const rawBulletType = readInfoField(rec, 'bulletType', 'BulletType');
    const rawIndex = readInfoField(rec, 'index', 'Index');
    const rawIsNumbered = readInfoField(rec, 'isNumbered', 'IsNumbered');
    const rawIsBullet = readInfoField(rec, 'isBullet', 'IsBullet');

    if (typeof rawIndex === 'number' && Number.isFinite(rawIndex) && rawIndex > 0) {
      listIndex = rawIndex;
    }

    const oneNoteListType =
      typeof OneNote !== 'undefined' ? OneNote.ListType : undefined;

    if (oneNoteListType && rawListType === oneNoteListType.number) {
      listType = 'Number';
    } else if (oneNoteListType && rawListType === oneNoteListType.bullet) {
      listType = 'Bullet';
    } else if (typeof rawListType === 'string') {
      if (/number|decimal|roman|alpha|ordered/i.test(rawListType)) listType = 'Number';
      else if (/bullet|disc|circle|square|unordered/i.test(rawListType)) listType = 'Bullet';
    } else if (typeof rawListType === 'number') {
      if (rawListType === 1) listType = 'Number';
      else if (rawListType === 2) listType = 'Bullet';
    }

    if (listType === 'None' && rawIsNumbered === true) {
      listType = 'Number';
    } else if (listType === 'None' && rawIsBullet === true) {
      listType = 'Bullet';
    }

    if (listType === 'None' && rawNumberType !== undefined && rawNumberType !== null) {
      const numStr = String(rawNumberType).trim();
      if (numStr && !/^(none|0)$/i.test(numStr)) {
        listType = /bullet/i.test(numStr) ? 'Bullet' : 'Number';
      }
    }

    if (listType === 'None' && rawBulletType !== undefined && rawBulletType !== null) {
      const bulStr = String(rawBulletType).trim();
      if (bulStr && !/^(none|0)$/i.test(bulStr)) {
        listType = 'Bullet';
      }
    }
  }

  if (listType === 'None' && html) {
    listType = detectListTypeFromHtml(html);
  }

  return { listType, listIndex };
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

function isInactivePageError(err: unknown): boolean {
  const message = err instanceof Error ? err.message : String(err);
  return /inactive\s+page|page\s+contents.*inactive/i.test(message);
}

async function estimateNextOutlineTop(
  context: OneNote.RequestContext,
  page: OneNote.Page
): Promise<number> {
  const contents = page.contents;
  contents.load('items');
  await context.sync();

  if (contents.items.length === 0) {
    return 90;
  }

  for (const item of contents.items) {
    item.load('id,type,left,top');
  }
  await context.sync();

  const isTitleMap = new Map<string, OfficeExtension.ClientResult<boolean>>();
  const bodyItems: OneNote.PageContent[] = [];
  for (const item of contents.items) {
    if (item.type === OneNote.PageContentType.outline) {
      isTitleMap.set(item.id, item.outline.isTitle());
    }
  }
  if (isTitleMap.size > 0) {
    await context.sync();
  }

  for (const item of contents.items) {
    if (
      item.type === OneNote.PageContentType.outline &&
      isTitleMap.get(item.id)?.value
    ) {
      continue;
    }
    bodyItems.push(item);
  }

  if (bodyItems.length === 0) {
    return 90;
  }

  const outlineParagraphs = new Map<string, OneNote.ParagraphCollection>();
  for (const item of bodyItems) {
    if (item.type === OneNote.PageContentType.outline) {
      item.outline.paragraphs.load('items');
      outlineParagraphs.set(item.id, item.outline.paragraphs);
    }
  }
  if (outlineParagraphs.size > 0) {
    await context.sync();
  }

  const tableEntries: { table: OneNote.Table; outlineId: string }[] = [];
  for (const [outlineId, paras] of outlineParagraphs.entries()) {
    for (const para of paras.items) {
      para.load('type,paragraphs');
    }
    if (paras.items.length > 0) {
      void outlineId;
    }
  }
  if (outlineParagraphs.size > 0) {
    await context.sync();
  }

  for (const [outlineId, paras] of outlineParagraphs.entries()) {
    for (const para of paras.items) {
      if (para.type === OneNote.ParagraphType.table) {
        para.table.load('rowCount,columnCount,rows');
        tableEntries.push({ table: para.table, outlineId });
      }
    }
  }
  if (tableEntries.length > 0) {
    await context.sync();
    const oneByOneTables: OneNote.Table[] = [];
    for (const { table } of tableEntries) {
      if (table.rowCount === 1 && table.columnCount === 1) {
        table.rows.load('items');
        oneByOneTables.push(table);
      }
    }
    if (oneByOneTables.length > 0) {
      await context.sync();
      for (const table of oneByOneTables) {
        const firstRow = table.rows.items[0];
        if (firstRow) firstRow.cells.load('items');
      }
      await context.sync();
      for (const table of oneByOneTables) {
        const firstCell = table.rows.items[0]?.cells.items[0];
        if (firstCell) firstCell.paragraphs.load('items');
      }
      await context.sync();
    }
  }

  let maxBottom = 0;
  for (const item of bodyItems) {
    const top = typeof item.top === 'number' ? item.top : 90;
    let estimatedHeight = 100;

    if (item.type === OneNote.PageContentType.image) {
      estimatedHeight = 240;
    } else if (item.type === OneNote.PageContentType.outline) {
      const paras = outlineParagraphs.get(item.id);
      if (paras) {
        let sum = 0;
        for (const para of paras.items) {
          if (para.type === OneNote.ParagraphType.table) {
            const t = para.table;
            if (t.rowCount === 1 && t.columnCount === 1) {
              const cellParaCount =
                t.rows.items?.[0]?.cells.items?.[0]?.paragraphs.items?.length ?? 1;
              sum += Math.max(1, cellParaCount) * 22 + 28;
            } else {
              sum += Math.max(1, t.rowCount) * 30 + 24;
            }
          } else if (para.type === OneNote.ParagraphType.image) {
            sum += 240;
          } else {
            const childCount = para.paragraphs.items?.length ?? 0;
            sum += 22 + childCount * 20;
          }
        }
        estimatedHeight = Math.max(100, sum);
      }
    }

    maxBottom = Math.max(maxBottom, top + estimatedHeight);
  }

  return Math.max(90, Math.round(maxBottom + 28));
}

async function readParagraphCollection(
  context: OneNote.RequestContext,
  collection: OneNote.ParagraphCollection,
  options: { embedImages: boolean; includeStyles: boolean; includeRichHtml: boolean }
): Promise<OneNoteParagraphNode[]> {
  collection.load('items');
  await context.sync();

  if (collection.items.length === 0) {
    return [];
  }

  for (const para of collection.items) {
    para.load('id,type,paragraphs');
  }
  await context.sync();

  const htmlResults = new Map<string, OfficeExtension.ClientResult<string>>();
  const infoResults = new Map<string, OfficeExtension.ClientResult<OneNote.ParagraphInfo>>();
  const imageBase64Results = new Map<string, OfficeExtension.ClientResult<string>>();

  for (const para of collection.items) {
    if (para.type === OneNote.ParagraphType.richText) {
      const rt = para.richText;
      rt.load(options.includeStyles ? 'text,style' : 'text');
      if (options.includeRichHtml) {
        htmlResults.set(para.id, rt.getHtml());
      }
      infoResults.set(para.id, para.getParagraphInfo());
    } else if (para.type === OneNote.ParagraphType.table) {
      para.table.load('rows');
    } else if (para.type === OneNote.ParagraphType.image) {
      para.image.load('description,hyperlink');
      if (options.embedImages) {
        imageBase64Results.set(para.id, para.image.getBase64Image());
      }
    }
  }
  await context.sync();

  const nodes: OneNoteParagraphNode[] = [];
  for (const para of collection.items) {
    const children =
      para.paragraphs.items && para.paragraphs.items.length > 0
        ? await readParagraphCollection(context, para.paragraphs, options)
        : [];

    if (para.type === OneNote.ParagraphType.richText) {
      const info = infoResults.get(para.id)?.value;
      const html = htmlResults.get(para.id)?.value ?? '';
      const { listType, listIndex } = normalizeParagraphListInfo(info, html);
      const styleMeta = options.includeStyles
        ? mapParagraphStyle(para.richText.style)
        : {};
      if (options.includeRichHtml) {
        console.info('[OneDown] Pull debug:', {
          text: para.richText.text ?? '',
          html,
          rawInfo: info,
          listType,
          listIndex,
        });
      }
      nodes.push({
        type: 'richText',
        text: para.richText.text ?? '',
        html,
        listType,
        listIndex,
        ...styleMeta,
        children,
      });
      continue;
    }

    if (para.type === OneNote.ParagraphType.table) {
      const table = para.table;
      table.rows.load('items');
      await context.sync();

      for (const row of table.rows.items) {
        row.cells.load('items');
      }
      await context.sync();

      for (const row of table.rows.items) {
        for (const cell of row.cells.items) {
          cell.load('shadingColor');
        }
      }
      await context.sync();

      const rows: OneNoteTableRow[] = [];
      for (const row of table.rows.items) {
        const cells: OneNoteTableCell[] = [];
        for (const cell of row.cells.items) {
          const cellParagraphs = await readParagraphCollection(
            context,
            cell.paragraphs,
            options
          );
          cells.push({
            shadingColor: cell.shadingColor || undefined,
            paragraphs: cellParagraphs,
          });
        }
        rows.push({ cells });
      }

      nodes.push({
        type: 'table',
        rows,
        children,
      });
      continue;
    }

    if (para.type === OneNote.ParagraphType.image) {
      nodes.push({
        type: 'image',
        description: para.image.description || undefined,
        hyperlink: para.image.hyperlink || undefined,
        base64: imageBase64Results.get(para.id)?.value || undefined,
        children,
      });
      continue;
    }

    nodes.push({
      type: 'other',
      children,
    });
  }

  return nodes;
}

/**
 * Best-effort native OneNote table styling (visible borders, shaded 1x1 code blocks and data-table headers).
 * Wrapped in try/catch so minor host quirks never block insertion.
 */
async function applyNativeStylingToOutline(
  context: OneNote.RequestContext,
  outline: OneNote.Outline,
  hasTables: boolean,
  hasCodeBlocks: boolean,
  tableHeaderRows: string[][]
): Promise<void> {
  if (!hasTables && !hasCodeBlocks) return;

  try {
    const paragraphs = outline.paragraphs;
    paragraphs.load('items,type');
    await context.sync();

    const tables: OneNote.Table[] = [];
    for (const para of paragraphs.items) {
      if (para.type === OneNote.ParagraphType.table) {
        para.table.load('rowCount,columnCount,rows');
        tables.push(para.table);
      }
    }
    if (tables.length === 0) return;
    await context.sync();

    for (const table of tables) {
      table.borderVisible = true;
      table.rows.load('items');
    }
    await context.sync();

    const headerSignatures = new Set(
      tableHeaderRows.map((row) => row.map((c) => c.trim().toLowerCase()).join('|'))
    );

    for (const table of tables) {
      const firstRow = table.rows.items[0];
      if (!firstRow) continue;
      firstRow.cells.load('items');
    }
    await context.sync();

    const cellTextLoads: { table: OneNote.Table; cell: OneNote.TableCell; paragraphs: OneNote.ParagraphCollection }[] = [];
    for (const table of tables) {
      const firstRow = table.rows.items[0];
      if (!firstRow) continue;
      if (table.rowCount === 1 && table.columnCount === 1) {
        // 1x1 table -> code block shading
        firstRow.cells.items[0].shadingColor = '#F3F2F1';
      } else if (table.rowCount > 1 && firstRow.cells.items.length > 0) {
        for (const cell of firstRow.cells.items) {
          cell.paragraphs.load('items');
          cellTextLoads.push({ table, cell, paragraphs: cell.paragraphs });
        }
      }
    }
    if (cellTextLoads.length > 0) {
      await context.sync();
      const firstRowByTable = new Map<OneNote.Table, { cells: OneNote.TableCell[]; texts: string[] }>();
      for (const entry of cellTextLoads) {
        const firstPara = entry.paragraphs.items[0];
        if (firstPara) {
          firstPara.load('type,richText/text');
        }
      }
      await context.sync();

      for (const entry of cellTextLoads) {
        const existing = firstRowByTable.get(entry.table) ?? { cells: [], texts: [] };
        existing.cells.push(entry.cell);
        const firstPara = entry.paragraphs.items[0];
        const text =
          firstPara && firstPara.type === OneNote.ParagraphType.richText
            ? firstPara.richText.text
            : '';
        existing.texts.push(text.trim().toLowerCase());
        firstRowByTable.set(entry.table, existing);
      }

      for (const { cells, texts } of firstRowByTable.values()) {
        if (headerSignatures.size === 0 || headerSignatures.has(texts.join('|'))) {
          for (const cell of cells) {
            cell.shadingColor = '#F3F2F1';
          }
        }
      }
    }

    await context.sync();
  } catch (err) {
    console.warn('OneDown: native styling pass skipped:', err);
  }
}

export async function readActivePageSnapshot(
  options: OneNoteToMarkdownOptions = {}
): Promise<ReadPageResult> {
  const embedImages = options.embedImages === true;

  if (!isRunningInOneNote()) {
    const snapshot = createDemoPageSnapshot();
    const markdown = oneNotePageToMarkdown(snapshot, options);
    return { snapshot, markdown, demoMode: true };
  }

  const includeStyles = supportsApi18();

  const snapshot = await OneNote.run(async (context) => {
    const page = context.application.getActivePage();
    page.load('title,contents');
    await context.sync();

    const contents = page.contents;
    contents.load('items');
    await context.sync();

    const isTitleResults = new Map<string, OfficeExtension.ClientResult<boolean>>();
    const imgBase64Results = new Map<string, OfficeExtension.ClientResult<string>>();

    for (const item of contents.items) {
      item.load('id,type,left,top');
    }
    await context.sync();

    for (const item of contents.items) {
      if (item.type === OneNote.PageContentType.outline) {
        isTitleResults.set(item.id, item.outline.isTitle());
      } else if (item.type === OneNote.PageContentType.image) {
        item.image.load('description,hyperlink');
        if (embedImages) {
          imgBase64Results.set(item.id, item.image.getBase64Image());
        }
      }
    }
    await context.sync();

    const nodes: OneNoteContentNode[] = [];
    for (const item of contents.items) {
      if (item.type === OneNote.PageContentType.outline) {
        const isTitle = Boolean(isTitleResults.get(item.id)?.value);
        if (isTitle) {
          nodes.push({
            type: 'outline',
            left: item.left,
            top: item.top,
            isTitle: true,
            paragraphs: [],
          });
          continue;
        }
        const paragraphs = await readParagraphCollection(
          context,
          item.outline.paragraphs,
          { embedImages, includeStyles, includeRichHtml: true }
        );
        nodes.push({
          type: 'outline',
          left: item.left,
          top: item.top,
          isTitle: false,
          paragraphs,
        });
      } else if (item.type === OneNote.PageContentType.image) {
        nodes.push({
          type: 'image',
          left: item.left,
          top: item.top,
          description: item.image.description || undefined,
          hyperlink: item.image.hyperlink || undefined,
          base64: imgBase64Results.get(item.id)?.value || undefined,
        });
      } else {
        nodes.push({
          type: 'other',
          left: item.left,
          top: item.top,
        });
      }
    }

    return {
      title: page.title ?? '',
      contents: nodes,
    };
  });

  const markdown = oneNotePageToMarkdown(snapshot, options);
  return { snapshot, markdown, demoMode: false };
}

export async function insertMarkdownToOneNote(
  markdown: string,
  options: InsertMarkdownOptions
): Promise<InsertMarkdownResult> {
  const conversion = markdownToOneNoteHtml(markdown, {
    extractTitle: options.extractTitle,
    includeCodeLanguageHeader: options.includeCodeLanguageHeader,
  });

  if (!conversion.html && !conversion.title) {
    throw new Error('Nothing to insert. Enter some Markdown first.');
  }

  if (!isRunningInOneNote()) {
    return {
      title: conversion.title,
      targetUsed: options.target,
      demoMode: true,
      previewHtml: conversion.html,
    };
  }

  if (options.target === 'new-page') {
    const html = conversion.html || '<p></p>';
    const newPageId = await OneNote.run(async (context) => {
      const section = context.application.getActiveSection();
      const newPage = section.addPage(conversion.title || 'Untitled Markdown');
      newPage.load('id');
      context.application.navigateToPage(newPage);
      await context.sync();
      return newPage.id;
    });

    // Wait for OneNote Web to finish activating the new page before adding content
    const maxAttempts = 12;
    let lastError: unknown;
    let inserted = false;

    for (let attempt = 1; attempt <= maxAttempts; attempt++) {
      await delay(250);
      try {
        const done = await OneNote.run(async (context) => {
          const activePage = context.application.getActivePage();
          activePage.load('id');
          await context.sync();

          if (newPageId && activePage.id !== newPageId && attempt < maxAttempts) {
            return false;
          }

          const targetOutline = activePage.addOutline(36, 90, html);
          await context.sync();

          if (options.applyNativeStyling !== false) {
            await applyNativeStylingToOutline(
              context,
              targetOutline,
              conversion.hasTables,
              conversion.hasCodeBlocks,
              conversion.tableHeaderRows
            );
          }
          return true;
        });

        if (done) {
          inserted = true;
          break;
        }
      } catch (err) {
        lastError = err;
        if (isInactivePageError(err) && attempt < maxAttempts) {
          continue;
        }
        throw err;
      }
    }

    if (!inserted) {
      throw (
        lastError instanceof Error
          ? lastError
          : new Error('Timed out waiting for the new page to become active.')
      );
    }

    return {
      title: conversion.title,
      targetUsed: options.target,
      demoMode: false,
      previewHtml: conversion.html,
    };
  }

  await OneNote.run(async (context) => {
    const html = conversion.html || '<p></p>';
    let targetOutline: OneNote.Outline | null = null;

    if (options.target === 'replace-page') {
      const page = context.application.getActivePage();
      const existingContents = page.contents;
      existingContents.load('items');
      await context.sync();

      const oldContentItems: OneNote.PageContent[] = [];
      const isTitleMap = new Map<string, OfficeExtension.ClientResult<boolean>>();
      for (const item of existingContents.items) {
        item.load('id,type');
      }
      await context.sync();

      for (const item of existingContents.items) {
        if (item.type === OneNote.PageContentType.outline) {
          isTitleMap.set(item.id, item.outline.isTitle());
        }
      }
      await context.sync();

      for (const item of existingContents.items) {
        if (item.type === OneNote.PageContentType.outline && isTitleMap.get(item.id)?.value) {
          continue;
        }
        oldContentItems.push(item);
      }

      if (options.extractTitle && conversion.title) {
        page.title = conversion.title;
      }

      // Insert new content FIRST and sync before deleting old content
      targetOutline = page.addOutline(36, 90, html);
      await context.sync();

      for (const oldItem of oldContentItems) {
        oldItem.delete();
      }
      if (oldContentItems.length > 0) {
        await context.sync();
      }
    } else if (options.target === 'new-outline') {
      const page = context.application.getActivePage();
      const nextTop = await estimateNextOutlineTop(context, page);
      targetOutline = page.addOutline(36, nextTop, html);
      await context.sync();
    } else {
      // 'active-outline' (at cursor if available)
      const activePara = context.application.getActiveParagraphOrNull();
      const activeOutline = context.application.getActiveOutlineOrNull();
      activePara.load('isNullObject');
      activeOutline.load('isNullObject');
      await context.sync();

      if (!activePara.isNullObject) {
        activePara.load('outline');
        activePara.insertHtmlAsSibling(OneNote.InsertLocation.after, html);
        await context.sync();
        targetOutline = activePara.outline;
      } else if (!activeOutline.isNullObject) {
        activeOutline.appendHtml(html);
        await context.sync();
        targetOutline = activeOutline;
      } else {
        const page = context.application.getActivePage();
        const contents = page.contents;
        contents.load('items,type');
        await context.sync();

        const outlineItems = contents.items.filter(
          (item) => item.type === OneNote.PageContentType.outline
        );
        const isTitleResults = outlineItems.map((item) => ({
          item,
          isTitle: item.outline.isTitle(),
        }));
        if (isTitleResults.length > 0) {
          await context.sync();
        }
        const firstBodyOutline = isTitleResults.find((entry) => !entry.isTitle.value);
        if (firstBodyOutline) {
          firstBodyOutline.item.outline.appendHtml(html);
          await context.sync();
          targetOutline = firstBodyOutline.item.outline;
        } else {
          targetOutline = page.addOutline(36, 90, html);
          await context.sync();
        }
      }
    }

    if (options.applyNativeStyling !== false && targetOutline) {
      await applyNativeStylingToOutline(
        context,
        targetOutline,
        conversion.hasTables,
        conversion.hasCodeBlocks,
        conversion.tableHeaderRows
      );
    }
  });

  return {
    title: conversion.title,
    targetUsed: options.target,
    demoMode: false,
    previewHtml: conversion.html,
  };
}

export async function convertPageMarkdownInPlace(
  options: InPlaceConvertOptions
): Promise<InPlaceConvertResult> {
  if (!isRunningInOneNote()) {
    return {
      convertedOutlines: 0,
      convertedParagraphs: 0,
      demoMode: true,
      message: 'Demo mode: open OneDown inside OneNote on the Web to convert pasted Markdown in place.',
    };
  }

  return OneNote.run(async (context) => {
    const page = context.application.getActivePage();
    page.load('contents');
    await context.sync();

    const targetOutlines: { outline: OneNote.Outline; pageContent: OneNote.PageContent; left: number; top: number }[] = [];

    const addOutlineIfBody = async (outline: OneNote.Outline): Promise<boolean> => {
      const isTitleRes = outline.isTitle();
      outline.load('id,pageContent');
      await context.sync();
      if (isTitleRes.value) return false;
      outline.pageContent.load('left,top');
      await context.sync();
      targetOutlines.push({
        outline,
        pageContent: outline.pageContent,
        left: outline.pageContent.left,
        top: outline.pageContent.top,
      });
      return true;
    };

    if (options.scope === 'active-outline' || options.scope === 'auto') {
      const activeOutline = context.application.getActiveOutlineOrNull();
      activeOutline.load('isNullObject');
      await context.sync();

      if (!activeOutline.isNullObject) {
        await addOutlineIfBody(activeOutline);
      }
    }

    if (
      (options.scope === 'entire-page') ||
      (options.scope === 'auto' && targetOutlines.length === 0)
    ) {
      const contents = page.contents;
      contents.load('items');
      await context.sync();

      for (const item of contents.items) {
        item.load('id,type,left,top');
      }
      await context.sync();

      const outlineItems = contents.items.filter(
        (item) => item.type === OneNote.PageContentType.outline
      );
      const titleChecks = outlineItems.map((item) => ({
        item,
        isTitle: item.outline.isTitle(),
      }));
      if (titleChecks.length > 0) {
        await context.sync();
      }
      for (const entry of titleChecks) {
        if (!entry.isTitle.value) {
          targetOutlines.push({
            outline: entry.item.outline,
            pageContent: entry.item,
            left: entry.item.left,
            top: entry.item.top,
          });
        }
      }
    }

    if (targetOutlines.length === 0) {
      return {
        convertedOutlines: 0,
        convertedParagraphs: 0,
        demoMode: false,
        message: 'No text outline found on this page to convert.',
      };
    }

    let convertedOutlines = 0;
    let convertedParagraphs = 0;

    for (const target of targetOutlines) {
      const topParagraphs = target.outline.paragraphs;
      topParagraphs.load('items');
      await context.sync();

      if (topParagraphs.items.length === 0) continue;

      for (const p of topParagraphs.items) {
        p.load('type');
      }
      await context.sync();

      const isPureRichText = topParagraphs.items.every(
        (p) => p.type === OneNote.ParagraphType.richText
      );

      if (isPureRichText) {
        const tree = await readParagraphCollection(context, topParagraphs, {
          embedImages: false,
          includeStyles: false,
          includeRichHtml: false,
        });
        const rawMarkdown = extractRawMarkdownFromOutline(tree);
        if (!rawMarkdown.trim()) continue;
        if (options.scope === 'entire-page' && !looksLikeMarkdown(rawMarkdown)) {
          continue;
        }

        const conversion = markdownToOneNoteHtml(rawMarkdown, {
          extractTitle: false,
          includeCodeLanguageHeader: options.includeCodeLanguageHeader,
        });
        if (!conversion.html) continue;

        // Add converted outline first, sync, apply styling, THEN delete original outline
        const newOutline = page.addOutline(target.left, target.top, conversion.html);
        await context.sync();

        if (options.applyNativeStyling !== false) {
          await applyNativeStylingToOutline(
            context,
            newOutline,
            conversion.hasTables,
            conversion.hasCodeBlocks,
            conversion.tableHeaderRows
          );
        }

        target.pageContent.delete();
        await context.sync();

        convertedOutlines += 1;
        convertedParagraphs += topParagraphs.items.length;
      } else {
        // Mixed content (contains images or existing tables): convert contiguous RichText runs
        const runs: OneNote.Paragraph[][] = [];
        let currentRun: OneNote.Paragraph[] = [];

        for (const p of topParagraphs.items) {
          if (p.type === OneNote.ParagraphType.richText) {
            currentRun.push(p);
          } else if (currentRun.length > 0) {
            runs.push(currentRun);
            currentRun = [];
          }
        }
        if (currentRun.length > 0) {
          runs.push(currentRun);
        }

        let outlineChanged = false;
        // Process runs in reverse so sibling insertions stay predictable
        for (let r = runs.length - 1; r >= 0; r--) {
          const run = runs[r];
          const runNodes = await readRunParagraphs(context, run);
          const rawMarkdown = extractRawMarkdownFromOutline(runNodes);
          if (!rawMarkdown.trim() || !looksLikeMarkdown(rawMarkdown)) {
            continue;
          }

          const conversion = markdownToOneNoteHtml(rawMarkdown, {
            extractTitle: false,
            includeCodeLanguageHeader: options.includeCodeLanguageHeader,
          });
          if (!conversion.html) continue;

          const lastPara = run[run.length - 1];
          lastPara.insertHtmlAsSibling(OneNote.InsertLocation.after, conversion.html);
          await context.sync();

          for (const oldPara of run) {
            oldPara.delete();
          }
          await context.sync();

          outlineChanged = true;
          convertedParagraphs += run.length;
        }

        if (outlineChanged) {
          if (options.applyNativeStyling !== false) {
            await applyNativeStylingToOutline(context, target.outline, true, true, []);
          }
          convertedOutlines += 1;
        }
      }
    }

    if (convertedOutlines === 0) {
      return {
        convertedOutlines: 0,
        convertedParagraphs: 0,
        demoMode: false,
        message: 'No Markdown blocks detected to convert.',
      };
    }

    return {
      convertedOutlines,
      convertedParagraphs,
      demoMode: false,
      message: `Converted ${convertedParagraphs} paragraph${convertedParagraphs === 1 ? '' : 's'} across ${convertedOutlines} outline${convertedOutlines === 1 ? '' : 's'}.`,
    };
  });
}

async function readRunParagraphs(
  context: OneNote.RequestContext,
  paragraphs: OneNote.Paragraph[]
): Promise<OneNoteParagraphNode[]> {
  for (const para of paragraphs) {
    para.load('id,paragraphs');
    para.richText.load('text');
  }
  await context.sync();

  const infoMap = new Map<string, OfficeExtension.ClientResult<OneNote.ParagraphInfo>>();
  for (const para of paragraphs) {
    infoMap.set(para.id, para.getParagraphInfo());
  }
  await context.sync();

  const nodes: OneNoteParagraphNode[] = [];
  for (const para of paragraphs) {
    const info = infoMap.get(para.id)?.value;
    const { listType, listIndex } = normalizeParagraphListInfo(info, '');
    const children =
      para.paragraphs.items && para.paragraphs.items.length > 0
        ? await readParagraphCollection(context, para.paragraphs, {
            embedImages: false,
            includeStyles: false,
            includeRichHtml: false,
          })
        : [];
    nodes.push({
      type: 'richText',
      text: para.richText.text ?? '',
      html: '',
      listType,
      listIndex,
      children,
    });
  }
  return nodes;
}
