import { describe, expect, it } from 'vitest';
import { normalizeParagraphListInfo } from '../src/services/oneNoteService';

describe('normalizeParagraphListInfo', () => {
  it('handles standard, PascalCase, and alternate key shapes', () => {
    expect(normalizeParagraphListInfo({ listType: 'Number', index: 2 }, '')).toEqual({
      listType: 'Number',
      listIndex: 2,
    });
    expect(normalizeParagraphListInfo({ ListType: 'Bullet', Index: 1 }, '')).toEqual({
      listType: 'Bullet',
      listIndex: 1,
    });
    expect(normalizeParagraphListInfo({ type: 'ordered' }, '')).toEqual({
      listType: 'Number',
      listIndex: undefined,
    });
    expect(normalizeParagraphListInfo({ listStyle: 'disc' }, '')).toEqual({
      listType: 'Bullet',
      listIndex: undefined,
    });
  });

  it('handles JSON string payloads, nested value wrappers, and boolean flags', () => {
    expect(
      normalizeParagraphListInfo('{"listType":"Number","index":3}', '')
    ).toEqual({ listType: 'Number', listIndex: 3 });

    expect(
      normalizeParagraphListInfo({ value: { ListType: 'Bullet' } }, '')
    ).toEqual({ listType: 'Bullet', listIndex: undefined });

    expect(normalizeParagraphListInfo({ isNumbered: true }, '')).toEqual({
      listType: 'Number',
      listIndex: undefined,
    });

    expect(normalizeParagraphListInfo({ isBullet: true }, '')).toEqual({
      listType: 'Bullet',
      listIndex: undefined,
    });
  });

  it('falls back to numberType, bulletType, numeric enums, and HTML list tags', () => {
    expect(normalizeParagraphListInfo({ listType: 'None', numberType: 'Arabic' }, '')).toEqual({
      listType: 'Number',
      listIndex: undefined,
    });
    expect(normalizeParagraphListInfo({ listType: 'None', bulletType: 'Circle' }, '')).toEqual({
      listType: 'Bullet',
      listIndex: undefined,
    });
    expect(normalizeParagraphListInfo({ listType: 1 }, '')).toEqual({
      listType: 'Number',
      listIndex: undefined,
    });
    expect(normalizeParagraphListInfo({ listType: 2 }, '')).toEqual({
      listType: 'Bullet',
      listIndex: undefined,
    });
    expect(
      normalizeParagraphListInfo({ listType: 'None' }, '<li style="list-style-type:decimal">One</li>')
    ).toEqual({ listType: 'Number', listIndex: undefined });
    expect(normalizeParagraphListInfo(null, '<ul><li>Bullet</li></ul>')).toEqual({
      listType: 'Bullet',
      listIndex: undefined,
    });
  });
});
