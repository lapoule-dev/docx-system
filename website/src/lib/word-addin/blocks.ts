/**
 * Top-level body blocks, as the docx-mcp live mirror counts them.
 *
 * Office.js exposes paragraphs (including those inside tables) and tables
 * (including nested ones) but no ordered list of top-level blocks. We rebuild it
 * from `Paragraph.tableNestingLevel`: a paragraph at level 0 is a block of its own,
 * a run of consecutive paragraphs at level > 0 is one top-level table. Word always
 * keeps a paragraph between two tables, so runs never merge two tables.
 *
 * Pure functions: no Office.js here, so they run under `node --test`.
 */

export type BlockKind = 'paragraph' | 'table' | 'other';

export type Block =
  | { kind: 'paragraph'; paragraph: number }
  | { kind: 'table'; table: number; firstParagraph: number; lastParagraph: number };

/** Kinds as sent by docx-mcp (`BlockKind` enum names, any case). */
export function parseKind(value: unknown): BlockKind {
  const s = String(value).toLowerCase();
  if (s === 'paragraph' || s === '0') return 'paragraph';
  if (s === 'table' || s === '1') return 'table';
  return 'other';
}

/** Build the top-level block list from each body paragraph's table nesting level. */
export function topLevelBlocks(nestingLevels: readonly number[]): Block[] {
  const blocks: Block[] = [];
  let table = 0;
  for (let i = 0; i < nestingLevels.length; i++) {
    if (nestingLevels[i] <= 0) {
      blocks.push({ kind: 'paragraph', paragraph: i });
      continue;
    }
    const first = i;
    while (i + 1 < nestingLevels.length && nestingLevels[i + 1] > 0) i++;
    blocks.push({ kind: 'table', table: table++, firstParagraph: first, lastParagraph: i });
  }
  return blocks;
}

export class DivergedError extends Error {
  readonly code = 'diverged';
}

/**
 * Check that Word holds the blocks docx-mcp expects, up to `upTo` (exclusive).
 * Throws {@link DivergedError} otherwise, so that docx-mcp falls back to a full
 * replacement.
 */
export function checkKinds(expected: readonly BlockKind[], actual: readonly Block[], upTo: number): void {
  if (upTo > expected.length) throw new DivergedError(`Block ${upTo} is past the ${expected.length} expected blocks.`);
  if (upTo > actual.length) throw new DivergedError(`Word holds ${actual.length} blocks, ${upTo} needed.`);
  for (let i = 0; i < upTo; i++) {
    if (expected[i] !== actual[i].kind) {
      throw new DivergedError(`Block ${i} is a ${actual[i].kind} in Word, a ${expected[i]} in the session.`);
    }
  }
}

/** Validate a [start, end) block window. */
export function checkWindow(start: number, end: number, count: number): void {
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end <= start || end > count) {
    throw new RangeError(`Invalid block range [${start},${end}) for ${count} blocks.`);
  }
}
