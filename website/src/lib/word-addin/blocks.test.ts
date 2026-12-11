// Run: node --test --experimental-strip-types src/lib/word-addin/blocks.test.ts
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { checkKinds, checkWindow, DivergedError, parseKind, topLevelBlocks } from './blocks.ts';

test('paragraphs and tables become top-level blocks', () => {
  // p, table (3 paragraphs incl. a nested table), p, table (1), p
  const blocks = topLevelBlocks([0, 1, 2, 1, 0, 1, 0]);
  assert.deepEqual(blocks, [
    { kind: 'paragraph', paragraph: 0 },
    { kind: 'table', table: 0, firstParagraph: 1, lastParagraph: 3 },
    { kind: 'paragraph', paragraph: 4 },
    { kind: 'table', table: 1, firstParagraph: 5, lastParagraph: 5 },
    { kind: 'paragraph', paragraph: 6 },
  ]);
});

test('empty body has no blocks', () => {
  assert.deepEqual(topLevelBlocks([]), []);
});

test('kinds are parsed from enum names or numbers', () => {
  assert.equal(parseKind('Paragraph'), 'paragraph');
  assert.equal(parseKind('table'), 'table');
  assert.equal(parseKind(1), 'table');
  assert.equal(parseKind('Other'), 'other');
});

test('checkKinds accepts a matching prefix', () => {
  const actual = topLevelBlocks([0, 1, 0]);
  checkKinds(['paragraph', 'table', 'paragraph', 'paragraph'], actual, 3);
});

test('checkKinds reports divergence', () => {
  const actual = topLevelBlocks([0, 0]);
  assert.throws(() => checkKinds(['paragraph', 'table'], actual, 2), DivergedError);
  assert.throws(() => checkKinds(['paragraph', 'paragraph', 'paragraph'], actual, 3), DivergedError);
  assert.throws(() => checkKinds(['other'], actual, 1), DivergedError);
});

test('checkWindow rejects empty or out-of-range windows', () => {
  checkWindow(0, 1, 1);
  assert.throws(() => checkWindow(1, 1, 2), RangeError);
  assert.throws(() => checkWindow(0, 3, 2), RangeError);
  assert.throws(() => checkWindow(-1, 0, 2), RangeError);
});
