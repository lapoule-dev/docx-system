/**
 * Word operations requested by docx-mcp through the bridge, implemented with the
 * Word JavaScript API (WordApi 1.3+). Mirrors `IWordDocument` on the .NET side:
 * blocks are addressed by index among the body's top-level paragraphs and tables.
 */

/// <reference types="office-js" />

import { checkKinds, checkWindow, parseKind, topLevelBlocks, type Block, type BlockKind } from './blocks';

export class RpcError extends Error {
  constructor(readonly code: string, message: string) {
    super(message);
  }
}

type Params = Record<string, unknown>;

interface Snapshot {
  blocks: Block[];
  paragraphs: Word.ParagraphCollection;
  tables: Word.Table[];
}

/** Load the body's top-level block structure. */
async function snapshot(context: Word.RequestContext): Promise<Snapshot> {
  const body = context.document.body;
  const paragraphs = body.paragraphs;
  paragraphs.load('items/tableNestingLevel');
  const tables = body.tables;
  tables.load('items/nestingLevel');
  await context.sync();
  return {
    blocks: topLevelBlocks(paragraphs.items.map((p) => p.tableNestingLevel)),
    paragraphs,
    tables: tables.items.filter((t) => t.nestingLevel === 1),
  };
}

function blockRange(s: Snapshot, index: number): Word.Range {
  const block = s.blocks[index];
  if (block.kind === 'paragraph') return s.paragraphs.items[block.paragraph].getRange('Whole');
  const table = s.tables[block.table];
  if (!table) throw new RpcError('diverged', `Table ${block.table} not found among top-level tables.`);
  return table.getRange('Whole');
}

/** Range covering blocks [start, end). */
function windowRange(s: Snapshot, start: number, end: number): Word.Range {
  const first = blockRange(s, start);
  return end - start === 1 ? first : first.expandTo(blockRange(s, end - 1));
}

function kindsOf(params: Params): BlockKind[] {
  const kinds = params.kinds;
  if (!Array.isArray(kinds)) throw new RpcError('bad_request', 'Missing "kinds".');
  return kinds.map(parseKind);
}

function int(params: Params, name: string): number {
  const v = params[name];
  if (typeof v !== 'number' || !Number.isInteger(v)) throw new RpcError('bad_request', `"${name}" must be an integer.`);
  return v;
}

function str(params: Params, name: string): string {
  const v = params[name];
  if (typeof v !== 'string') throw new RpcError('bad_request', `"${name}" must be a string.`);
  return v;
}

async function structured<T>(params: Params, upTo: (kinds: BlockKind[]) => number,
  body: (context: Word.RequestContext, s: Snapshot, kinds: BlockKind[]) => Promise<T>): Promise<T> {
  const kinds = kindsOf(params);
  return Word.run(async (context) => {
    const s = await snapshot(context);
    checkKinds(kinds, s.blocks, upTo(kinds));
    return body(context, s, kinds);
  });
}

function trackingSupported(): boolean {
  return Office.context.requirements.isSetSupported('WordApi', '1.4');
}

export function documentInfo(): { url: string; name: string } {
  const url = Office.context.document.url ?? '';
  const name = url.split(/[\\/]/).pop() ?? url;
  return { url, name };
}

const methods: Record<string, (params: Params) => Promise<unknown>> = {
  async info() {
    return Word.run(async (context) => {
      const s = await snapshot(context);
      let trackRevisions = false;
      if (trackingSupported()) {
        context.document.load('changeTrackingMode');
        await context.sync();
        trackRevisions = context.document.changeTrackingMode !== Word.ChangeTrackingMode.off;
      }
      return { ...documentInfo(), blocks: s.blocks.length, trackRevisions };
    });
  },

  async readFlatOpc() {
    return Word.run(async (context) => {
      const ooxml = context.document.body.getOoxml();
      await context.sync();
      return { flatOpc: ooxml.value };
    });
  },

  async replaceBlocks(params) {
    const start = int(params, 'start');
    const end = int(params, 'end');
    const flatOpc = str(params, 'flatOpc');
    return structured(params, () => end, async (context, s) => {
      checkWindow(start, end, s.blocks.length);
      windowRange(s, start, end).insertOoxml(flatOpc, 'Replace');
      await context.sync();
      return {};
    });
  },

  async deleteBlocks(params) {
    const start = int(params, 'start');
    const end = int(params, 'end');
    return structured(params, () => end, async (context, s) => {
      checkWindow(start, end, s.blocks.length);
      windowRange(s, start, end).delete();
      await context.sync();
      return {};
    });
  },

  // Office.js cannot address characters inside a paragraph: docx-mcp then replaces
  // the whole block.
  async trySetText() {
    return { applied: false };
  },

  async replaceAll(params) {
    const flatOpc = str(params, 'flatOpc');
    return Word.run(async (context) => {
      context.document.body.insertOoxml(flatOpc, 'Replace');
      await context.sync();
      return {};
    });
  },

  async focus(params) {
    const focus = String(params.focus ?? 'scroll').toLowerCase();
    if (focus === 'none') return {};
    const startBlock = int(params, 'startBlock');
    const endBlock = int(params, 'endBlock');
    const charTarget = typeof params.charStart === 'number';
    const upTo = Math.max(endBlock, charTarget ? startBlock + 1 : startBlock);
    return structured(params, (kinds) => Math.min(upTo, kinds.length), async (context, s) => {
      let range: Word.Range;
      if (charTarget || endBlock > startBlock) {
        // Characters cannot be addressed: select the whole block(s).
        range = windowRange(s, startBlock, Math.max(endBlock, startBlock + 1));
      } else if (startBlock < s.blocks.length) {
        range = blockRange(s, startBlock).getRange('Start');
      } else {
        range = context.document.body.getRange('End');
      }
      // Selecting scrolls the range into view. Office.js cannot raise Word's window
      // ("front" behaves like "scroll").
      range.select('Select');
      await context.sync();
      return {};
    });
  },

  async getTrackRevisions() {
    if (!trackingSupported()) return { value: false };
    return Word.run(async (context) => {
      context.document.load('changeTrackingMode');
      await context.sync();
      return { value: context.document.changeTrackingMode !== Word.ChangeTrackingMode.off };
    });
  },

  async setTrackRevisions(params) {
    if (!trackingSupported()) throw new RpcError('unsupported', 'Track Changes needs WordApi 1.4.');
    const on = params.value === true;
    return Word.run(async (context) => {
      context.document.changeTrackingMode = on ? Word.ChangeTrackingMode.trackAll : Word.ChangeTrackingMode.off;
      await context.sync();
      return {};
    });
  },

  // Word's undo stack cannot be grouped from Office.js.
  async beginUndoRecord() {
    return {};
  },
  async endUndoRecord() {
    return {};
  },

  async save() {
    return Word.run(async (context) => {
      context.document.save();
      await context.sync();
      return {};
    });
  },
};

/** Run one call. Errors carry a code: diverged, bad_request, unsupported, word. */
export async function dispatch(method: string, params: unknown): Promise<unknown> {
  const handler = methods[method];
  if (!handler) throw new RpcError('unknown_method', `Unknown method "${method}".`);
  const p = params && typeof params === 'object' ? (params as Params) : {};
  try {
    return await handler(p);
  } catch (e) {
    if (e instanceof RpcError) throw e;
    if (e instanceof RangeError) throw new RpcError('bad_request', e.message);
    if (e && typeof e === 'object' && (e as { code?: string }).code === 'diverged') {
      throw new RpcError('diverged', (e as Error).message);
    }
    throw new RpcError('word', e instanceof Error ? e.message : String(e));
  }
}
