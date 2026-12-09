/**
 * What the source tells core about itself (SDK 1.15.0): every backfill is a
 * re-import, so its progress counts from zero, and its reconcile listing is
 * the set pull indexes, so core can notice listed mail that is not indexed.
 */
import type { Batch } from '@kiagent/connector-sdk';
import { createMs365Source } from '../source';
import { initialDeltaUrl } from '../graph-api';
import type { Ms365Cursor } from '../cursor';
import type { Ms365ThreadItem } from '../to-document';
import { collectMail, graphFetch, graphMsg, instantClock, makeHost, makeSession } from '../testing/harness';

type B = Batch<Ms365Cursor, Ms365ThreadItem>;
const G = 'https://graph.microsoft.com/v1.0';
const config = {
  tenantKind: 'work',
  folderRoots: [{ id: 'INBOX-ID', name: 'Inbox' }],
};
const world = (start: string) => ({
  urls: {
    [start]: {
      value: [{ id: 'm1', conversationId: 'C1', parentFolderId: 'INBOX-ID', isDraft: false }],
      '@odata.deltaLink': `${G}/inbox-next`,
    },
  },
  conversations: { C1: [graphMsg({ id: 'm1', conversationId: 'C1', parentFolderId: 'INBOX-ID' })] },
});

describe('what the source tells core', () => {
  it('declares that its listing is what it indexes', () => {
    const source = createMs365Source(makeHost(graphFetch({}).fetchFn), instantClock);
    expect(source.descriptor.listsEveryItem).toBe(true);
  });

  it('marks every batch of a first import as a recount, and the closing live batch not', async () => {
    const source = createMs365Source(makeHost(graphFetch(world(initialDeltaUrl('INBOX-ID'))).fetchFn), instantClock);
    const bs = (await collectMail(source.pull(makeSession({ config }).session, null))) as B[];

    const backfill = bs.filter((b) => b.phase === 'backfill');
    expect(backfill.length).toBeGreaterThan(0);
    for (const b of backfill) expect(b.recount).toBe(true);
    const live = bs.filter((b) => b.phase === 'live');
    expect(live.length).toBeGreaterThan(0);
    for (const b of live) expect(b.recount).toBeUndefined();
  });

  it('does not mark the batches of a routine live sweep', async () => {
    const cursor: Ms365Cursor = {
      v: 2,
      rescan: 4,
      phase: 'live',
      folders: { 'INBOX-ID': { delta: `${G}/inbox-live` } },
      pending: [],
      retry: [],
    };
    const source = createMs365Source(makeHost(graphFetch(world(`${G}/inbox-live`)).fetchFn), instantClock);
    const bs = (await collectMail(source.pull(makeSession({ config, cursor }).session, cursor))) as B[];

    expect(bs.length).toBeGreaterThan(0);
    for (const b of bs) expect(b.recount).toBeUndefined();
  });
});
