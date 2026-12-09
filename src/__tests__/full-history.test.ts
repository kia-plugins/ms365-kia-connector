/**
 * A folder's first read ends with the whole folder queued: no `$top` on
 * delta (Graph reads it as a limit on the whole first round), the page size
 * asked for on every delta request, one re-enumeration for accounts from
 * before the fix, and a count check that completes a short delta round from
 * the plain folder listing.
 */
import type { Batch } from '@kiagent/connector-sdk';
import type { NetFetch } from '@kiagent/connector-sdk/http';
import { createMs365Source } from '../source';
import { initialDeltaUrl, primeDeltaUrl } from '../graph-api';
import type { Ms365Cursor } from '../cursor';
import { isShort } from '../sync';
import type { Ms365ThreadItem } from '../to-document';
import {
  collectMail,
  graphFetch,
  graphMsg,
  instantClock,
  jsonRes,
  makeHost,
  makeSession,
} from '../testing/harness';

type B = Batch<Ms365Cursor, Ms365ThreadItem>;
type World = Parameters<typeof graphFetch>[0];

const G = 'https://graph.microsoft.com/v1.0';
const INBOX_START = initialDeltaUrl('INBOX-ID');
const SENT_START = initialDeltaUrl('SENT-ID');
const ROOTS = [
  { id: 'INBOX-ID', name: 'Inbox' },
  { id: 'SENT-ID', name: 'Sent Items' },
];
const config = { tenantKind: 'work', folderRoots: ROOTS };
const empty = (link: string) => ({ value: [], '@odata.deltaLink': `${G}/${link}` });
const msg = (id: string, conversationId: string) => ({
  id,
  conversationId,
  parentFolderId: 'INBOX-ID',
  isDraft: false,
});
const conv = (id: string) => [graphMsg({ id: `m-${id}`, conversationId: id, parentFolderId: 'INBOX-ID' })];

/** A source over the fake Graph that also records each request's headers. */
function makeSource(world: World) {
  const { fetchFn, calls } = graphFetch(world);
  const headers: Array<{ url: string; prefer: string }> = [];
  const recording: NetFetch = (url, init) => {
    headers.push({ url, prefer: (init?.headers as Record<string, string> | undefined)?.prefer ?? '' });
    return fetchFn(url, init);
  };
  return { source: createMs365Source(makeHost(recording), instantClock), calls, headers };
}

const isDelta = (u: string) => u.includes('/messages/delta') || /\/(inbox|sent)-/.test(u);
const isListing = (u: string) => /\/mailFolders\/[^/]+\/messages\?/.test(u);
const emitted = (bs: B[]) => bs.flatMap((b) => b.items.map((i) => i.conversationId)).sort();

describe('full folder history', () => {
  it('asks for a first read and a re-primed window without $top', () => {
    expect(INBOX_START).toBe(
      `${G}/me/mailFolders/INBOX-ID/messages/delta?$select=id,conversationId,parentFolderId,isDraft`,
    );
    expect(primeDeltaUrl('INBOX-ID', '2026-01-01T00:00:00.000Z')).not.toContain('$top');
  });

  it('sends the page size with every delta request of a first read, next to the immutable-id preference', async () => {
    const { source, headers } = makeSource({
      urls: {
        [INBOX_START]: { value: [msg('m1', 'C1')], '@odata.nextLink': `${G}/inbox-p2` },
        [`${G}/inbox-p2`]: { value: [msg('m2', 'C2')], '@odata.deltaLink': `${G}/inbox-final` },
        [SENT_START]: empty('sent-final'),
      },
      conversations: { C1: conv('C1'), C2: conv('C2') },
    });
    const { session } = makeSession({ config });

    await collectMail(source.pull(session, null));

    const delta = headers.filter((h) => isDelta(h.url));
    expect(delta.map((h) => h.url)).toEqual([INBOX_START, `${G}/inbox-p2`, SENT_START]);
    for (const h of delta) {
      expect(h.prefer).toBe('IdType="ImmutableId", odata.maxpagesize=100');
    }
  });

  it('sends the page size with every delta request of a live sweep', async () => {
    const { source, headers } = makeSource({
      urls: {
        [`${G}/inbox-live`]: { value: [], '@odata.nextLink': `${G}/inbox-live2` },
        [`${G}/inbox-live2`]: empty('inbox-live3'),
        [`${G}/sent-live`]: empty('sent-live2'),
      },
    });
    const cursor: Ms365Cursor = {
      v: 2,
      rescan: 4,
      phase: 'live',
      folders: { 'INBOX-ID': { delta: `${G}/inbox-live` }, 'SENT-ID': { delta: `${G}/sent-live` } },
      pending: [],
      retry: [],
    };
    const { session } = makeSession({ config, cursor });

    await collectMail(source.pull(session, cursor));

    const delta = headers.filter((h) => isDelta(h.url));
    expect(delta).toHaveLength(3);
    for (const h of delta) expect(h.prefer).toContain('odata.maxpagesize=100');
  });

  it('re-reads every folder once for an account whose cursor is from before the fix', async () => {
    const { source, calls } = makeSource({
      urls: {
        [INBOX_START]: { value: [msg('m1', 'OLD')], '@odata.deltaLink': `${G}/inbox-final` },
        [SENT_START]: empty('sent-final'),
      },
      conversations: { OLD: conv('OLD') },
    });
    // A live cursor of generation 3: its links were built with $top.
    const stale = {
      v: 2,
      rescan: 3,
      phase: 'live',
      folders: { 'INBOX-ID': { delta: `${G}/stale-inbox` }, 'SENT-ID': { delta: `${G}/stale-sent` } },
      pending: [],
      retry: [],
    };
    const { session } = makeSession({ config, cursor: stale });

    const bs = (await collectMail(source.pull(session, stale as never))) as B[];

    expect(emitted(bs)).toEqual(['OLD']);
    expect(calls.some((u) => u.includes('stale-'))).toBe(false);
    expect(bs[bs.length - 1].cursor).toMatchObject({
      rescan: 4,
      phase: 'live',
      folders: { 'INBOX-ID': { delta: `${G}/inbox-final` }, 'SENT-ID': { delta: `${G}/sent-final` } },
    });
  });

  it('keeps the calendar half of a cursor from before the fix through the re-read', async () => {
    const { source } = makeSource({
      urls: {
        [INBOX_START]: empty('inbox-final'),
        [SENT_START]: empty('sent-final'),
      },
    });
    const calendar = { since: '2025-01-01T00:00:00.000Z', cals: {} };
    const stale = {
      v: 2,
      rescan: 3,
      phase: 'live',
      folders: { 'INBOX-ID': { delta: `${G}/stale-inbox` } },
      pending: [],
      retry: [],
      calendar,
    };
    const { session } = makeSession({ config, cursor: stale });

    const all: B[] = [];
    for await (const b of source.pull(session, stale as never)) all.push(b as B);

    // Every committed cursor carries the calendar's original start.
    expect(all.length).toBeGreaterThan(0);
    for (const b of all) {
      expect((b.cursor.calendar as { since?: string } | undefined)?.since).toBe(calendar.since);
    }
  });

  it('completes a folder from its plain listing when the delta round listed far fewer messages than the folder holds', async () => {
    const { source, calls } = makeSource({
      urls: {
        [INBOX_START]: {
          value: [msg('m1', 'C1'), msg('m2', 'C2')],
          '@odata.deltaLink': `${G}/inbox-final`,
        },
        [SENT_START]: empty('sent-final'),
      },
      folderTotals: { 'INBOX-ID': 500, 'SENT-ID': 0 },
      folderMessages: { 'INBOX-ID': [['C1', 'C2', 'OLD1'], ['OLD2', 'OLD1']] },
      conversations: { C1: conv('C1'), C2: conv('C2'), OLD1: conv('OLD1'), OLD2: conv('OLD2') },
    });
    const { session, logs } = makeSession({ config });

    const bs = (await collectMail(source.pull(session, null))) as B[];

    expect(emitted(bs)).toEqual(['C1', 'C2', 'OLD1', 'OLD2']);
    expect(bs[bs.length - 1].cursor.folders['INBOX-ID']).toEqual({ delta: `${G}/inbox-final` });
    expect(logs).toContainEqual({
      level: 'warn',
      msg: 'ms365: folder INBOX-ID delta listed 2 of 500 messages — reading the full folder listing',
    });
    expect(logs).toContainEqual({
      level: 'info',
      msg: 'ms365: folder INBOX-ID full listing added 2 conversations',
    });
    // Only the short folder is listed.
    expect(calls.filter(isListing).every((u) => u.includes('INBOX-ID'))).toBe(true);
  });

  it('reads no listing when the delta round listed what the folder holds', async () => {
    const { source, calls } = makeSource({
      urls: {
        [INBOX_START]: {
          value: [msg('m1', 'C1'), msg('m2', 'C2'), { id: 'gone', '@removed': { reason: 'deleted' } }],
          '@odata.deltaLink': `${G}/inbox-final`,
        },
        [SENT_START]: empty('sent-final'),
      },
      folderTotals: { 'INBOX-ID': 2, 'SENT-ID': 0 },
      conversations: { C1: conv('C1'), C2: conv('C2') },
    });
    const { session, logs } = makeSession({ config });

    const bs = (await collectMail(source.pull(session, null))) as B[];

    expect(emitted(bs)).toEqual(['C1', 'C2']);
    expect(calls.filter(isListing)).toEqual([]);
    expect(logs.filter((l) => l.level === 'warn')).toEqual([]);
  });

  it('keeps counting across a resume, so a folder read in two runs is not taken for short', async () => {
    const world: World = {
      urls: {
        [INBOX_START]: {
          value: Array.from({ length: 30 }, (_, i) => msg(`a${i}`, 'C1')),
          '@odata.nextLink': `${G}/inbox-p2`,
        },
        [`${G}/inbox-p2`]: {
          value: Array.from({ length: 30 }, (_, i) => msg(`b${i}`, 'C2')),
          '@odata.deltaLink': `${G}/inbox-final`,
        },
        [SENT_START]: empty('sent-final'),
      },
      folderTotals: { 'INBOX-ID': 60, 'SENT-ID': 0 },
      conversations: { C1: conv('C1'), C2: conv('C2') },
    };
    const first = makeSource(world);
    const gen = first.source.pull(makeSession({ config }).session, null)[Symbol.asyncIterator]();
    const checkpoint = (await gen.next()).value as B;
    await gen.return?.();
    expect(checkpoint.cursor.folders['INBOX-ID']).toEqual({ next: `${G}/inbox-p2`, seen: 30 });

    const second = makeSource(world);
    const { session, logs } = makeSession({ config, cursor: checkpoint.cursor });
    const bs = (await collectMail(second.source.pull(session, checkpoint.cursor))) as B[];

    expect(emitted(bs)).toEqual(['C1', 'C2']);
    expect(second.calls.filter(isListing)).toEqual([]);
    expect(logs.filter((l) => l.level === 'warn')).toEqual([]);
  });

  it('leaves the folder unfinished when its count cannot be read, and a later pull completes it', async () => {
    let failTotals = true;
    const world: World = {
      urls: {
        [INBOX_START]: { value: [msg('m1', 'C1')], '@odata.deltaLink': `${G}/inbox-final` },
        [SENT_START]: empty('sent-final'),
      },
      folderTotals: { 'INBOX-ID': 1, 'SENT-ID': 0 },
      conversations: { C1: conv('C1') },
      custom: (url) =>
        failTotals && url.searchParams.get('$select') === 'totalItemCount'
          ? jsonRes(500, { error: { code: 'ServiceUnavailable' } })
          : undefined,
    };
    const { source } = makeSource(world);
    const { session } = makeSession({ config });
    const seen: B[] = [];

    await expect(
      (async () => {
        for await (const b of source.pull(session, null)) seen.push(b as B);
      })(),
    ).rejects.toThrow(/graph 500/);
    // Nothing committed said the Inbox was done.
    expect(seen.some((b) => 'delta' in (b.cursor.folders['INBOX-ID'] ?? {}))).toBe(false);

    failTotals = false;
    const resume = seen.length ? seen[seen.length - 1].cursor : null;
    const { session: s2 } = makeSession({ config, cursor: resume });
    const bs = (await collectMail(source.pull(s2, resume))) as B[];
    expect(emitted(bs)).toEqual(['C1']);
    expect(bs[bs.length - 1].cursor).toMatchObject({
      phase: 'live',
      folders: { 'INBOX-ID': { delta: `${G}/inbox-final` } },
    });
  });

  it('lets a folder go live when it is gone by the time its count is read', async () => {
    const { source } = makeSource({
      urls: {
        [INBOX_START]: { value: [msg('m1', 'C1')], '@odata.deltaLink': `${G}/inbox-final` },
        [SENT_START]: empty('sent-final'),
      },
      // No folderTotals: the count read answers 404 ErrorFolderNotFound.
      conversations: { C1: conv('C1') },
    });
    const { session } = makeSession({ config });

    const bs = (await collectMail(source.pull(session, null))) as B[];

    expect(bs[bs.length - 1].cursor.folders['INBOX-ID']).toEqual({ delta: `${G}/inbox-final` });
  });

  it('allows the slack of mail moving during a read, and no more', () => {
    expect(isShort(100, 100)).toBe(false);
    expect(isShort(90, 100)).toBe(false); // 10 missing of 100: within the floor of 10
    expect(isShort(89, 100)).toBe(true);
    expect(isShort(9800, 10000)).toBe(false); // 2%
    expect(isShort(9799, 10000)).toBe(true);
    expect(isShort(120, 100)).toBe(false); // more listed than counted
  });
});
