/**
 * Microsoft Graph mail endpoints used by this connector: the folder-delta
 * enumeration walk (`walkGraphDelta`/`accumulate`) and the full-conversation
 * message fetch — ported from the legacy
 * v1 repo's `ms365/client.ts` + `ms-shared/walk-delta.ts`, reshaped onto
 * `GraphClient` (host `net.fetch`) instead of the legacy positional
 * `graphFetch(url, getToken)` function.
 */
import { GraphApiError, GraphClient, isFolderGone } from './graph-client';
import type { GraphAttachment, GraphMessage } from './parser';

/** Public, well-known Microsoft Graph v1.0 base URL — not a credential. */
export const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';

/**
 * Personal Microsoft accounts (MSA tenant) cannot delta-query /me/messages —
 * the endpoint only supports change tracking when scoped to a specific mail
 * folder, and it is NOT recursive: every tracked folder (subfolders
 * included) is delta-queried on its own (see folders.ts).
 */

/** Per-folder paging state: either we still need to fetch `next` (a
 *  nextLink URL produced by Graph), or we have a final `delta` URL that
 *  becomes the starting point for live delta polling. `seen` counts the
 *  messages the first read's pages listed so far, for the completeness
 *  check before the folder goes live (sync.ts). */
export type FolderState = { next: string; seen?: number } | { delta: string };

export const SELECT_FIELDS = 'id,conversationId,parentFolderId,isDraft';

/** Messages per delta page. Asked for with a `Prefer` header on EVERY delta
 *  request: the size does not travel in the next/delta links. Never `$top`:
 *  on a message delta Graph reads it as a limit on the whole first round —
 *  it listed 100 messages a folder and called the folder done, so mail from
 *  before an account was connected was never indexed. */
export const DELTA_PAGE_SIZE = 100;
export const DELTA_HEADERS = { prefer: `odata.maxpagesize=${DELTA_PAGE_SIZE}` };

/** `folder` is a Graph folder id (or a well-known name). */
export function initialDeltaUrl(folder: string): string {
  return `${GRAPH_BASE}/me/mailFolders/${encodeURIComponent(folder)}/messages/delta?$select=${SELECT_FIELDS}`;
}

export function primeDeltaUrl(folder: string, sinceIso: string): string {
  const filter = `receivedDateTime ge ${sinceIso}`;
  return (
    `${GRAPH_BASE}/me/mailFolders/${encodeURIComponent(folder)}/messages/delta` +
    `?$select=${SELECT_FIELDS}` +
    `&$filter=${encodeURIComponent(filter)}`
  );
}

/** Shape of one page of Graph's OData delta feed. */
export interface GraphDeltaPage<T> {
  value: T[];
  '@odata.nextLink'?: string;
  '@odata.deltaLink'?: string;
}

/**
 * Walks an OData delta feed: GET url → await onPage(page) → follow
 * `@odata.nextLink` until a page carries `@odata.deltaLink`.
 *
 * Returns that final deltaLink URL, or `undefined` when the walk stopped
 * without one because `signal` aborted (checked before every fetch).
 * Callers that persist a resume cursor mid-walk read `@odata.nextLink`
 * themselves inside `onPage`, before the next fetch happens.
 */
export async function walkGraphDelta<T>(
  client: GraphClient,
  startUrl: string,
  onPage: (page: GraphDeltaPage<T>) => void | Promise<void>,
  signal?: AbortSignal,
): Promise<string | undefined> {
  let url: string | undefined = startUrl;
  while (url) {
    if (signal?.aborted) return undefined;
    const page: GraphDeltaPage<T> = await client.request<GraphDeltaPage<T>>(url, {
      extraHeaders: DELTA_HEADERS,
    });
    await onPage(page);
    if (page['@odata.deltaLink']) return page['@odata.deltaLink'];
    url = page['@odata.nextLink'];
  }
  return undefined;
}

export interface Ms365DeltaMessage {
  id?: string;
  conversationId?: string | null;
  parentFolderId?: string;
  isDraft?: boolean;
  '@removed'?: { reason?: string };
}

/** Folds one delta page's conversationIds into `into`. Eligibility is
 *  folder membership only (spec §3.2): drafts count, and every page comes
 *  from a tracked folder. `@removed` entries carry no conversationId and
 *  fall out here — moves out of scope are reconcile's job. */
export function accumulate(page: GraphDeltaPage<Ms365DeltaMessage>, into: Set<string>): void {
  for (const m of page.value) {
    if (m.conversationId) into.add(m.conversationId);
  }
}

/** How many messages a folder holds, by Graph's own count; `null` when the
 *  folder no longer exists. Any other error propagates. */
export async function folderMessageTotal(client: GraphClient, folder: string): Promise<number | null> {
  try {
    const r = await client.request<{ totalItemCount?: number }>(
      `${GRAPH_BASE}/me/mailFolders/${encodeURIComponent(folder)}?$select=totalItemCount`,
    );
    return typeof r?.totalItemCount === 'number' ? r.totalItemCount : null;
  } catch (e) {
    if (isFolderGone(e)) return null;
    throw e;
  }
}

// $select for the full conversation fetch. Attachment METADATA comes via
// $expand (below), never contentBytes — bytes are pulled on demand by
// fetchBytes.
const CONV_SELECT =
  'id,subject,from,toRecipients,ccRecipients,bccRecipients,' +
  'receivedDateTime,internetMessageHeaders,body,bodyPreview,' +
  'hasAttachments,parentFolderId,internetMessageId,conversationId,' +
  // Reply targets (reply-target.ts): drafts never choose a recipient, and
  // Reply-To wins over From.
  'replyTo,isDraft';

/**
 * Fetches every message in one conversation, oldest first. No `$orderby`:
 * combining it with a conversationId filter trips Graph's
 * "InefficientFilter" 400 on personal MS accounts — sort client-side
 * instead (a single thread is small enough that the cost is irrelevant).
 * Verbatim from legacy `ms365/client.ts`.
 */
export async function fetchConversationMessages(
  client: GraphClient,
  conversationId: string,
): Promise<GraphMessage[]> {
  const messages: GraphMessage[] = [];
  const initial = new URL(`${GRAPH_BASE}/me/messages`);
  initial.searchParams.set('$filter', `conversationId eq '${conversationId}'`);
  initial.searchParams.set('$select', CONV_SELECT);
  // Not gated on `hasAttachments`: Graph reports false for inline-only mail.
  initial.searchParams.set('$expand', `attachments($select=${ATTACHMENT_SELECT})`);
  initial.searchParams.set('$top', '50');
  let url: string | undefined = initial.toString();
  while (url) {
    const page: { value: GraphMessage[]; '@odata.nextLink'?: string } =
      await client.request(url, {
        extraHeaders: { prefer: 'outlook.body-content-type="text"' },
      });
    messages.push(...page.value);
    url = page['@odata.nextLink'];
  }
  messages.sort((a, b) => {
    const ta = Date.parse(a.receivedDateTime ?? '') || 0;
    const tb = Date.parse(b.receivedDateTime ?? '') || 0;
    return ta - tb;
  });
  return messages;
}

const ATTACHMENT_SELECT = 'id,name,contentType,size,isInline';

/** The bytes of one attachment, re-resolved by name + size: attachment ids
 *  are not stored (see to-document.ts), only the immutable message id.
 *  `null` when the message or the attachment is gone. */
export async function downloadAttachment(
  client: GraphClient,
  messageId: string,
  filename: string | null,
  sizeBytes: number | null,
): Promise<Uint8Array | null> {
  const base = `${GRAPH_BASE}/me/messages/${encodeURIComponent(messageId)}/attachments`;
  let list: { value: GraphAttachment[] };
  try {
    // $top: the collection pages at 10 by default; a message rarely has more,
    // but attachment 11 must not silently resolve to "gone".
    list = await client.request(`${base}?$select=id,name,size&$top=999`);
  } catch (e) {
    if (e instanceof GraphApiError && e.status === 404) return null;
    throw e;
  }
  // Name AND size, exactly: a same-named replacement (an edited draft) is a
  // different attachment and must not fill this document's identity.
  const hit = list.value.find((a) => (a.name ?? null) === filename && a.size === sizeBytes);
  if (!hit?.id) return null;
  try {
    return await client.request<Uint8Array>(
      `${base}/${encodeURIComponent(hit.id)}/$value`,
      { responseType: 'bytes' },
    );
  } catch (e) {
    if (e instanceof GraphApiError && e.status === 404) return null;
    throw e;
  }
}
