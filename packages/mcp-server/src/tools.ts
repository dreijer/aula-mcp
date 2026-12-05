/**
 * MCP tool registrations. Each tool delegates to AulaContext / AulaClient.
 * Inputs are validated by Zod 4 schemas registered with McpServer.
 */

import { mkdir, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { TokenStoreError } from '@aula-mcp/aula-auth';
import type { AulaPost, ThreadMessage } from '@aula-mcp/aula-client';
import {
  AulaApiError,
  AulaStepUpRequiredError,
  htmlToText,
  isoDate,
  isoWeekString,
  isoWeekToMonday,
  PRESENCE_STATUS_CODE,
} from '@aula-mcp/aula-client';
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { z } from 'zod';
import type { AulaContext } from './aula-context.ts';
import { resolveCalendarRange, toCopenhagenIso } from './calendar-range.ts';
import { GATED_CONTACT_FILTERS, gateContactList } from './contact-gate.ts';
import { buildDiscoverManifest } from './discover.ts';
import { DOCX_MAX_BYTES, extractDocxText } from './docx-text.ts';

const ATTACHMENT_MAX_BYTES = 50 * 1024 * 1024;
const PDF_MAX_BYTES = 10 * 1024 * 1024;
const PDF_MAX_PAGES = 50;
const PDF_MAX_TEXT = 100_000;

const attachmentIndexSchema = z.number().int().min(0);
const postAttachmentShape = {
  postId: z.number().int().positive(),
  attachmentIndex: attachmentIndexSchema,
  index: z.number().int().min(0).optional(),
  limit: z.number().int().min(1).max(50).optional(),
};
const messageAttachmentShape = {
  threadId: z.number().int().positive(),
  attachmentIndex: attachmentIndexSchema,
};
const verifiedAttachmentInput = z.strictObject({
  source: z.discriminatedUnion('type', [
    z.strictObject({ type: z.literal('post'), ...postAttachmentShape }),
    z.strictObject({
      type: z.literal('message'),
      ...messageAttachmentShape,
      page: z.number().int().min(0).optional(),
    }),
  ]),
});

interface ResolvedAttachment {
  url: string;
  filename: string;
  mediaType?: string;
}

function attachmentDestination(value: string): URL | null {
  const url = URL.parse(value);
  if (
    url?.protocol !== 'https:' ||
    !/^[a-z0-9]+\.cloudfront\.net$/.test(url.hostname) ||
    url.port ||
    url.username ||
    url.password ||
    url.hash
  ) {
    return null;
  }
  return url;
}

async function cancelAttachmentBody(body: { cancel(): Promise<void> } | null): Promise<void> {
  await body?.cancel().catch(() => {
    // A broken upstream stream must not override the already-known failure.
  });
}

async function downloadRestrictedAttachment(attachment: ResolvedAttachment, maxBytes: number) {
  const url = attachmentDestination(attachment.url);
  if (!url) return { failure: { error: 'unsupported_attachment_destination' } } as const;

  const { filename } = attachment;
  const downloadFailed = { error: 'download_failed', filename } as const;
  let httpStatus: number | undefined;
  try {
    // The URL signature is the auth. Do not send Aula cookies or follow redirects.
    const res = await fetch(url, { redirect: 'manual' });
    httpStatus = res.status;
    if (!res.ok) {
      await cancelAttachmentBody(res.body);
      return { failure: { ...downloadFailed, httpStatus } };
    }

    const tooLarge = (bytes: number) =>
      ({ failure: { error: 'attachment_too_large', filename, bytes, maxBytes } }) as const;
    const declared = Number(res.headers.get('content-length') ?? '0');
    if (declared > maxBytes) {
      await cancelAttachmentBody(res.body);
      return tooLarge(declared);
    }
    if (!res.body) return { data: Buffer.alloc(0) };

    const reader = res.body.getReader();
    const chunks: Uint8Array[] = [];
    let bytes = 0;
    try {
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        bytes += value.byteLength;
        if (bytes > maxBytes) {
          await cancelAttachmentBody(reader);
          return tooLarge(bytes);
        }
        chunks.push(value);
      }
    } finally {
      reader.releaseLock();
    }
    return { data: Buffer.concat(chunks, bytes) };
  } catch {
    return { failure: { ...downloadFailed, ...(httpStatus !== undefined ? { httpStatus } : {}) } };
  }
}

// Preserve the standalone message downloader's behavior; text extraction uses the
// restricted transport for both post and message attachments.
async function downloadMessageAttachmentToDisk(attachment: ResolvedAttachment, prefix: string) {
  const { url, filename } = attachment;
  const res = await fetch(url);
  if (!res.ok) {
    const body = (await res.text()).slice(0, 300);
    return { error: 'download_failed', filename, httpStatus: res.status, body };
  }

  const declared = Number(res.headers.get('content-length') ?? '0');
  if (declared > ATTACHMENT_MAX_BYTES) {
    return {
      error: 'attachment_too_large',
      filename,
      bytes: declared,
      maxBytes: ATTACHMENT_MAX_BYTES,
    };
  }

  // content-length is advisory — re-check against what actually arrived.
  const buf = Buffer.from(await res.arrayBuffer());
  if (buf.byteLength > ATTACHMENT_MAX_BYTES) {
    return {
      error: 'attachment_too_large',
      filename,
      bytes: buf.byteLength,
      maxBytes: ATTACHMENT_MAX_BYTES,
    };
  }

  return writeAttachmentToDisk(attachment, prefix, buf);
}

async function writeAttachmentToDisk(attachment: ResolvedAttachment, prefix: string, buf: Buffer) {
  const baseDir = process.env.AULA_MCP_ATTACHMENTS_DIR ?? join(tmpdir(), 'aula-attachments');
  await mkdir(baseDir, { recursive: true });
  // `\w` is ASCII-only, so it mangled every Danish attachment it touched —
  // "Bålhytten.pdf" landed on disk as "B_lhytten.pdf". Match Unicode letters
  // and digits instead. Path separators, `..` traversal and control
  // characters are still replaced, so this is no less strict: it stops
  // punishing æ, ø and å for not being ASCII.
  const safeName = attachment.filename.replace(/[^\p{L}\p{N}.\-_ ]+/gu, '_');
  const path = join(baseDir, `${prefix}-${safeName}`);
  await writeFile(path, buf, { mode: 0o600 });

  return {
    ok: true,
    path,
    filename: attachment.filename,
    bytes: buf.length,
    ...(attachment.mediaType ? { mediaType: attachment.mediaType } : {}),
  };
}

function jsonContent(data: unknown): { content: Array<{ type: 'text'; text: string }> } {
  return { content: [{ type: 'text', text: JSON.stringify(data, null, 2) }] };
}

/** Monday..Sunday of the current ISO week as `YYYY-MM-DD` strings. */
function currentWeekRange(): { from: string; to: string } {
  const monday = isoWeekToMonday(isoWeekString());
  const sunday = new Date(monday);
  sunday.setUTCDate(monday.getUTCDate() + 6);
  return { from: isoDate(monday), to: isoDate(sunday) };
}

export type ReadFailureReason = 'step_up_required' | 'session_expired' | 'network' | 'unreadable';

/** Why a thread could not be read, in a shape the client can act on. */
export interface ReadFailure {
  readable: false;
  /** Machine-readable reason (kept under `error` for existing consumers). */
  error: ReadFailureReason;
  message: string;
  /** What to tell the user / do next. */
  action: string;
  retryable: boolean;
}

/** Map a thrown error to a ReadFailure. Never echoes raw error text except
 *  Aula's own step-up message, so tokens/URLs can't leak into tool output. */
export function describeReadFailure(err: unknown): ReadFailure {
  if (err instanceof AulaStepUpRequiredError) {
    return {
      readable: false,
      error: 'step_up_required',
      message: err.message || 'This thread is sensitive and needs MitID step-up.',
      action:
        'Ask the user to run `aula login` and approve it in the MitID app, then retry. ' +
        'Other threads are unaffected.',
      retryable: true,
    };
  }
  // Only 401 is a session problem. A 410 means Aula retired the API version;
  // AulaClient already bumps it and retries, so one that surfaces here is a
  // version-handling failure and falls through to `unreadable`.
  if (err instanceof AulaApiError && err.status === 401) {
    return {
      readable: false,
      error: 'session_expired',
      message: `Aula rejected the session (status ${err.status}).`,
      action: 'Ask the user to run `aula login` again, then retry.',
      retryable: true,
    };
  }
  if (err instanceof AulaApiError) {
    return {
      readable: false,
      error: 'unreadable',
      message: `Aula returned status ${err.status} for this thread.`,
      action: 'Retry later; if it persists, run `aula doctor`.',
      retryable: err.status >= 500,
    };
  }
  // TokenStoreError has no typed "missing" variant, so match its message.
  // Source: packages/aula-auth/src/token-store.ts ("No tokens on disk...").
  if (err instanceof TokenStoreError && /No tokens/i.test(err.message)) {
    return {
      readable: false,
      error: 'session_expired',
      message: 'No saved Aula login.',
      action: 'Ask the user to run `aula login`.',
      retryable: true,
    };
  }
  return {
    readable: false,
    error: err instanceof TypeError ? 'network' : 'unreadable',
    message:
      err instanceof TypeError
        ? 'Could not reach Aula.'
        : 'The thread could not be read for an unknown reason.',
    action: 'Retry; if it persists, run `aula doctor`.',
    retryable: true,
  };
}

/**
 * Aula stores message bodies as HTML. Escape the user's plain text and turn
 * blank-line-separated blocks into paragraphs, single newlines into <br>.
 */
export function plainTextToHtml(text: string): string {
  const escaped = text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  return escaped
    .split(/\n{2,}/)
    .map((p) => p.trim())
    .filter((p) => p.length > 0)
    .map((p) => `<p>${p.replace(/\n/g, '<br>')}</p>`)
    .join('');
}

/** Messages up to this many characters are returned whole. */
const SHORT_MESSAGE_CHARS = 600;
/** Longer messages are cut to this many characters for `excerpt`. */
const EXCERPT_CHARS = 300;

export interface MessagePreview {
  sender?: string;
  sentAt?: string;
  hasAttachments: boolean;
  /** Plain-text length of the full message. */
  length: number;
  /** Short messages: the whole text. Long ones: omitted, see `excerpt`. */
  text?: string;
  /** Long messages: the opening, cut at a word boundary. */
  excerpt?: string;
  /** True when the message is long — summarise it for the user, don't paste it. */
  needsSummary: boolean;
}

/** Whole text when short, an excerpt plus a flag to summarise when long. */
export function previewMessage(msg: ThreadMessage): MessagePreview {
  const text = htmlToText(msg.text?.html ?? msg.text?.plain ?? '').trim();
  const base = {
    ...(msg.sender?.fullName ? { sender: msg.sender.fullName } : {}),
    ...(msg.sendDateTime ? { sentAt: msg.sendDateTime } : {}),
    hasAttachments: msg.hasAttachments === true || (msg.attachments?.length ?? 0) > 0,
    length: text.length,
  };
  if (text.length <= SHORT_MESSAGE_CHARS) return { ...base, text, needsSummary: false };
  const cut = text.slice(0, EXCERPT_CHARS);
  const lastSpace = cut.lastIndexOf(' ');
  const excerpt = `${(lastSpace > EXCERPT_CHARS / 2 ? cut.slice(0, lastSpace) : cut).trimEnd()}…`;
  return { ...base, excerpt, needsSummary: true };
}

/** Newest message of a thread's messages, by send time (falls back to last). */
function newestMessage(messages: ThreadMessage[]): ThreadMessage | undefined {
  let best: ThreadMessage | undefined;
  for (const m of messages) {
    if (!best || (m.sendDateTime ?? '') >= (best.sendDateTime ?? '')) best = m;
  }
  return best;
}

/** Run `fn` over `items` with at most `limit` in flight, keeping order. */
async function mapLimit<T, R>(
  items: T[],
  limit: number,
  fn: (item: T) => Promise<R>,
): Promise<R[]> {
  const out = new Array<R>(items.length);
  let next = 0;
  const worker = async (): Promise<void> => {
    while (next < items.length) {
      const i = next++;
      out[i] = await fn(items[i] as T);
    }
  };
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, worker));
  return out;
}

function postAttachments(post: AulaPost) {
  return (post.attachments ?? []).flatMap((a) => {
    const url = a.file?.url ?? a.url;
    if (!url) return [];
    return [
      {
        name: a.file?.name ?? a.name,
        url,
        ...(a.file?.mediaType ? { mediaType: a.file.mediaType } : {}),
      },
    ];
  });
}

async function resolvePostAttachment(
  context: AulaContext,
  args: z.infer<z.ZodObject<typeof postAttachmentShape>>,
) {
  const selector = { postId: args.postId, attachmentIndex: args.attachmentIndex };
  let post: AulaPost | undefined;
  try {
    const client = await context.getClient();
    await context.getGuardianUserId();
    const institutionProfileIds = await client.getFamilyInstitutionProfileIds();
    const page = await client.getPosts({
      institutionProfileIds,
      index: args.index ?? 0,
      ...(args.limit !== undefined ? { limit: args.limit } : {}),
    });
    post = page?.posts?.find((item) => item.id === args.postId);
  } catch (e) {
    const failure = describeReadFailure(e);
    return {
      error: 'post_lookup_failed',
      reason: failure.error,
      retryable: failure.retryable,
      ...selector,
    };
  }
  if (!post) return { error: 'post_not_found', ...selector };

  const file = postAttachments(post)[args.attachmentIndex];
  if (!file) return { error: 'attachment_not_found', ...selector };

  return {
    attachment: {
      url: file.url,
      filename: file.name ?? `attachment-${args.attachmentIndex}.bin`,
      ...(file.mediaType ? { mediaType: file.mediaType } : {}),
    },
  };
}

async function resolveMessageAttachment(
  context: AulaContext,
  args: z.infer<z.ZodObject<typeof messageAttachmentShape>> & { page?: number | undefined },
) {
  const client = await context.getClient();
  await context.getGuardianUserId();
  const { messages } = await client.getMessagesForThread(
    args.threadId,
    args.page === undefined ? undefined : { page: args.page },
  );
  const flat = messages.flatMap((m) => m.attachments ?? []);
  const att = flat[args.attachmentIndex];
  // Media attachments may put the file envelope under media.file instead.
  const file = att?.file ?? att?.media?.file;
  if (!file?.url) {
    return {
      error: 'attachment_not_found',
      threadId: args.threadId,
      attachmentIndex: args.attachmentIndex,
      totalAttachments: flat.length,
    };
  }
  return {
    attachment: {
      url: file.url,
      filename: file.name ?? `attachment-${args.attachmentIndex}.bin`,
      ...(file.mediaType ? { mediaType: file.mediaType } : {}),
    },
  };
}

async function downloadVerifiedAttachment(
  context: AulaContext,
  source: z.infer<typeof verifiedAttachmentInput>['source'],
  maxBytes: number,
) {
  let result: Awaited<
    ReturnType<typeof resolvePostAttachment> | ReturnType<typeof resolveMessageAttachment>
  >;
  try {
    result =
      source.type === 'post'
        ? await resolvePostAttachment(context, source)
        : await resolveMessageAttachment(context, source);
  } catch (e) {
    const failure = describeReadFailure(e);
    return {
      failure: {
        error: 'attachment_lookup_failed',
        reason: failure.error,
        retryable: failure.retryable,
      },
    };
  }
  if (!result.attachment) return { failure: result };
  return downloadRestrictedAttachment(result.attachment, maxBytes);
}

/** Keep only what a reader (and the attachment-download tool) needs. Exported for tests. */
export function slimPost(post: AulaPost) {
  const attachments = postAttachments(post).map(({ name, mediaType }, attachmentIndex) => ({
    name,
    attachmentIndex,
    ...(mediaType ? { mediaType } : {}),
  }));

  return {
    id: post.id, // needed for aula.posts.get_attachment's postId
    ...(post.webUrl ? { webUrl: post.webUrl } : {}),
    title: post.title,
    date: post.publishAt ?? post.timestamp,
    author: post.ownerProfile?.fullName,
    // institutionName is the one bit of that block worth keeping —
    // it tells you school vs club at a glance.
    institution: post.ownerProfile?.institution?.institutionName,
    ...(post.isImportant ? { isImportant: true } : {}),
    content: htmlToText(post.content?.html ?? ''),
    ...(attachments.length ? { attachments } : {}),
  };
}

/** `YYYY-MM-DD`. */
const ISO_DATE = z.string().regex(/^\d{4}-\d{2}-\d{2}$/);
/** 24-hour `HH:mm`. */
const HH_MM = z.string().regex(/^([01]\d|2[0-3]):[0-5]\d$/);

/** Komme/gå "henteform" values the write tool accepts. */
const SET_TEMPLATE_ACTIVITY_TYPES = [
  'picked_up_by',
  'self_decider',
  'send_home',
  'go_home_with',
] as const;

/**
 * Subset of aula.presence.set_template's args that has cross-field rules.
 * Optional fields spell out `| undefined` so the tool's Zod-inferred args
 * (which carry explicit `undefined` under `exactOptionalPropertyTypes`)
 * assign cleanly.
 */
export interface SetTemplateArgs {
  activityType: (typeof SET_TEMPLATE_ACTIVITY_TYPES)[number];
  pickedUpBy?: string | undefined;
  selfDeciderStartTime?: string | undefined;
  selfDeciderEndTime?: string | undefined;
  repeat?: 'never' | 'weekly' | 'every_2_weeks' | undefined;
  repeatUntil?: string | undefined;
}

/**
 * Cross-field checks for aula.presence.set_template — the rules a flat Zod
 * schema can't express (a field required only for certain activityTypes).
 * Returns human-readable problems; an empty array means the args cohere.
 */
export function validateSetTemplateArgs(args: SetTemplateArgs): string[] {
  const problems: string[] = [];
  if (
    (args.activityType === 'picked_up_by' || args.activityType === 'go_home_with') &&
    !args.pickedUpBy
  ) {
    problems.push(
      `activityType "${args.activityType}" requires pickedUpBy (who collects the child).`,
    );
  }
  if (
    args.activityType === 'self_decider' &&
    (!args.selfDeciderStartTime || !args.selfDeciderEndTime)
  ) {
    problems.push(
      'activityType "self_decider" requires selfDeciderStartTime and selfDeciderEndTime.',
    );
  }
  const repeat = args.repeat ?? 'never';
  if (repeat !== 'never' && !args.repeatUntil) {
    problems.push(`repeat "${repeat}" requires repeatUntil (the last date the repeat applies).`);
  }
  return problems;
}

/**
 * Appended to the descriptions of tools whose results carry `webUrl`, so the
 * agent knows what the link is good for — and what it isn't.
 */
const WEB_URL_NOTE =
  ' Each item has a `webUrl`: an in-app route (`#/...` on www.aula.dk) that opens in a ' +
  'browser with a logged-in Aula session, not in the Aula app.';

export function registerTools(server: McpServer, context: AulaContext): void {
  // --- aula.discover -------------------------------------------------------

  server.registerTool(
    'aula.discover',
    {
      title: 'Discover Aula context',
      description:
        'Returns a typed manifest of the logged-in guardian: children (with names + ids), ' +
        'institutions, API version, detected widgets, and which subordinate aula.* tools to ' +
        'call. Includes a `usage` block with name-resolution and tool-selection rules. ' +
        'Call ONCE per session and reuse the result — do not re-call mid-session.',
      inputSchema: {},
    },
    async () => {
      const manifest = await buildDiscoverManifest(context);
      return jsonContent(manifest);
    },
  );

  // --- aula.profiles.list --------------------------------------------------

  server.registerTool(
    'aula.profiles.list',
    {
      title: 'List Aula profiles',
      description: 'Raw profiles.getProfilesByLogin response — every child + institution.',
      inputSchema: {},
    },
    async () => {
      const client = await context.getClient();
      return jsonContent(await client.getProfilesByLogin());
    },
  );

  // --- aula.presence.today -------------------------------------------------

  server.registerTool(
    'aula.presence.today',
    {
      title: 'Daily presence overview',
      description:
        'Returns presence/check-in/check-out info for the given child IDs. Status codes: ' +
        '0=IKKE_KOMMET (not arrived), 1=SYG (reported sick), 2=FERIE_FRI (holiday/not ' +
        'enrolled), 3=KOMMET (arrived/present), 4=PAA_TUR (on a trip), 5=SOVER (sleeping), ' +
        '6=FRITIDSAKTIVITET, 7=FYSISK_PLACERING, 8=GAAET (picked up/left).',
      inputSchema: {
        childIds: z
          .array(z.number().int().positive())
          .min(1)
          .describe('Aula child IDs (from aula.discover.children[].id)'),
      },
    },
    async (args) => {
      const client = await context.getClient();
      return jsonContent(await client.getDailyOverview(args.childIds));
    },
  );

  // --- aula.presence.templates ---------------------------------------------

  server.registerTool(
    'aula.presence.templates',
    {
      title: 'Komme/gå templates (drop-off & pickup schedule)',
      description:
        'Recurring komme/gå (presence) templates for the given children — the drop-off ' +
        'and pickup times a guardian has registered per day. Pass the same child IDs as ' +
        '`aula.presence.today`. `from`/`to` bound the window (YYYY-MM-DD); they default ' +
        'to the current week. Each returned template carries the `institutionProfile.id` ' +
        'that `aula.presence.set_template` needs. Read this before changing a schedule.',
      inputSchema: {
        childIds: z
          .array(z.number().int().positive())
          .min(1)
          .describe('Aula child IDs (from aula.discover.children[].id)'),
        from: ISO_DATE.optional().describe('Window start YYYY-MM-DD. Defaults to this Monday.'),
        to: ISO_DATE.optional().describe('Window end YYYY-MM-DD. Defaults to this Sunday.'),
      },
    },
    async (args) => {
      const window = args.from && args.to ? { from: args.from, to: args.to } : currentWeekRange();
      const client = await context.getClient();
      return jsonContent(
        await client.getPresenceTemplates({
          institutionProfileIds: args.childIds,
          fromDate: window.from,
          toDate: window.to,
        }),
      );
    },
  );

  // --- aula.presence.set_template (gated, write) ---------------------------
  //
  // The first and only tool that *writes* to Aula. Gated behind
  // AULA_MCP_WRITE=1 so a server stays read-only by default — rescheduling a
  // child's pickup is not something an agent should be able to do unasked.

  if (process.env.AULA_MCP_WRITE === '1') {
    server.registerTool(
      'aula.presence.set_template',
      {
        title: 'Set a komme/gå template (drop-off & pickup time)',
        description:
          "Register or overwrite a child's komme/gå template for one day. WRITES to " +
          'Aula — enabled when AULA_MCP_WRITE=1. Covers one child and one date per call; ' +
          'call once per day to fill a week. Read `aula.presence.templates` first to see ' +
          'the current schedule and confirm the child id. `activityType` picks how the ' +
          'child leaves: picked_up_by ("Hentes af", a named person collects), ' +
          'self_decider ("Selvbestemmer", may leave alone between two times), ' +
          'send_home ("Sendes hjem", leaves alone at exitTime), go_home_with ' +
          '("Går hjem med", leaves with a named person). Set `repeat` to make it recur ' +
          'on that weekday until `repeatUntil`.',
        inputSchema: {
          institutionProfileId: z
            .number()
            .int()
            .positive()
            .describe(
              'Child institution-profile id — the same id passed to aula.presence.today ' +
                'as childIds, and the institutionProfile.id from aula.presence.templates.',
            ),
          date: ISO_DATE.describe(
            'Day the template applies to (YYYY-MM-DD). With repeat set, this is the ' +
              'first occurrence and fixes the weekday.',
          ),
          activityType: z
            .enum(SET_TEMPLATE_ACTIVITY_TYPES)
            .describe('How the child leaves the institution.'),
          entryTime: HH_MM.optional().describe('Drop-off time, HH:mm.'),
          exitTime: HH_MM.optional().describe(
            'Pickup / go-home time, HH:mm. Used by picked_up_by, send_home, go_home_with.',
          ),
          pickedUpBy: z
            .string()
            .min(1)
            .optional()
            .describe(
              'Name of the person collecting the child. Required for ' +
                'picked_up_by and go_home_with.',
            ),
          selfDeciderStartTime: HH_MM.optional().describe(
            'Earliest the child may leave, HH:mm. Required for self_decider.',
          ),
          selfDeciderEndTime: HH_MM.optional().describe(
            'Latest the child may leave, HH:mm. Required for self_decider.',
          ),
          comment: z.string().optional().describe('Free-text note shown to staff.'),
          repeat: z
            .enum(['never', 'weekly', 'every_2_weeks'])
            .optional()
            .describe('Repeat cadence. Defaults to never (the single day only).'),
          repeatUntil: ISO_DATE.optional().describe(
            'Last date the repeat applies (YYYY-MM-DD). Required when repeat is ' +
              'weekly or every_2_weeks.',
          ),
        },
      },
      async (args) => {
        // Cross-field prerequisites Zod can't express — fail here with an
        // actionable message rather than letting Aula reject a half-built
        // template after the round-trip.
        const problems = validateSetTemplateArgs(args);
        if (problems.length > 0) {
          return jsonContent({ error: 'invalid_arguments', problems });
        }
        const repeat = args.repeat ?? 'never';

        const client = await context.getClient();
        const result = await client.updatePresenceTemplate({
          institutionProfileId: args.institutionProfileId,
          date: args.date,
          activityType: args.activityType,
          repeatPattern: repeat,
          ...(args.entryTime ? { entryTime: args.entryTime } : {}),
          ...(args.exitTime ? { exitTime: args.exitTime } : {}),
          ...(args.pickedUpBy ? { pickedUpBy: args.pickedUpBy } : {}),
          ...(args.selfDeciderStartTime ? { selfDeciderStartTime: args.selfDeciderStartTime } : {}),
          ...(args.selfDeciderEndTime ? { selfDeciderEndTime: args.selfDeciderEndTime } : {}),
          ...(args.comment !== undefined ? { comment: args.comment } : {}),
          ...(args.repeatUntil ? { repeatUntil: args.repeatUntil } : {}),
        });
        return jsonContent({ ok: true, result });
      },
    );

    // --- aula.presence.report_sick (gated, write) --------------------------
    //
    // Same gate, and for the same reason: telling a daycare a child is ill is
    // not something an agent should be able to do unasked.
    //
    // One tool for both directions, because Aula has one endpoint for both:
    // reporting sick and taking it back are the same call with a different
    // status.

    server.registerTool(
      'aula.presence.report_sick',
      {
        title: 'Report a child sick (or well again)',
        description:
          'Mark a child as sick for today, or take the report back. WRITES to Aula — ' +
          'enabled when AULA_MCP_WRITE=1. The institution is notified. Applies to today; ' +
          'Aula has no future-dated sick report — use aula.presence.set_template or a ' +
          'vacation registration for a planned absence. An institution can withhold this ' +
          'from guardians, in which case Aula rejects the call.',
        inputSchema: {
          institutionProfileIds: z
            .array(z.number().int().positive())
            .min(1)
            .describe(
              'Child institution-profile ids — the same ids passed to aula.presence.today ' +
                'as childIds, i.e. aula.discover children[].id. Must belong to the ' +
                'logged-in guardian; anything else is rejected. Confirm the child with ' +
                'the user before calling.',
            ),
          sick: z
            .boolean()
            .describe(
              'true reports the child sick. false takes the report back, which sets the ' +
                'child to "ikke kommet" (not arrived) — so it is rejected unless Aula ' +
                'currently reports that child as sick.',
            ),
        },
      },
      async (args) => {
        const client = await context.getClient();

        // Scope the write to this login's own children.
        //
        // Aula happily accepts any institution-profile id the caller has rights
        // to, and the schema takes an array, so a single hallucinated number is
        // enough to tell the wrong institution that someone else's child is
        // ill. Resolve the guardian's actual children first and refuse anything
        // that isn't one of them — a local error beats a phone call from a
        // daycare.
        const profilesData = await client.getProfilesByLogin();
        const ownChildren = new Map<number, string>();
        for (const profile of profilesData.profiles ?? []) {
          for (const child of profile.children ?? []) {
            ownChildren.set(child.id, child.name);
          }
        }
        const unknownIds = args.institutionProfileIds.filter((id) => !ownChildren.has(id));
        if (unknownIds.length > 0) {
          return jsonContent({
            error: 'unknown_child',
            message:
              'Refusing to write: these institution-profile ids are not children of the ' +
              'logged-in guardian. Call aula.discover and use children[].id.',
            unknownIds,
            knownChildren: [...ownChildren].map(([id, name]) => ({ id, name })),
          });
        }

        // Un-reporting is not a free action.
        //
        // Aula's own UI only offers "take the sick report back" from a sick
        // state, so status 0 is safe there. Here nothing constrains it: calling
        // sick:false on a child who is currently checked in would silently flip
        // them to "ikke kommet" and still report ok. Only allow it for a child
        // Aula currently reports as sick.
        if (!args.sick) {
          const overview = await client.getDailyOverview(args.institutionProfileIds);
          const statusById = new Map<number, number>();
          for (const entry of overview) {
            const id = entry.institutionProfile?.id;
            if (id !== undefined) statusById.set(id, entry.status);
          }
          const notSick = args.institutionProfileIds.filter(
            (id) => statusById.get(id) !== PRESENCE_STATUS_CODE.SICK,
          );
          if (notSick.length > 0) {
            return jsonContent({
              error: 'not_reported_sick',
              message:
                'Refusing to write: taking a sick report back sets the child to ' +
                '"ikke kommet" (0), so it is only safe for a child Aula currently reports ' +
                'as sick. These are not. Use aula.presence.today to see the current status.',
              children: notSick.map((id) => ({
                id,
                name: ownChildren.get(id),
                currentStatus: statusById.get(id) ?? null,
              })),
            });
          }
        }

        const result = await client.updatePresenceStatus({
          institutionProfileIds: args.institutionProfileIds,
          status: args.sick ? PRESENCE_STATUS_CODE.SICK : PRESENCE_STATUS_CODE.NOT_PRESENT,
        });
        return jsonContent({ ok: true, result });
      },
    );

    // --- aula.messages.mark_read (gated, write) ----------------------------
    //
    // Lives here rather than next to the other aula.messages.* tools so every
    // write stays behind the one AULA_MCP_WRITE gate. Aula has no "mark as
    // read" verb; see AulaClient.setLastReadMessage for what actually happens.

    server.registerTool(
      'aula.messages.mark_read',
      {
        title: 'Mark a message thread as read',
        description:
          'Move the read marker in a thread to its newest message, clearing the unread ' +
          'badge. WRITES to Aula — enabled when AULA_MCP_WRITE=1. Pass `messageId` from ' +
          '`aula.messages.list_threads` (thread.latestMessage.id); omit it to mark the ' +
          'thread read up to whatever its newest message is right now. Marking read is ' +
          'not reversible through this API — Aula offers no way to set a thread back to ' +
          'unread, so only call this for threads the user has actually seen.',
        inputSchema: {
          threadId: z
            .number()
            .int()
            .positive()
            .describe('Thread id from aula.messages.list_threads.'),
          messageId: z
            .string()
            .min(1)
            .optional()
            .describe(
              'Aula\'s opaque message id (e.g. "6a3d2467304484.24549709"), NOT a number. ' +
                "Defaults to the thread's newest message.",
            ),
        },
      },
      async (args) => {
        const client = await context.getClient();
        // Messaging endpoints 403 until the guardian profile is activated
        // server-side — same priming as aula.messages.get_thread.
        await context.getGuardianUserId();

        let messageId = args.messageId;
        if (!messageId) {
          // Aula pages threads 20 at a time and ignores pageSize, so a single
          // getThreads call only ever sees the newest 20 — walk pages until the
          // thread turns up. Bounded: a caller that already has the thread in
          // hand should pass messageId rather than make us search for it.
          const MAX_PAGES = 10;
          let latest: string | undefined;
          let pagesRead = 0;
          for (let page = 0; page < MAX_PAGES; page++) {
            const { threads, hasMorePages } = await client.getThreadsPage({ page });
            pagesRead = page + 1;
            const found = threads.find((t) => t.id === args.threadId);
            if (found?.latestMessage?.id != null) {
              latest = String(found.latestMessage.id);
              break;
            }
            if (!hasMorePages) break;
          }
          if (latest === undefined) {
            return jsonContent({
              error: 'message_id_unresolved',
              message:
                `Thread ${args.threadId} was not found in the first ${pagesRead} pages ` +
                `(~${pagesRead * 20} threads), or carries no latestMessage.id. Pass ` +
                'messageId explicitly — aula.messages.list_threads returns it as ' +
                'thread.latestMessage.id.',
            });
          }
          messageId = latest;
        }

        const result = await client.setLastReadMessage(args.threadId, messageId);
        return jsonContent({ ok: true, threadId: args.threadId, messageId, result });
      },
    );

    // --- aula.messages.reply (gated, write) --------------------------------
    //
    // Two-step: without `send: true` nothing is posted and the tool returns the
    // exact text for the user to approve. A sent message cannot be recalled.

    server.registerTool(
      'aula.messages.reply',
      {
        title: 'Reply in a message thread',
        description:
          'Reply to an existing Aula thread. WRITES to Aula — enabled when ' +
          'AULA_MCP_WRITE=1. Two steps: call WITHOUT `send` first to get a preview, show ' +
          'the user the exact text, and only call again with `send: true` after they ' +
          'explicitly approve it. A sent message cannot be recalled and goes to the ' +
          "thread's other participants (e.g. the child's teacher). Replies only; it " +
          'cannot start a new thread.',
        inputSchema: {
          threadId: z
            .number()
            .int()
            .positive()
            .describe('Thread id from aula.messages.list_threads.'),
          text: z.string().min(1).max(5000).describe('Plain-text reply body.'),
          send: z
            .boolean()
            .optional()
            .describe('Must be true to actually send. Omit to get a preview only.'),
        },
      },
      async (args) => {
        if (args.send !== true) {
          return jsonContent({
            ok: true,
            sent: false,
            preview: { threadId: args.threadId, text: args.text },
            message: 'Not sent. Show this text to the user and call again with send: true to send.',
          });
        }
        const client = await context.getClient();
        // Same guardian-profile priming as the other messaging tools.
        await context.getGuardianUserId();
        const result = await client.replyToThread(args.threadId, plainTextToHtml(args.text));
        return jsonContent({ ok: true, sent: true, threadId: args.threadId, result });
      },
    );
  }

  // --- aula.calendar.events ------------------------------------------------

  server.registerTool(
    'aula.calendar.events',
    {
      title: 'Calendar events (school schedule)',
      description:
        'The lesson timetable (skoleskema): subjects, times, rooms — not the weekly letter ' +
        'a teacher writes (that is aula.ugeplan.* / aula.ugebrev.*). ' +
        'Lessons + events for the given child institution-profile IDs. ' +
        'Call aula.discover first and pass children[].id as profileIds. ' +
        'Pass `range` for a preset window (today/tomorrow/this_week/next_week) ' +
        'OR `start`+`end` for a specific window. Timestamps are formatted as Aula ' +
        'expects: "YYYY-MM-DD HH:MM:SS.0000+ZZZZ". Aula uses Europe/Copenhagen. Returned ' +
        'startDateTime/endDateTime are converted to Europe/Copenhagen local time (with offset); ' +
        'read the time as shown.',
      inputSchema: {
        profileIds: z
          .array(z.number().int().positive())
          .min(1)
          .describe(
            'Child institution-profile IDs from aula.discover children[].id. ' +
              'Do not use children[].userId.',
          ),
        range: z.enum(['today', 'tomorrow', 'this_week', 'next_week']).optional(),
        start: z.string().min(1).optional(),
        end: z.string().min(1).optional(),
        resourceIds: z.array(z.number().int().positive()).optional(),
      },
    },
    async (args) => {
      let start: string;
      let end: string;
      if (args.start && args.end) {
        start = args.start;
        end = args.end;
      } else {
        const window = resolveCalendarRange(args.range ?? 'this_week');
        start = window.start;
        end = window.end;
      }
      const client = await context.getClient();
      const events = await client.getCalendarEvents({
        profileIds: args.profileIds,
        start,
        end,
        ...(args.resourceIds ? { resourceIds: args.resourceIds } : {}),
      });
      // Aula returns these in UTC; agents read the wall-clock part and report
      // lessons 1–2 hours early. Re-express them in Copenhagen time (#126).
      return jsonContent(
        events.map((e) => ({
          ...e,
          startDateTime: toCopenhagenIso(e.startDateTime),
          endDateTime: toCopenhagenIso(e.endDateTime),
        })),
      );
    },
  );

  // --- aula.notifications.list ---------------------------------------------

  server.registerTool(
    'aula.notifications.list',
    {
      title: 'Aula notifications',
      description:
        'Unread items + activity for the active guardian profile. `webUrl` is set on ' +
        'shared-post notifications only; it is an in-app route (`#/...` on www.aula.dk) that opens ' +
        'in a browser with a logged-in Aula session, not in the Aula app.',
      inputSchema: {},
    },
    async () => {
      const client = await context.getClient();
      // See aula.messages.get_thread below — guardian profile must be
      // primed or Aula's `*ForActiveProfile` endpoints 403.
      await context.getGuardianUserId();
      return jsonContent(await client.getNotifications());
    },
  );

  // --- aula.groups.list ----------------------------------------------------

  server.registerTool(
    'aula.groups.list',
    {
      title: 'Aula groups (classes)',
      description:
        'Classes and groups the family’s children belong to. Use the returned ' +
        'group ids with aula.contacts.list.',
      inputSchema: {
        childInstitutionProfileIds: z
          .array(z.number())
          .min(1)
          .optional()
          .describe('Optional. Omit to cover every child in the family.'),
      },
    },
    async (args) => {
      const client = await context.getClient();
      await context.getGuardianUserId();
      const ids =
        args.childInstitutionProfileIds ?? (await client.getFamilyInstitutionProfileIds());
      return jsonContent(await client.getGroups(ids));
    },
  );

  // --- aula.contacts.list --------------------------------------------------

  server.registerTool(
    'aula.contacts.list',
    {
      title: 'Aula contact list (group members)',
      description:
        'Members of one group or class, from aula.groups.list. Contains other ' +
        'families’ personal data (names, birthdays) — only surface what the user asked for.',
      inputSchema: {
        groupId: z.number().int(),
        filter: z
          .string()
          .optional()
          .describe('Aula role filter: "child" (default), "guardian" or "employee".'),
        page: z.number().int().min(1).optional().describe('1-based page. Defaults to 1.'),
      },
    },
    async (args) => {
      // The consent gate follows the rules of Aula's contacts page, which only
      // offers these three filters; any other value is refused, not guessed at.
      const filter = args.filter ?? 'child';
      if (!(GATED_CONTACT_FILTERS as readonly string[]).includes(filter)) {
        return jsonContent({
          error: 'unsupported_filter',
          message: `Use filter ${GATED_CONTACT_FILTERS.map((f) => `"${f}"`).join(', ')}.`,
        });
      }
      const client = await context.getClient();
      await context.getGuardianUserId();
      const rows = await client.getContactList({
        groupId: args.groupId,
        filter,
        ...(args.page !== undefined ? { page: args.page } : {}),
      });
      const gated = gateContactList(rows);
      if (gated === undefined) {
        return jsonContent({
          error: 'unexpected_shape',
          message: 'Aula did not return a list of contacts.',
        });
      }
      return jsonContent(gated);
    },
  );

  // --- aula.posts.list -----------------------------------------------------

  server.registerTool(
    'aula.posts.list',
    {
      title: 'Aula posts (class news feed)',
      description:
        'Teacher posts and class-level updates, across every institution the ' +
        'family belongs to (school and club).' +
        WEB_URL_NOTE,
      inputSchema: {
        limit: z.number().int().min(1).max(50).optional(),
        index: z.number().int().min(0).optional(),
        profileIds: z
          .array(z.number())
          .min(1)
          .optional()
          .describe(
            'Optional. Omit to cover the whole family across all institutions ' +
              'automatically — recommended, and the only way to guarantee club ' +
              'posts appear. Set this only to deliberately narrow the feed.',
          ),
        onlyUnread: z
          .boolean()
          .optional()
          .describe('Only return unread posts. Defaults to false (all posts).'),
      },
    },
    async (args) => {
      const client = await context.getClient();
      // Profile-scoped feed needs the guardian profile activated, or Aula 403s.
      await context.getGuardianUserId();

      const institutionProfileIds =
        args.profileIds ?? (await client.getFamilyInstitutionProfileIds());

      const result = await client.getPosts({
        ...(args.limit !== undefined ? { limit: args.limit } : {}),
        index: args.index ?? 0,
        onlyUnread: args.onlyUnread === true,
        institutionProfileIds,
      });

      const rawPosts = result?.posts ?? [];
      return jsonContent({
        count: rawPosts.length,
        ...(typeof result?.moreMessagesExist === 'boolean'
          ? { moreMessagesExist: result.moreMessagesExist }
          : {}),
        posts: rawPosts.map(slimPost),
      });
    },
  );

  // --- aula.raw_request (gated) --------------------------------------------

  if (process.env.AULA_MCP_RAW === '1') {
    server.registerTool(
      'aula.raw_request',
      {
        title: 'Raw Aula API call (escape hatch)',
        description:
          'Call any Aula API method directly. Enabled when AULA_MCP_RAW=1. The CSRF token + ' +
          'access_token are added automatically; the response envelope is unwrapped to its ' +
          '`data` field. Use sparingly — most needs have a typed tool.',
        inputSchema: {
          method: z.string().min(1).describe('e.g. "profiles.getProfileContext"'),
          query: z.record(z.string(), z.string()).optional(),
          body: z.unknown().optional(),
        },
      },
      async (args) => {
        const client = await context.getClient();
        return jsonContent(await client.rawRequest(args.method, args.query ?? {}, args.body));
      },
    );
  }

  // --- aula.messages.list_threads ------------------------------------------

  server.registerTool(
    'aula.messages.list_threads',
    {
      title: 'List Aula message threads',
      description:
        'One page of threads, most recent first. Aula serves 20 per page and IGNORES ' +
        '`pageSize` — asking for 50 still returns 20. Returns `{ threads, page, ' +
        'hasMorePages }`: when `hasMorePages` is true there are older threads you have ' +
        'not seen, so keep calling with `page` + 1 before concluding anything about the ' +
        'mailbox as a whole (e.g. "no unread messages"). A single call answers "what ' +
        'arrived recently", never "what does the mailbox contain". By default each ' +
        'unread thread also carries `latest`: sender, time, attachment flag and the newest ' +
        'message — whole in `text` when short, otherwise an `excerpt` with ' +
        '`needsSummary: true`. For those, fetch aula.messages.get_thread if you need ' +
        'more and summarise it for the user rather than pasting it. A thread whose ' +
        'content cannot be read gets `latest: { readable: false, error, message, action, ' +
        'retryable }` and, for sensitive threads, `sensitive: true`; its subject and ' +
        'sender are still listed. Show those rows as "needs MitID approval" and relay ' +
        '`action` once, not per thread.' +
        WEB_URL_NOTE,
      inputSchema: {
        page: z.number().int().min(0).default(0).optional(),
        includeContent: z
          .enum(['unread', 'all', 'none'])
          .optional()
          .describe(
            'Which threads get `latest` (one extra Aula call per thread). Default "unread". ' +
              'Use "all" only when you need to summarise read threads too; use "none" ' +
              'for a cheap "anything new?" check, since each thread already has ' +
              '`lastMessage` sender and time.',
          ),
        pageSize: z
          .number()
          .int()
          .min(1)
          .max(100)
          .optional()
          .describe('Sent through to Aula, which ignores it. Kept in case that changes.'),
      },
    },
    async (args) => {
      const client = await context.getClient();
      // See aula.messages.get_thread below — messaging endpoints 403
      // until the guardian profile is activated server-side.
      await context.getGuardianUserId();
      const page = await client.getThreadsPage({
        ...(args.page !== undefined ? { page: args.page } : {}),
        ...(args.pageSize !== undefined ? { pageSize: args.pageSize } : {}),
      });
      const includeContent = args.includeContent ?? 'unread';
      if (includeContent === 'none') return jsonContent(page);
      const threads = await mapLimit(page.threads, 5, async (thread) => {
        // Read threads are skipped by default: each fetch is one more Aula
        // request, and the agent usually only summarises what's new.
        if (includeContent === 'unread' && thread.read) return thread;
        try {
          const { messages } = await client.getMessagesForThread(thread.id);
          const newest = newestMessage(messages);
          return {
            ...thread,
            latest: newest
              ? { readable: true, ...previewMessage(newest) }
              : { readable: false, error: 'no_messages', retryable: false },
          };
        } catch (err) {
          const failure = describeReadFailure(err);
          // Thread metadata (subject, sender, unread) is kept; only the body is
          // withheld. `sensitive` lets the client render a clear row for it.
          return {
            ...thread,
            ...(failure.error === 'step_up_required' ? { sensitive: true } : {}),
            latest: failure,
          };
        }
      });
      return jsonContent({ ...page, threads });
    },
  );

  // --- aula.ugeplan.* ------------------------------------------------------
  //
  // Each provider has its own tool. The agent picks the right one based on
  // the institution-to-provider mapping (currently: try whichever the
  // school uses; long term, plumb this into discover).

  const integrationContextShape = {
    childIds: z.array(z.number().int().positive()).min(1),
    institutionCodes: z.array(z.string().min(1)).min(1),
    isoWeek: z
      .string()
      .regex(/^\d{4}-W\d{2}$/)
      .optional()
      .describe('ISO week, e.g. "2026-W18". Defaults to the current week.'),
  } as const;

  async function buildIntegrationCtx(args: {
    childIds: number[];
    institutionCodes: string[];
    isoWeek?: string | undefined;
  }) {
    const client = await context.getClient();
    const record = context.record;
    if (!record) throw new Error('AulaContext: no token record loaded');
    // EasyIQ / MU / Meebook want the numeric guardian user-id (from
    // getProfileContext). Systematic uses the literal MitID username for its
    // sessionId — that's the only integration where `sessionId` and the
    // numeric id differ. SystematicClient currently reads `ctx.sessionId`
    // (= username), so we keep that field as the username and put the
    // numeric id under `guardianId` for the other plugins.
    const guardianUserId = await context.getGuardianUserId();

    // SkolePortal's `x-childfilter` header takes the opaque per-child userId
    // (alphanumeric token), not the numeric child profile id. Look it up
    // from the profiles list, aligned with childIds by index. Missing → "".
    const profilesData = await client.getProfilesByLogin();
    const userIdByChildId = new Map<number, string>();
    for (const profile of profilesData.profiles ?? []) {
      for (const child of profile.children ?? []) {
        if (child.userId != null) {
          userIdByChildId.set(child.id, String(child.userId));
        }
      }
    }
    const childUserIds = args.childIds.map((id) => userIdByChildId.get(id) ?? '');

    return {
      isoWeek: args.isoWeek ?? isoWeekString(),
      sessionId: record.username,
      guardianId: guardianUserId,
      childIds: args.childIds,
      childUserIds,
      institutionCodes: args.institutionCodes,
    };
  }

  server.registerTool(
    'aula.ugeplan.easyiq',
    {
      title: 'EasyIQ weekly plan',
      description:
        'Weekly plan from EasyIQ for the given children. Use when the school is on EasyIQ.',
      inputSchema: integrationContextShape,
    },
    async (args) => {
      const easyiq = await context.getEasyIq();
      return jsonContent(await easyiq.getWeekPlan(await buildIntegrationCtx(args)));
    },
  );

  server.registerTool(
    'aula.ugeplan.meebook',
    {
      title: 'Meebook weekly plan',
      description:
        'Weekly plan from Meebook for the given children. Use when the school is on Meebook.',
      inputSchema: integrationContextShape,
    },
    async (args) => {
      const meebook = await context.getMeebook();
      return jsonContent(await meebook.getWeekPlan(await buildIntegrationCtx(args)));
    },
  );

  server.registerTool(
    'aula.ugeplan.easyiq_skoleportal',
    {
      title: 'EasyIQ SkolePortal weekly plan',
      description:
        'Weekly plan from EasyIQ SkolePortal (widget 0128) — a different EasyIQ product than ' +
        '`aula.ugeplan.easyiq` (widget 0001). Use when discover.detectedWidgets contains "0128".',
      inputSchema: integrationContextShape,
    },
    async (args) => {
      const sp = await context.getEasyIqSkoleportal();
      return jsonContent(await sp.getWeekPlan(await buildIntegrationCtx(args)));
    },
  );

  server.registerTool(
    'aula.lektier.easyiq',
    {
      title: 'EasyIQ Lektier (homework)',
      description:
        'Homework items from EasyIQ Lektier (widget 0142) — same vendor as ' +
        '`aula.ugeplan.easyiq_skoleportal` but a separate "Lektier" product. ' +
        'Use when discover.detectedWidgets contains "0142".',
      inputSchema: integrationContextShape,
    },
    async (args) => {
      const lektier = await context.getEasyIqLektier();
      return jsonContent(await lektier.getLektier(await buildIntegrationCtx(args)));
    },
  );

  server.registerTool(
    'aula.opgaver.minuddannelse',
    {
      title: 'Min Uddannelse opgaveliste',
      description:
        'Homework / task list from Min Uddannelse for the given children. `content` holds ' +
        "the forløb name plus the teacher's description as plain text, fetched through a " +
        'minuddannelse.net session; if that fails the items come back title-only with a warning.',
      inputSchema: integrationContextShape,
    },
    async (args) => {
      const mu = await context.getMinUddannelse();
      return jsonContent(await mu.getOpgaver(await buildIntegrationCtx(args)));
    },
  );

  server.registerTool(
    'aula.ugebrev.minuddannelse',
    {
      title: 'Min Uddannelse ugebrev',
      description: 'Weekly newsletter (ugebrev) from Min Uddannelse.',
      inputSchema: integrationContextShape,
    },
    async (args) => {
      const mu = await context.getMinUddannelse();
      return jsonContent(await mu.getUgebrev(await buildIntegrationCtx(args)));
    },
  );

  server.registerTool(
    'aula.huskelisten.systematic',
    {
      title: 'Systematic Huskelisten reminders',
      description:
        'Homework reminders from Systematic. Args may include `from`/`to` ISO YYYY-MM-DD dates.',
      inputSchema: {
        ...integrationContextShape,
        fromDate: z
          .string()
          .regex(/^\d{4}-\d{2}-\d{2}$/)
          .optional(),
        toDate: z
          .string()
          .regex(/^\d{4}-\d{2}-\d{2}$/)
          .optional(),
      },
    },
    async (args) => {
      const sys = await context.getSystematic();
      const baseCtx = await buildIntegrationCtx(args);
      return jsonContent(
        await sys.getReminders({
          ...baseCtx,
          ...(args.fromDate ? { fromDate: args.fromDate } : {}),
          ...(args.toDate ? { toDate: args.toDate } : {}),
        }),
      );
    },
  );

  // --- aula.messages.get_thread --------------------------------------------

  server.registerTool(
    'aula.messages.get_thread',
    {
      title: 'Read a single thread',
      description:
        'Returns subject + every message in the thread. If the thread is sensitive, ' +
        'this tool does not throw: it returns `{ readable: false, error, message, action, ' +
        'retryable }`. `error: "step_up_required"` means the user must approve a MitID ' +
        'step-up (`aula login`); relay `action` to them.',
      inputSchema: {
        threadId: z.number().int().positive(),
        page: z.number().int().min(0).default(0).optional(),
      },
    },
    async (args) => {
      const client = await context.getClient();
      // Prime the guardian profile before fetching. Aula's
      // messaging.getMessagesForThread returns HTTP 403 if the
      // guardian profile hasn't been activated on the server side
      // this session, even with a fully step-up'd bearer. aula.discover
      // implicitly primes via getGuardianUserId() — but if the agent
      // calls get_thread directly (cached threadId from a prior turn,
      // skipping discover), no priming has happened. getGuardianUserId
      // memoises after the first call, so this is a no-op once primed.
      await context.getGuardianUserId();
      try {
        return jsonContent(
          await client.getMessagesForThread(args.threadId, {
            ...(args.page !== undefined ? { page: args.page } : {}),
          }),
        );
      } catch (e) {
        return jsonContent({ threadId: args.threadId, ...describeReadFailure(e) });
      }
    },
  );

  // --- aula.messages.get_attachment ----------------------------------------
  //
  // Download a message attachment server-side and return a local file path.
  // Necessary because Aula attachment URLs are CloudFront presigned links
  // with long opaque signatures; LLMs frequently corrupt them when echoing
  // the URL into other tool calls (the typical symptom is a chain of
  // MalformedSignature / AccessDenied 403s from S3 even though the URL is
  // still within its 1h validity window). Returning a local path keeps the
  // URL out of the model's emit path entirely.

  server.registerTool(
    'aula.messages.get_attachment',
    {
      title: 'Download a thread attachment to local disk',
      description:
        'Download an attachment from a thread message and write it to a ' +
        'local temporary file, returning the file path. Prefer this over ' +
        'passing Aula attachment URLs through the model — CloudFront ' +
        'presigned URLs are long opaque blobs that LLMs often mangle when ' +
        'echoing into tool calls (MalformedSignature / AccessDenied 403). ' +
        '`attachmentIndex` is zero-based across all attachments in the ' +
        'thread, flattened message-by-message in the order returned by ' +
        '`aula.messages.get_thread`.',
      inputSchema: messageAttachmentShape,
    },
    async (args) => {
      const result = await resolveMessageAttachment(context, args);
      if (!result.attachment) return jsonContent(result);
      return jsonContent(
        await downloadMessageAttachmentToDisk(
          result.attachment,
          `${args.threadId}-${args.attachmentIndex}`,
        ),
      );
    },
  );

  // --- aula.posts.get_attachment -------------------------------------------
  //
  server.registerTool(
    'aula.posts.get_attachment',
    {
      title: 'Download a post attachment to local disk',
      description:
        'Download an attachment from a news feed post and write it to a local ' +
        'temporary file, returning the path. Use `postId` and `attachmentIndex` from ' +
        '`aula.posts.list` with the default family scope and no unread filter. ' +
        'Repeat any `index` and `limit` used to list that page. The server re-fetches ' +
        'the page and only downloads direct HTTPS CloudFront attachments.',
      inputSchema: postAttachmentShape,
    },
    async (args) => {
      const result = await resolvePostAttachment(context, args);
      if (!result.attachment) return jsonContent(result);
      const download = await downloadRestrictedAttachment(result.attachment, ATTACHMENT_MAX_BYTES);
      if (download.failure) {
        return jsonContent(
          download.failure.error === 'unsupported_attachment_destination'
            ? { ...download.failure, postId: args.postId, attachmentIndex: args.attachmentIndex }
            : download.failure,
        );
      }
      return jsonContent(
        await writeAttachmentToDisk(
          result.attachment,
          `post-${args.postId}-${args.attachmentIndex}`,
          download.data,
        ),
      );
    },
  );

  // --- aula.utils.extract_pdf_text ------------------------------------------
  //
  server.registerTool(
    'aula.utils.extract_pdf_text',
    {
      title: 'Extract text from an Aula PDF attachment',
      description:
        'Extract text in memory from a verified Aula post or thread attachment. ' +
        'For a post, use the unfiltered family feed and repeat its index and limit. ' +
        'For a message, flatten attachments in the order returned by aula.messages.get_thread ' +
        'and repeat its page if used. Only direct HTTPS CloudFront links are supported. ' +
        'Paths and URLs are not accepted.',
      inputSchema: verifiedAttachmentInput,
    },
    async ({ source }) => {
      const download = await downloadVerifiedAttachment(context, source, PDF_MAX_BYTES);
      if (download.failure) return jsonContent({ ok: false, ...download.failure });

      if (!/^%PDF-(?:1\.[0-7]|2\.0)[\r\n]/.test(download.data.toString('latin1', 0, 9))) {
        return jsonContent({ ok: false, error: 'not_a_pdf' });
      }
      try {
        const { PDFParse } = await import('pdf-parse');
        const parser = new PDFParse({
          data: download.data,
          stopAtErrors: true,
          isEvalSupported: false,
          useSystemFonts: false,
          useWorkerFetch: false,
        });
        try {
          let text = '';
          for (let page = 1; ; page++) {
            const { total, text: pageText } = await parser.getText({ partial: [page] });
            const remaining = PDF_MAX_TEXT - text.length;
            text += pageText.slice(0, remaining);
            const hasMorePages = page < total;
            if (!hasMorePages || page === PDF_MAX_PAGES || text.length === PDF_MAX_TEXT) {
              return jsonContent({
                ok: true,
                text,
                pages: total,
                truncated: hasMorePages || pageText.length > remaining,
              });
            }
          }
        } finally {
          await parser.destroy();
        }
      } catch {
        return jsonContent({ ok: false, error: 'failed_to_read_pdf' });
      }
    },
  );

  server.registerTool(
    'aula.utils.extract_docx_text',
    {
      title: 'Extract text from an Aula Word attachment',
      description:
        'Extract paragraphs and table text from a verified, macro-free Word (.docx) attachment. ' +
        'Use the same post or message source reference as aula.utils.extract_pdf_text. ' +
        'Only direct HTTPS CloudFront links are supported. Paths and URLs are not accepted. ' +
        'Does not open embedded files or retrieve linked resources.',
      inputSchema: verifiedAttachmentInput,
    },
    async ({ source }) => {
      const download = await downloadVerifiedAttachment(context, source, DOCX_MAX_BYTES);
      if (download.failure) return jsonContent({ ok: false, ...download.failure });
      return jsonContent(await extractDocxText(download.data));
    },
  );
}
