/**
 * End-to-end MCP server integration test. Boots the Hono app + Streamable
 * HTTP transport in-process, dispatches real JSON-RPC requests via
 * `app.fetch()`, and asserts the wire shape MCP clients see.
 *
 * The AulaContext is faked so we never hit Aula. No network, no tokens.
 * Covers the dispatcher + transport layer that's otherwise untested.
 *
 * The MCP Streamable HTTP transport needs the Accept header to advertise
 * both `application/json` AND `text/event-stream`, even when
 * enableJsonResponse=true means responses are plain JSON. Real clients do
 * this; we replicate.
 */

import { afterAll, afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { mkdtemp, readdir, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { crc32, deflateRawSync } from 'node:zlib';
import type { AulaTokens } from '@aula-mcp/aula-auth';
import type { AulaClient, AulaPost, GetPostsArgs } from '@aula-mcp/aula-client';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { WebStandardStreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/webStandardStreamableHttp.js';
import { Hono } from 'hono';
import type { AulaContext } from './aula-context.ts';
import { registerTools } from './tools.ts';

const TOKENS: AulaTokens = {
  access_token: 'AT',
  refresh_token: 'RT',
  token_type: 'Bearer',
  expires_in: 3600,
  expires_at: Math.floor(Date.now() / 1000) + 3600,
  obtained_at: Math.floor(Date.now() / 1000),
};

/** Mirrors ATTACHMENT_MAX_BYTES in tools.ts (module-private there). */
const ATTACHMENT_MAX_BYTES = 50 * 1024 * 1024;
const PDF_MAX_BYTES = 10 * 1024 * 1024;
const PDF_MAX_TEXT = 100_000;
const PDF_TOOL = 'aula.utils.extract_pdf_text';
const DOCX_TOOL = 'aula.utils.extract_docx_text';
const MESSAGE_PDF_URL = 'https://dexample.cloudfront.net/thread-letter.pdf';
const WORD_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function docxFixture(
  body: string,
  {
    macro = false,
    extra = {},
    documentPrefix = '',
  }: { macro?: boolean; extra?: Record<string, string>; documentPrefix?: string } = {},
): Buffer {
  const parts = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      `<Override PartName="/word/document.xml" ContentType="${macro ? 'application/vnd.ms-word.document.macroEnabled.main+xml' : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'}"/>` +
      '</Types>',
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
    'word/document.xml': `${documentPrefix}<w:document xmlns:w="${WORD_NS}"><w:body>${body}</w:body></w:document>`,
    ...extra,
  };
  const files: Buffer[] = [];
  const directory: Buffer[] = [];
  let offset = 0;
  for (const [name, content] of Object.entries(parts)) {
    const filename = Buffer.from(name);
    const plain = Buffer.from(content);
    const compressed = deflateRawSync(plain);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc32(plain), 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(plain.length, 22);
    local.writeUInt16LE(filename.length, 26);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50);
    local.copy(central, 6, 4, 28);
    central.writeUInt32LE(offset, 42);
    files.push(local, filename, compressed);
    directory.push(central, filename);
    offset += local.length + filename.length + compressed.length;
  }
  const central = Buffer.concat(directory);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50);
  end.writeUInt16LE(directory.length / 2, 8);
  end.writeUInt16LE(directory.length / 2, 10);
  end.writeUInt32LE(central.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...files, central, end]);
}

/** Generate a tiny, valid PDF without a file fixture or a PDF writer dependency. */
function pdfFixture(pages: string[][]): Buffer {
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Kids [${pages.map((_, i) => `${4 + i * 2} 0 R`).join(' ')}] /Count ${pages.length} >>`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ];
  for (const lines of pages) {
    objects.push(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 600 800] /Resources << /Font << /F1 3 0 R >> >> /Contents ${objects.length + 2} 0 R >>`,
    );
    const stream = `BT /F1 10 Tf 12 TL 40 750 Td ${lines.map((line) => `(${line}) Tj T*`).join('\n')} ET\n`;
    objects.push(`<< /Length ${stream.length} >>\nstream\n${stream}endstream`);
  }
  let pdf = '%PDF-1.7\n';
  const offsets = objects.map((object, i) => {
    const offset = pdf.length;
    pdf += `${i + 1} 0 obj\n${object}\nendobj\n`;
    return offset;
  });
  const xref = pdf.length;
  pdf += `xref\n0 ${offsets.length + 1}\n0000000000 65535 f \n`;
  pdf += offsets.map((offset) => `${String(offset).padStart(10, '0')} 00000 n \n`).join('');
  pdf += `trailer\n<< /Size ${offsets.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return Buffer.from(pdf);
}

interface FakeAttachmentFile {
  name?: string;
  url?: string;
  mediaType?: string;
}

/** One attachment as Aula shapes it inside a thread message. */
interface FakeAttachment {
  file: FakeAttachmentFile | null;
  media?: { file: FakeAttachmentFile | null } | null;
}

/** Thread 77: three attachments spread over three messages, in wire order. */
const THREADS: Record<number, Array<{ attachments?: FakeAttachment[] }>> = {
  77: [
    {
      attachments: [
        { file: { name: 'kostplan.pdf', url: 'https://cdn.test/a', mediaType: 'application/pdf' } },
      ],
    },
    // No attachments at all — the flattening must skip straight past it.
    {},
    {
      attachments: [
        { file: { name: 'seddel.txt', url: 'https://cdn.test/b' } },
        // Path separators, to exercise the on-disk name scrubbing.
        { file: { name: '../../etc/pas swd.pdf', url: 'https://cdn.test/c' } },
      ],
    },
  ],
  78: [{}],
  // Thread 79: an image, which Aula sends with `file: null` and the envelope
  // under `media.file`, next to a document for contrast.
  79: [
    {
      attachments: [
        { file: null, media: { file: { name: 'Legegrupper.png', url: 'https://cdn.test/img' } } },
        { file: { name: 'brev.pdf', url: 'https://cdn.test/doc' }, media: null },
      ],
    },
  ],
  80: [{ attachments: [{ file: { url: MESSAGE_PDF_URL } }] }],
};

const POST_ATTACHMENT_URL =
  'https://dexample.cloudfront.net/program.pdf?Signature=demo%2Bsignature&Key-Pair-Id=fixture';
const POSTS: AulaPost[] = [
  {
    id: 314,
    attachments: [
      { name: 'Not a downloadable file' },
      {
        file: {
          name: 'Sommerfest program.pdf',
          url: POST_ATTACHMENT_URL,
          mediaType: 'application/pdf',
        },
      },
    ],
  },
  {
    id: 42,
    attachments: [
      { name: 'Bålhytten på Ærø - lørdag.pdf', url: 'https://dexample.cloudfront.net/dansk' },
      { name: '../Bålhytten/ø\u0000.pdf', url: 'https://dexample.cloudfront.net/dansk-2' },
      { name: 'unsupported.txt', url: 'https://cdn.test/unsupported' },
      { name: 'non-https.txt', url: 'http://dexample.cloudfront.net/unsupported' },
    ],
  },
];

interface FakeOptions {
  /** Thread id to its messages, for aula.messages.get_attachment. */
  threads?: Record<number, Array<{ attachments?: FakeAttachment[] }>>;
  /** Every presence.updatePresenceTemplate arg object, in call order. */
  templateWrites?: unknown[];
}

function fakeContext(opts: FakeOptions = {}): AulaContext {
  const fakeClient = {
    currentApiVersion: 22,
    async getProfilesByLogin() {
      return {
        profiles: [
          {
            id: 1,
            name: 'Casper',
            children: [
              {
                id: 1001,
                name: 'Emilie',
                userId: 2001,
                institutionProfile: {
                  id: 9001,
                  institutionName: 'Demo Skole',
                  institutionCode: 'D12345',
                },
              },
            ],
          },
        ],
      };
    },
    async getProfileContext() {
      return {
        userId: 5000,
        pageConfiguration: {
          widgetConfigurations: [
            { widget: { widgetId: '0001' } },
            { widget: { widgetId: '0030' } },
          ],
        },
      };
    },
    async getPresenceTemplates() {
      return {
        presenceWeekTemplates: [{ institutionProfile: { id: 9001 }, dayTemplates: [] }],
      };
    },
    async updatePresenceTemplate(args: unknown) {
      opts.templateWrites?.push(args);
      return { id: 4242, status: 'created' };
    },
    async getMessagesForThread(threadId: number) {
      return { subject: 'Sommerfest', messages: opts.threads?.[threadId] ?? [] };
    },
    async getFamilyInstitutionProfileIds() {
      return [5000, 9001];
    },
    async getPosts(args: GetPostsArgs) {
      if (args.institutionProfileIds?.join(',') !== '5000,9001' || (args.onlyUnread ?? false)) {
        throw new Error('Expected the full family feed');
      }
      return { posts: args.index === 20 && args.limit === 10 ? POSTS : POSTS.slice(1) };
    },
  };
  return {
    record: {
      version: 1 as const,
      username: 'cj',
      tokens: TOKENS,
      identityName: 'Forælder',
      saved_at: Math.floor(Date.now() / 1000),
    },
    async getClient(): Promise<AulaClient> {
      return fakeClient as unknown as AulaClient;
    },
    async getGuardianUserId(): Promise<string> {
      return '5000';
    },
  } as unknown as AulaContext;
}

interface JsonRpcRequest {
  jsonrpc: '2.0';
  id: number;
  method: string;
  params?: unknown;
}

interface JsonRpcResponse {
  jsonrpc: '2.0';
  id: number;
  result?: unknown;
  error?: { code: number; message: string };
}

interface Harness {
  /** Send one JSON-RPC request over the transport, handshaking first. */
  rpc(req: JsonRpcRequest): Promise<JsonRpcResponse>;
  /** `tools/call` plus JSON.parse of the single text content block. */
  call(id: number, name: string, args: Record<string, unknown>): Promise<Record<string, unknown>>;
  /** Every tool name from `tools/list`. */
  toolNames(id: number): Promise<string[]>;
  close(): Promise<void>;
}

/**
 * A live server + transport pair behind `app.fetch()`. A factory rather than
 * a module-level singleton because the write tools are registered off
 * AULA_MCP_WRITE at `registerTools` time, so covering both states needs two
 * independently-registered servers in the same file.
 */
async function createHarness(context: AulaContext): Promise<Harness> {
  const app = new Hono();
  const mcp = new McpServer(
    { name: 'aula-mcp-test', version: '0.0.0-test' },
    { capabilities: { tools: {} } },
  );
  registerTools(mcp, context);
  // Stateful mode — the SDK forbids reusing a stateless transport across
  // requests, which a multi-test suite necessarily does. Mirror what
  // production does in server.ts.
  const transport = new WebStandardStreamableHTTPServerTransport({
    enableJsonResponse: true,
    sessionIdGenerator: () => crypto.randomUUID(),
  });
  await mcp.connect(transport);
  app.post('/mcp', (c) => transport.handleRequest(c.req.raw));
  app.get('/mcp', (c) => transport.handleRequest(c.req.raw));
  app.delete('/mcp', (c) => transport.handleRequest(c.req.raw));

  // Track the session id across requests (the transport echoes one in the
  // initialize response and expects it back on every subsequent call).
  let sessionId: string | undefined;

  function headers(): Record<string, string> {
    const h: Record<string, string> = {
      'content-type': 'application/json',
      accept: 'application/json, text/event-stream',
    };
    if (sessionId) h['mcp-session-id'] = sessionId;
    return h;
  }

  async function post(body: unknown): Promise<Response> {
    const res = await app.fetch(
      new Request('http://test/mcp', {
        method: 'POST',
        headers: headers(),
        body: JSON.stringify(body),
      }),
    );
    // Capture the session id the server allocates on initialize.
    const echoedSessionId = res.headers.get('mcp-session-id');
    if (echoedSessionId) sessionId = echoedSessionId;
    return res;
  }

  async function send(req: JsonRpcRequest): Promise<JsonRpcResponse> {
    const res = await post(req);
    if (res.status !== 200) {
      const body = await res.text();
      throw new Error(`Transport returned ${res.status}: ${body.slice(0, 500)}`);
    }
    const body = await res.text();
    // Response can be plain JSON or an SSE event with `data: { ... }` line.
    if (res.headers.get('content-type')?.includes('text/event-stream')) {
      const dataLine = body.split('\n').find((l) => l.startsWith('data:'));
      if (!dataLine) throw new Error(`SSE response had no data line: ${body}`);
      return JSON.parse(dataLine.slice(5).trim()) as JsonRpcResponse;
    }
    return JSON.parse(body) as JsonRpcResponse;
  }

  let initialised = false;

  async function init(): Promise<void> {
    if (initialised) return;
    // The MCP transport requires an `initialize` handshake before tool calls.
    await send({
      jsonrpc: '2.0',
      id: 0,
      method: 'initialize',
      params: {
        protocolVersion: '2024-11-05',
        capabilities: {},
        clientInfo: { name: 'aula-mcp-test-client', version: '0.0.0' },
      },
    });
    // Per spec, send an `initialized` notification (no id) before tool calls.
    await post({ jsonrpc: '2.0', method: 'notifications/initialized' });
    initialised = true;
  }

  async function rpc(req: JsonRpcRequest): Promise<JsonRpcResponse> {
    await init();
    return send(req);
  }

  return {
    rpc,
    async call(id, name, args) {
      const r = await rpc({
        jsonrpc: '2.0',
        id,
        method: 'tools/call',
        params: { name, arguments: args },
      });
      expect(r.error).toBeUndefined();
      const result = r.result as { content: Array<{ type: string; text: string }> };
      const first = result.content[0];
      if (!first) throw new Error(`${name} returned no content`);
      expect(first.type).toBe('text');
      return JSON.parse(first.text) as Record<string, unknown>;
    },
    async toolNames(id) {
      const r = await rpc({ jsonrpc: '2.0', id, method: 'tools/list' });
      expect(r.error).toBeUndefined();
      const { tools } = r.result as { tools: Array<{ name: string }> };
      return tools.map((t) => t.name);
    },
    async close() {
      await mcp.close();
    },
  };
}

/** Set (or clear) an env var, returning the previous value for restoring. */
function setEnv(key: string, value: string | undefined): string | undefined {
  const previous = process.env[key];
  if (value === undefined) delete process.env[key];
  else process.env[key] = value;
  return previous;
}

let harness: Harness;

beforeAll(async () => {
  harness = await createHarness(fakeContext({ threads: THREADS }));
});

afterAll(async () => {
  await harness.close();
});

describe('MCP server: tools/list', () => {
  test('returns every registered tool with its name and description', async () => {
    const names = await harness.toolNames(1);
    expect(names).toContain('aula.discover');
    expect(names).toContain('aula.profiles.list');
    expect(names).toContain('aula.presence.today');
    expect(names).toContain('aula.presence.templates');
    expect(names).toContain('aula.calendar.events');
    expect(names).toContain('aula.messages.list_threads');
    expect(names).toContain('aula.messages.get_thread');
    expect(names).toContain('aula.messages.get_attachment');
    expect(names).toContain('aula.notifications.list');
    expect(names).toContain('aula.posts.list');
    expect(names).toContain('aula.posts.get_attachment');
    expect(names).toContain('aula.ugeplan.easyiq');
    expect(names).toContain('aula.ugeplan.meebook');
    expect(names).toContain('aula.ugeplan.easyiq_skoleportal');
    expect(names).toContain('aula.opgaver.minuddannelse');
    expect(names).toContain('aula.ugebrev.minuddannelse');
    expect(names).toContain('aula.huskelisten.systematic');
    // aula.raw_request is NOT in the list because AULA_MCP_RAW isn't set.
    expect(names).not.toContain('aula.raw_request');
    // aula.presence.set_template is gated the same way behind AULA_MCP_WRITE.
    expect(names).not.toContain('aula.presence.set_template');
    // Same gate — reporting a child sick must never register on a read-only server.
    expect(names).not.toContain('aula.presence.report_sick');
  });
});

describe('MCP server: tools/call(aula.discover)', () => {
  test('returns a parseable manifest with our fake context', async () => {
    const manifest = (await harness.call(2, 'aula.discover', {})) as unknown as {
      user: { username: string };
      children: Array<{ name: string }>;
      detectedWidgets: string[];
      capabilities: Record<string, { tools: string[] }>;
    };
    expect(manifest.user.username).toBe('cj');
    expect(manifest.children[0]?.name).toBe('Emilie');
    expect(manifest.detectedWidgets).toEqual(['0001', '0030']);
    // EasyIQ (0001) should be listed first for ugeplan since it's detected.
    expect(manifest.capabilities.ugeplan?.tools[0]).toBe('aula.ugeplan.easyiq');
  });
});

describe('MCP server: tools/call(aula.presence.templates)', () => {
  test('returns the presenceWeekTemplates payload', async () => {
    const data = (await harness.call(5, 'aula.presence.templates', {
      childIds: [9001],
    })) as unknown as {
      presenceWeekTemplates: Array<{ institutionProfile: { id: number } }>;
    };
    expect(data.presenceWeekTemplates[0]?.institutionProfile.id).toBe(9001);
  });
});

describe('MCP server: tools/call validation', () => {
  test('rejects unknown tool name with an error response', async () => {
    const r = await harness.rpc({
      jsonrpc: '2.0',
      id: 3,
      method: 'tools/call',
      params: { name: 'aula.this_does_not_exist', arguments: {} },
    });
    // Either the result is an `isError: true` content payload, or there's a
    // top-level error field. Both are valid MCP shapes; accept either.
    if (r.error) {
      expect(r.error.message.length).toBeGreaterThan(0);
    } else {
      const result = r.result as { isError?: boolean; content?: unknown };
      expect(result.isError).toBe(true);
    }
  });

  test('rejects invalid argument shape (childIds must be non-empty array)', async () => {
    const r = await harness.rpc({
      jsonrpc: '2.0',
      id: 4,
      method: 'tools/call',
      params: { name: 'aula.presence.today', arguments: { childIds: [] } },
    });
    // Zod min(1) → validation error somewhere in the response.
    const text = JSON.stringify(r);
    expect(text.toLowerCase()).toMatch(/error|invalid|too small/);
  });
});

// ---------------------------------------------------------------------------
// aula.presence.set_template — the write gate
// ---------------------------------------------------------------------------

describe('MCP server: tools/call(aula.presence.set_template)', () => {
  let writeHarness: Harness;
  const writes: unknown[] = [];

  beforeAll(async () => {
    // The gate is read at registration time, so flip it around createHarness
    // and put it straight back — nothing else in the file should see it set.
    const previous = setEnv('AULA_MCP_WRITE', '1');
    try {
      writeHarness = await createHarness(fakeContext({ templateWrites: writes }));
    } finally {
      setEnv('AULA_MCP_WRITE', previous);
    }
  });

  afterAll(async () => {
    await writeHarness.close();
  });

  afterEach(() => {
    writes.length = 0;
  });

  test('is advertised in tools/list when AULA_MCP_WRITE=1', async () => {
    const names = await writeHarness.toolNames(10);
    expect(names).toContain('aula.presence.set_template');
    // The other write tools share the one gate, so they arrive together.
    expect(names).toContain('aula.presence.report_sick');
    expect(names).toContain('aula.messages.mark_read');
    expect(names).toContain('aula.messages.reply');
  });

  test('happy path: routes through to the client and returns { ok: true, result }', async () => {
    const out = await writeHarness.call(11, 'aula.presence.set_template', {
      institutionProfileId: 9001,
      date: '2026-06-01',
      activityType: 'picked_up_by',
      entryTime: '08:00',
      exitTime: '15:30',
      pickedUpBy: 'Farmor',
      comment: 'Farmor henter',
    });
    expect(out.ok).toBe(true);
    expect(out.result).toEqual({ id: 4242, status: 'created' });
    // The tool must hand the client exactly what the caller asked for, with
    // repeatPattern defaulted rather than left undefined.
    expect(writes).toEqual([
      {
        institutionProfileId: 9001,
        date: '2026-06-01',
        activityType: 'picked_up_by',
        repeatPattern: 'never',
        entryTime: '08:00',
        exitTime: '15:30',
        pickedUpBy: 'Farmor',
        comment: 'Farmor henter',
      },
    ]);
  });

  test('a repeating template forwards repeatPattern and repeatUntil', async () => {
    const out = await writeHarness.call(12, 'aula.presence.set_template', {
      institutionProfileId: 9001,
      date: '2026-06-01',
      activityType: 'send_home',
      exitTime: '15:00',
      repeat: 'every_2_weeks',
      repeatUntil: '2026-06-30',
    });
    expect(out.ok).toBe(true);
    expect(writes).toEqual([
      {
        institutionProfileId: 9001,
        date: '2026-06-01',
        activityType: 'send_home',
        repeatPattern: 'every_2_weeks',
        exitTime: '15:00',
        repeatUntil: '2026-06-30',
      },
    ]);
  });

  test('cross-field validation fails before the client is called', async () => {
    const out = await writeHarness.call(13, 'aula.presence.set_template', {
      institutionProfileId: 9001,
      date: '2026-06-01',
      // picked_up_by without pickedUpBy — validateSetTemplateArgs rejects it.
      activityType: 'picked_up_by',
      exitTime: '15:30',
    });
    expect(out.error).toBe('invalid_arguments');
    expect((out.problems as string[])[0]).toContain('pickedUpBy');
    expect(writes).toEqual([]);
  });

  test('Zod rejects a malformed date before the handler runs', async () => {
    const r = await writeHarness.rpc({
      jsonrpc: '2.0',
      id: 14,
      method: 'tools/call',
      params: {
        name: 'aula.presence.set_template',
        arguments: {
          institutionProfileId: 9001,
          date: '01-06-2026',
          activityType: 'send_home',
        },
      },
    });
    expect(JSON.stringify(r).toLowerCase()).toMatch(/error|invalid/);
    expect(writes).toEqual([]);
  });
});

// ---------------------------------------------------------------------------
// aula.messages.get_attachment / aula.posts.get_attachment
//
// Covers the standalone downloads and the in-memory PDF tool.
//
// `fetch` is stubbed for the whole block: the tool deliberately uses plain
// global fetch (the CloudFront signature in the URL is the auth), and the
// harness itself never touches global fetch — it dispatches through
// `app.fetch()`. Downloads land in a per-run temp dir via
// AULA_MCP_ATTACHMENTS_DIR, removed in afterAll.
// ---------------------------------------------------------------------------

describe('MCP server: attachment downloads and PDF extraction', () => {
  let dir: string;
  let previousDir: string | undefined;
  let realFetch: typeof globalThis.fetch;
  let requested: string[] = [];

  beforeAll(async () => {
    dir = await mkdtemp(join(tmpdir(), 'aula-mcp-attachments-'));
    previousDir = setEnv('AULA_MCP_ATTACHMENTS_DIR', dir);
    realFetch = globalThis.fetch;
  });

  afterAll(async () => {
    globalThis.fetch = realFetch;
    setEnv('AULA_MCP_ATTACHMENTS_DIR', previousDir);
    await rm(dir, { recursive: true, force: true });
  });

  afterEach(() => {
    globalThis.fetch = realFetch;
  });

  /** Replace global fetch with one that records URLs and replays `respond`. */
  function stubFetch(respond: (url: string, init?: RequestInit) => Response): void {
    requested = [];
    globalThis.fetch = ((input: string | URL | Request, init?: RequestInit) => {
      const url = typeof input === 'string' ? input : input instanceof URL ? input.href : input.url;
      requested.push(url);
      return Promise.resolve(respond(url, init));
    }) as unknown as typeof globalThis.fetch;
  }

  test('downloads into AULA_MCP_ATTACHMENTS_DIR and returns the path', async () => {
    stubFetch(() => new Response('%PDF-1.7 madplan'));
    const out = await harness.call(20, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 0,
    });

    expect(out.ok).toBe(true);
    expect(out.filename).toBe('kostplan.pdf');
    expect(out.mediaType).toBe('application/pdf');
    expect(out.bytes).toBe(16);
    // The override is honoured, and the on-disk name is prefixed thread-index
    // so two sources can't collide in the shared directory.
    expect(dirname(out.path as string)).toBe(dir);
    expect(out.path).toBe(join(dir, '77-0-kostplan.pdf'));
    expect(await readFile(out.path as string, 'utf8')).toBe('%PDF-1.7 madplan');
    expect(requested).toEqual(['https://cdn.test/a']);
  });

  test('attachmentIndex flattens across messages in order', async () => {
    stubFetch(() => new Response('seddel'));
    const out = await harness.call(21, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 1,
    });
    // Index 1 lives on the *third* message — the empty one in between must
    // not consume an index.
    expect(out.filename).toBe('seddel.txt');
    expect(requested).toEqual(['https://cdn.test/b']);
    // No mediaType on this attachment, so the key is omitted rather than null.
    expect('mediaType' in out).toBe(false);
  });

  test('sanitises path separators out of the on-disk filename', async () => {
    stubFetch(() => new Response('x'));
    const out = await harness.call(22, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 2,
    });
    // `filename` echoes what Aula sent; only the on-disk name is scrubbed.
    expect(out.filename).toBe('../../etc/pas swd.pdf');
    expect(out.path).toBe(join(dir, '77-2-.._.._etc_pas swd.pdf'));
    // The whole point: nothing escapes the attachments directory.
    expect(dirname(out.path as string)).toBe(dir);
  });

  test('downloads image attachments from media.file', async () => {
    stubFetch(() => new Response('png'));
    const out = await harness.call(25, 'aula.messages.get_attachment', {
      threadId: 79,
      attachmentIndex: 0,
    });
    expect(out.ok).toBe(true);
    expect(out.filename).toBe('Legegrupper.png');
    expect(out.path).toBe(join(dir, '79-0-Legegrupper.png'));
    expect(requested).toEqual(['https://cdn.test/img']);
  });

  test('a document next to an image still downloads from file', async () => {
    stubFetch(() => new Response('%PDF'));
    const out = await harness.call(26, 'aula.messages.get_attachment', {
      threadId: 79,
      attachmentIndex: 1,
    });
    expect(out.filename).toBe('brev.pdf');
    expect(requested).toEqual(['https://cdn.test/doc']);
  });

  test('attachment_not_found when the index is past the end', async () => {
    stubFetch(() => {
      throw new Error('fetch must not be called for a missing attachment');
    });
    const out = await harness.call(23, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 99,
    });
    expect(out.error).toBe('attachment_not_found');
    expect(out.threadId).toBe(77);
    expect(out.attachmentIndex).toBe(99);
    expect(out.totalAttachments).toBe(3);
    expect(requested).toEqual([]);
  });

  test('attachment_not_found on a thread with no attachments at all', async () => {
    stubFetch(() => {
      throw new Error('fetch must not be called for a missing attachment');
    });
    const out = await harness.call(24, 'aula.messages.get_attachment', {
      threadId: 78,
      attachmentIndex: 0,
    });
    expect(out.error).toBe('attachment_not_found');
    expect(out.totalAttachments).toBe(0);
  });

  test('download_failed carries the CloudFront status and body excerpt', async () => {
    stubFetch(
      () =>
        new Response('<Error><Code>AccessDenied</Code></Error>', {
          status: 403,
          statusText: 'Forbidden',
        }),
    );
    const out = await harness.call(25, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 0,
    });
    expect(out.ok).toBeUndefined();
    expect(out.error).toBe('download_failed');
    expect(out.httpStatus).toBe(403);
    expect(out.filename).toBe('kostplan.pdf');
    expect(out.body).toContain('AccessDenied');
    expect(out.path).toBeUndefined();
  });

  test('attachment_too_large from the declared content-length, before reading the body', async () => {
    let bodyRead = false;
    stubFetch(() => {
      const res = new Response('tiny', {
        headers: { 'content-length': String(ATTACHMENT_MAX_BYTES + 1) },
      });
      // Flag any attempt to buffer the body — the declared-size check must
      // short-circuit first rather than pull 50MB down before rejecting it.
      Object.defineProperty(res, 'arrayBuffer', {
        value: () => {
          bodyRead = true;
          return Promise.resolve(new ArrayBuffer(4));
        },
      });
      return res;
    });
    const out = await harness.call(26, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 0,
    });
    expect(out.error).toBe('attachment_too_large');
    expect(out.bytes).toBe(ATTACHMENT_MAX_BYTES + 1);
    expect(out.maxBytes).toBe(ATTACHMENT_MAX_BYTES);
    expect(out.filename).toBe('kostplan.pdf');
    expect(bodyRead).toBe(false);
  });

  test('attachment_too_large from the actual bytes when content-length is absent', async () => {
    // No content-length header at all — the declared check passes and only
    // the post-download byte count catches it.
    stubFetch(() => new Response(new Uint8Array(ATTACHMENT_MAX_BYTES + 1)));
    const out = await harness.call(27, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 0,
    });
    expect(out.error).toBe('attachment_too_large');
    expect(out.bytes).toBe(ATTACHMENT_MAX_BYTES + 1);
    expect(out.maxBytes).toBe(ATTACHMENT_MAX_BYTES);
    expect(out.path).toBeUndefined();
  });

  test('a file exactly on the cap is still accepted', async () => {
    stubFetch(() => new Response(new Uint8Array(ATTACHMENT_MAX_BYTES)));
    const out = await harness.call(28, 'aula.messages.get_attachment', {
      threadId: 77,
      attachmentIndex: 1,
    });
    expect(out.ok).toBe(true);
    expect(out.bytes).toBe(ATTACHMENT_MAX_BYTES);
  });

  test('downloads the listed post attachment using the scoped feed page and Aula metadata', async () => {
    stubFetch(() => new Response('%PDF-1.7 nyhed'));
    const page = await harness.call(28, 'aula.posts.list', { index: 20, limit: 10 });
    expect(page.posts).toMatchObject([
      { id: 314, attachments: [{ attachmentIndex: 0, name: 'Sommerfest program.pdf' }] },
      { id: 42 },
    ]);
    expect(JSON.stringify(page)).not.toContain(POST_ATTACHMENT_URL);
    const out = await harness.call(29, 'aula.posts.get_attachment', {
      postId: 314,
      attachmentIndex: 0,
      index: 20,
      limit: 10,
      url: 'https://cdn.test/ignored',
      filename: 'ignored.pdf',
    });
    expect(out.ok).toBe(true);
    expect(out.path).toBe(join(dir, 'post-314-0-Sommerfest program.pdf'));
    expect(out.bytes).toBe(14);
    expect(out.mediaType).toBe('application/pdf');
    expect(requested).toEqual([POST_ATTACHMENT_URL]);
  });

  test('does not download when the post or its attachment is missing from the selected page', async () => {
    stubFetch(() => new Response('unexpected'));
    const missingPost = await harness.call(33, 'aula.posts.get_attachment', {
      postId: 314,
      attachmentIndex: 0,
    });
    const missingAttachment = await harness.call(34, 'aula.posts.get_attachment', {
      postId: 314,
      attachmentIndex: 1,
      index: 20,
      limit: 10,
    });
    expect(missingPost.error).toBe('post_not_found');
    expect(missingAttachment.error).toBe('attachment_not_found');
    expect(requested).toEqual([]);
  });

  test.each([2, 3])(
    'rejects unsupported post destination at index %i before fetch',
    async (attachmentIndex) => {
      stubFetch(() => new Response('unexpected'));
      const out = await harness.call(35, 'aula.posts.get_attachment', {
        postId: 42,
        attachmentIndex,
      });
      expect(out.error).toBe('unsupported_attachment_destination');
      expect(requested).toEqual([]);
    },
  );

  test('does not follow post attachment redirects or expose their contents', async () => {
    const target = 'https://cdn.test/redirected';
    stubFetch((_url, init) => {
      expect(init?.redirect).toBe('manual');
      return new Response('redirect details', { status: 302, headers: { location: target } });
    });
    const out = await harness.call(36, 'aula.posts.get_attachment', {
      postId: 42,
      attachmentIndex: 0,
    });
    expect(out).toEqual({
      error: 'download_failed',
      httpStatus: 302,
      filename: 'Bålhytten på Ærø - lørdag.pdf',
    });
    expect(requested).toEqual(['https://dexample.cloudfront.net/dansk']);
  });

  test('keeps Danish letters in the on-disk filename', async () => {
    // Regression guard: the sanitiser used `\w`, which is ASCII-only, so
    // every æ, ø and å in a real Aula attachment name became an underscore
    // — "Bålhytten" landed on disk as "B_lhytten".
    stubFetch(() => new Response('%PDF-1.7'));
    const out = await harness.call(31, 'aula.posts.get_attachment', {
      postId: 42,
      attachmentIndex: 0,
    });
    expect(out.ok).toBe(true);
    expect(out.path).toBe(join(dir, 'post-42-0-Bålhytten på Ærø - lørdag.pdf'));
    expect(dirname(out.path as string)).toBe(dir);
  });

  test('still scrubs separators and control characters from non-ASCII names', async () => {
    // Widening the class to \p{L} must not widen what escapes the directory.
    stubFetch(() => new Response('x'));
    const out = await harness.call(32, 'aula.posts.get_attachment', {
      postId: 42,
      attachmentIndex: 1,
    });
    expect(out.path).toBe(join(dir, 'post-42-1-.._Bålhytten_ø_.pdf'));
    expect(dirname(out.path as string)).toBe(dir);
  });

  test('returns only the HTTP status on an upstream post download failure', async () => {
    const response = new Response('private upstream details', { status: 404 });
    Object.defineProperty(response, 'text', {
      value: () => {
        throw new Error('upstream error body must not be read');
      },
    });
    stubFetch(() => response);
    const out = await harness.call(30, 'aula.posts.get_attachment', {
      postId: 314,
      attachmentIndex: 0,
      index: 20,
      limit: 10,
    });
    expect(out).toEqual({
      error: 'download_failed',
      httpStatus: 404,
      filename: 'Sommerfest program.pdf',
    });
  });

  test.each([
    {
      source: { type: 'post', postId: 314, attachmentIndex: 0, index: 20, limit: 10 },
      url: POST_ATTACHMENT_URL,
    },
    { source: { type: 'message', threadId: 80, attachmentIndex: 0 }, url: MESSAGE_PDF_URL },
  ])(
    'extracts text in memory from the verified $source.type attachment',
    async ({ source, url }) => {
      const before = await readdir(dir);
      stubFetch((_url, init) => {
        expect(init?.redirect).toBe('manual');
        return new Response(pdfFixture([['Offline fixture text']]));
      });
      const out = await harness.call(37, PDF_TOOL, { source });
      expect(out).toMatchObject({ ok: true, pages: 1, truncated: false });
      expect(out.text).toContain('Offline fixture text');
      expect(requested).toEqual([url]);
      expect(await readdir(dir)).toEqual(before);
    },
  );

  test('PDF references must resolve to an attachment of the selected parent', async () => {
    stubFetch(() => new Response('unexpected'));
    for (const [source, error] of [
      [{ type: 'post', postId: 314, attachmentIndex: 0 }, 'post_not_found'],
      [{ type: 'message', threadId: 78, attachmentIndex: 0 }, 'attachment_not_found'],
      [{ type: 'message', threadId: 77, attachmentIndex: 0 }, 'unsupported_attachment_destination'],
    ] as const) {
      const out = await harness.call(38, PDF_TOOL, { source });
      expect(out).toMatchObject({ ok: false, error });
    }
    expect(requested).toEqual([]);
  });

  test('PDF arguments reject local paths and URLs even alongside a verified reference', async () => {
    stubFetch(() => new Response('unexpected'));
    const source = { type: 'message', threadId: 80, attachmentIndex: 0 };
    for (const args of [
      { path: '/documents/test.pdf' },
      { source, path: '/documents/test.pdf' },
      { source: { ...source, url: 'https://cdn.test/test.pdf' } },
    ]) {
      const r = await harness.rpc({
        jsonrpc: '2.0',
        id: 39,
        method: 'tools/call',
        params: { name: PDF_TOOL, arguments: args },
      });
      expect(r.result).toMatchObject({ isError: true });
    }
    expect(requested).toEqual([]);
  });

  test.each([
    ['not a PDF', 'not_a_pdf'],
    ['%PDF-1.7\n', 'failed_to_read_pdf'],
  ])('rejects invalid PDF bytes even when served as application/pdf (%s)', async (body, error) => {
    stubFetch(() => new Response(body, { headers: { 'content-type': 'application/pdf' } }));
    const out = await harness.call(40, PDF_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toEqual({ ok: false, error });
  });

  test.each([true, false])(
    'cancels an oversized PDF stream (declared length: %s)',
    async (declared) => {
      let pulls = 0;
      let cancelled = false;
      const chunk = new Uint8Array(PDF_MAX_BYTES / 2);
      const body = new ReadableStream<Uint8Array>({
        pull(controller) {
          pulls++;
          controller.enqueue(chunk);
        },
        cancel() {
          cancelled = true;
        },
      });
      stubFetch(
        () =>
          new Response(body, {
            headers: declared ? { 'content-length': String(PDF_MAX_BYTES + 1) } : {},
          }),
      );
      const out = await harness.call(41, PDF_TOOL, {
        source: { type: 'message', threadId: 80, attachmentIndex: 0 },
      });
      expect(out).toMatchObject({
        ok: false,
        error: 'attachment_too_large',
        maxBytes: PDF_MAX_BYTES,
        bytes: declared ? PDF_MAX_BYTES + 1 : PDF_MAX_BYTES * 1.5,
      });
      expect(cancelled).toBe(true);
      expect(pulls).toBeLessThanOrEqual(declared ? 1 : 4);
    },
  );

  test('caps extracted PDF text and reports truncation', async () => {
    const lines = Array.from({ length: 60 }, () => 'abcdef '.repeat(12));
    stubFetch(() => new Response(pdfFixture(Array.from({ length: 24 }, () => lines))));
    const out = await harness.call(42, PDF_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toMatchObject({ ok: true, pages: 24, truncated: true });
    expect(out.text).toHaveLength(PDF_MAX_TEXT);
  });

  test('does not extract text past the PDF page limit', async () => {
    const pages = Array.from({ length: 50 }, () => ['Sample page']);
    stubFetch(() => new Response(pdfFixture([...pages, ['Beyond the page limit']])));
    const out = await harness.call(43, PDF_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toMatchObject({ ok: true, pages: 51, truncated: true });
    expect(out.text).toContain('Sample page');
    expect(out.text).not.toContain('Beyond the page limit');
  });

  test.each([
    {
      source: { type: 'post', postId: 314, attachmentIndex: 0, index: 20, limit: 10 },
      url: POST_ATTACHMENT_URL,
    },
    { source: { type: 'message', threadId: 80, attachmentIndex: 0 }, url: MESSAGE_PDF_URL },
  ])('reads Word body text in memory from a verified $source.type', async ({ source, url }) => {
    const before = await readdir(dir);
    stubFetch((_url, init) => {
      expect(init?.redirect).toBe('manual');
      return new Response(
        docxFixture(
          '<w:p><w:r><w:t>Newsletter &amp; dates</w:t></w:r></w:p>' +
            '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Monday</w:t><w:tab/><w:t>Trip</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
            '<w:p><w:r><w:instrText>FIELD</w:instrText><w:object><w:t>EMBEDDED</w:t></w:object></w:r></w:p>',
          {
            extra: {
              'word/_rels/document.xml.rels':
                '<Relationships><Relationship TargetMode="External" Target="https://cdn.test/resource"/></Relationships>',
            },
          },
        ),
      );
    });
    const out = await harness.call(44, DOCX_TOOL, { source });
    expect(out).toEqual({ ok: true, text: 'Newsletter & dates\nMonday\tTrip', truncated: false });
    expect(requested).toEqual([url]);
    expect(await readdir(dir)).toEqual(before);
  });

  test('Word extraction rejects unverified references, URLs and paths without fetching', async () => {
    stubFetch(() => new Response('unexpected'));
    const post = { type: 'post', postId: 314, attachmentIndex: 0 };
    expect(await harness.call(45, DOCX_TOOL, { source: post })).toMatchObject({
      ok: false,
      error: 'post_not_found',
    });
    for (const args of [
      { path: '/documents/news.docx' },
      { source: { ...post, index: 20, limit: 10, url: 'https://cdn.test/news.docx' } },
    ]) {
      const r = await harness.rpc({
        jsonrpc: '2.0',
        id: 46,
        method: 'tools/call',
        params: { name: DOCX_TOOL, arguments: args },
      });
      expect(r.result).toMatchObject({ isError: true });
    }
    expect(requested).toEqual([]);
  });

  test.each([
    ['non-ZIP', () => Buffer.from('not a Word file')],
    ['invalid Word XML', () => docxFixture('<w:p>')],
    ['macro-enabled', () => docxFixture('', { macro: true })],
    ['XML with DTD', () => docxFixture('', { documentPrefix: '<!DOCTYPE document>' })],
  ] as const)('rejects an invalid .docx package (%s)', async (_kind, bytes) => {
    stubFetch(() => new Response(bytes()));
    const out = await harness.call(47, DOCX_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toEqual({ ok: false, error: 'invalid_docx' });
  });

  test('cancels a Word download with an oversized compressed stream', async () => {
    let cancelled = false;
    const chunk = new Uint8Array(5 * 1024 * 1024);
    stubFetch(
      () =>
        new Response(
          new ReadableStream({
            pull(controller) {
              controller.enqueue(chunk);
            },
            cancel() {
              cancelled = true;
            },
          }),
        ),
    );
    const out = await harness.call(48, DOCX_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toMatchObject({
      ok: false,
      error: 'attachment_too_large',
      maxBytes: 10 * 1024 * 1024,
    });
    expect(cancelled).toBe(true);
  });

  test('rejects an oversized expanded Word document', async () => {
    stubFetch(() => new Response(docxFixture(`<!--${'x'.repeat(16 * 1024 * 1024)}-->`)));
    const out = await harness.call(49, DOCX_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toEqual({ ok: false, error: 'docx_resource_limit' });
  });

  test('rejects a Word package with too many entries even if their contents are small', async () => {
    const extra = Object.fromEntries(
      Array.from({ length: 510 }, (_, index) => [`word/media/fixture-${index}.txt`, '']),
    );
    stubFetch(() => new Response(docxFixture('', { extra })));
    const out = await harness.call(51, DOCX_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toEqual({ ok: false, error: 'docx_resource_limit' });
  });

  test('caps Word text separately from the expanded resource limit', async () => {
    stubFetch(
      () => new Response(docxFixture(`<w:p><w:r><w:t>${'x'.repeat(100_010)}</w:t></w:r></w:p>`)),
    );
    const out = await harness.call(50, DOCX_TOOL, {
      source: { type: 'message', threadId: 80, attachmentIndex: 0 },
    });
    expect(out).toMatchObject({ ok: true, truncated: true });
    expect(out.text).toHaveLength(100_000);
  });
});
