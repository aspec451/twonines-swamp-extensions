// deno-lint-ignore-file no-import-prefix
/**
 * Tech docs knowledge base search for swamp.
 *
 * Adapted from @twonines/sourcebot (MIT, Copyright (c) 2026 twonines): the
 * OAuth (PKCE) login, token refresh and MCP client are reused. Talks to the
 * knowledge base MCP endpoint given in the `url` global argument.
 *
 * @module
 */
import { z } from "npm:zod@4";

const LIMITS = { snippet: 200 } as const;

const GlobalArgsSchema = z.object({
  url: z.string().url().describe(
    "Full MCP endpoint URL (e.g. https://mcp.example.com/knowledgebase)",
  ),
  knowledgeBaseId: z.string().optional().describe(
    "Default knowledge base for query (ID from listKnowledgeBases)",
  ),
  dataSourceIds: z.array(z.string()).optional().describe(
    "Default data sources to narrow query to; omit to search all",
  ),
  timeoutMs: z.number().int().min(1000).max(600_000).default(60_000).describe(
    "Per-request timeout",
  ),
});
type GlobalArgs = z.infer<typeof GlobalArgsSchema>;

const SessionSchema = z.object({
  url: z.string(),
  resource: z.string().describe("OAuth resource indicator"),
  tokenEndpoint: z.string().describe("Discovered OAuth token endpoint"),
  clientId: z.string(),
  redirectUri: z.string(),
  accessToken: z.string().meta({ sensitive: true }),
  refreshToken: z.string().meta({ sensitive: true }).optional(),
  expiresAt: z.string().describe("ISO time the access token expires"),
  updatedAt: z.string(),
});
type Session = z.infer<typeof SessionSchema>;

const ResultSchema = z.object({
  method: z.string(),
  timestamp: z.string(),
  summary: z.string().describe("One-line outcome"),
  query: z.string().optional(),
  knowledgeBaseId: z.string().optional(),
  passages: z.array(z.unknown()).optional().describe("Raw passages"),
  capped: z.boolean().optional().describe(
    "True when numberOfResults was lowered to the cap",
  ),
  knowledgeBases: z.array(z.object({
    id: z.string(),
    name: z.string().optional(),
    description: z.string().optional(),
    type: z.string().optional(),
    dataSources: z.array(z.object({ id: z.string(), name: z.string() })),
  })).optional(),
  tools: z.array(z.record(z.string(), z.unknown())).optional(),
  text: z.string().optional().describe("Unparsed server response"),
});

const LoginArgs = z.object({
  port: z.number().int().min(1024).max(65535).default(53682).describe(
    "Loopback port for the OAuth redirect",
  ),
  openBrowser: z.boolean().default(true).describe(
    "Open the authorization URL in the default browser",
  ),
  timeoutSeconds: z.number().int().min(30).max(900).default(300),
});
const NoArgs = z.object({});

type Logger = { info(msg: string, props?: Record<string, unknown>): void };
type Ctx = {
  globalArgs: GlobalArgs;
  logger: Logger;
  signal?: AbortSignal;
  writeResource: (
    spec: string,
    name: string,
    data: Record<string, unknown>,
  ) => Promise<{ name: string }>;
  readResource?: (name: string) => Promise<Record<string, unknown> | null>;
};

/** Clamp a requested limit to its cap, recording a note when clamped. */
export function clamp(
  value: number,
  max: number,
  label: string,
  notes: string[],
): number {
  if (value > max) {
    notes.push(`${label} ${value} clamped to ${max}`);
    return max;
  }
  return value;
}

/** Shorten a string to `n` characters on one line. */
export function trim(s: string, n: number = LIMITS.snippet): string {
  const one = s.replace(/\s+/g, " ").trim();
  return one.length > n ? `${one.slice(0, n - 1)}…` : one;
}

function base(url: string): string {
  return url.replace(/\/+$/, "");
}

function b64url(bytes: Uint8Array): string {
  let s = "";
  for (const b of bytes) s += String.fromCharCode(b);
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

async function httpJson(
  url: string,
  init: RequestInit,
  timeoutMs: number,
): Promise<Record<string, unknown>> {
  const res = await fetch(url, {
    ...init,
    signal: AbortSignal.timeout(timeoutMs),
  });
  const text = await res.text();
  if (!res.ok) {
    throw new Error(
      `${init.method ?? "GET"} ${url} -> ${res.status}: ${trim(text, 300)}`,
    );
  }
  return JSON.parse(text);
}

type SessionBase = Pick<
  Session,
  | "url"
  | "resource"
  | "tokenEndpoint"
  | "clientId"
  | "redirectUri"
  | "refreshToken"
>;

function sessionFromToken(
  tok: Record<string, unknown>,
  prev: SessionBase,
): Session {
  if (typeof tok.access_token !== "string" || !tok.access_token) {
    throw new Error("OAuth token response has no access_token");
  }
  const now = Date.now();
  const expiresIn = Number(tok.expires_in ?? 3600);
  return {
    url: prev.url,
    resource: prev.resource,
    tokenEndpoint: prev.tokenEndpoint,
    clientId: prev.clientId,
    redirectUri: prev.redirectUri,
    accessToken: tok.access_token,
    refreshToken: (tok.refresh_token as string | undefined) ??
      prev.refreshToken,
    expiresAt: new Date(now + expiresIn * 1000).toISOString(),
    updatedAt: new Date(now).toISOString(),
  };
}

/** OAuth endpoints discovered for a knowledge base MCP endpoint. */
export type OAuthEndpoints = {
  resource: string;
  issuer: string;
  authorizationEndpoint: string;
  tokenEndpoint: string;
  registrationEndpoint: string;
};

/** Read `resource_metadata` (or the older `resource_metadata_uri`) from a WWW-Authenticate header. */
export function resourceMetadataFromChallenge(
  header: string | null,
): string | undefined {
  return header?.match(/resource_metadata(?:_uri)?="([^"]+)"/)?.[1];
}

/** RFC 8414 §3: insert the well-known suffix between the host and the issuer's path. */
export function wellKnownUrl(issuer: string, suffix: string): string {
  const u = new URL(issuer);
  const path = u.pathname.replace(/\/+$/, "");
  return `${u.origin}/.well-known/${suffix}${path}`;
}

async function getJson(
  url: string,
  timeoutMs: number,
): Promise<Record<string, unknown> | undefined> {
  const res = await fetch(url, {
    headers: { accept: "application/json" },
    signal: AbortSignal.timeout(timeoutMs),
  });
  if (!res.ok) {
    await res.body?.cancel();
    return undefined;
  }
  try {
    return await res.json();
  } catch {
    return undefined;
  }
}

/**
 * Discover the authorization server for the MCP endpoint `url`:
 * 1. RFC 9728 protected-resource metadata, located via the 401
 *    WWW-Authenticate challenge or the well-known path for the resource.
 * 2. RFC 8414 authorization-server metadata for the first listed server
 *    (falling back to OpenID Connect discovery).
 */
export async function discoverOAuth(
  url: string,
  timeoutMs: number,
): Promise<OAuthEndpoints> {
  const B = base(url);
  const mcp = B;
  const origin = new URL(B).origin;
  const candidates: string[] = [];
  const probe = await fetch(mcp, {
    method: "POST",
    headers: {
      "content-type": "application/json",
      accept: "application/json, text/event-stream",
    },
    body: JSON.stringify({
      jsonrpc: "2.0",
      id: 1,
      method: "initialize",
      params: {
        protocolVersion: "2025-06-18",
        capabilities: {},
        clientInfo: { name: "swamp-tech-docs", version: "1" },
      },
    }),
    signal: AbortSignal.timeout(timeoutMs),
  });
  await probe.body?.cancel();
  if (probe.ok) {
    throw new Error(
      `${mcp} accepted an unauthenticated request (anonymous access); no login is needed`,
    );
  }
  const fromChallenge = resourceMetadataFromChallenge(
    probe.headers.get("www-authenticate"),
  );
  if (fromChallenge) candidates.push(new URL(fromChallenge, origin).href);
  candidates.push(
    `${origin}/.well-known/oauth-protected-resource${new URL(B).pathname}`,
    `${origin}/.well-known/oauth-protected-resource`,
  );

  let prm: Record<string, unknown> | undefined;
  for (const c of [...new Set(candidates)]) {
    prm = await getJson(c, timeoutMs);
    if (prm) break;
  }
  const servers = prm?.authorization_servers;
  if (!Array.isArray(servers) || typeof servers[0] !== "string") {
    throw new Error(
      `No OAuth protected-resource metadata for ${mcp} (status ${probe.status}). The server may not support OAuth for MCP.`,
    );
  }
  const issuer = servers[0];
  const asm = await getJson(
    wellKnownUrl(issuer, "oauth-authorization-server"),
    timeoutMs,
  ) ?? await getJson(wellKnownUrl(issuer, "openid-configuration"), timeoutMs);
  if (!asm) {
    throw new Error(`No authorization-server metadata for issuer ${issuer}`);
  }
  const str = (k: string) =>
    typeof asm[k] === "string" && asm[k] ? asm[k] as string : undefined;
  const authorizationEndpoint = str("authorization_endpoint");
  const tokenEndpoint = str("token_endpoint");
  const registrationEndpoint = str("registration_endpoint");
  if (!authorizationEndpoint || !tokenEndpoint) {
    throw new Error(
      `Authorization server ${issuer} metadata lacks authorization_endpoint or token_endpoint`,
    );
  }
  if (!registrationEndpoint) {
    throw new Error(
      `Authorization server ${issuer} does not support dynamic client registration (no registration_endpoint)`,
    );
  }
  const methods = asm.code_challenge_methods_supported;
  if (Array.isArray(methods) && !methods.includes("S256")) {
    throw new Error(
      `Authorization server ${issuer} does not support PKCE S256`,
    );
  }
  const resolve = (u: string) => {
    const r = new URL(u, issuer);
    const loopback = ["localhost", "127.0.0.1", "[::1]"].includes(r.hostname);
    if (r.protocol !== "https:" && !(r.protocol === "http:" && loopback)) {
      throw new Error(`Refusing non-https OAuth endpoint ${r.href}`);
    }
    return r.href;
  };
  return {
    resource: typeof prm?.resource === "string" ? prm.resource : mcp,
    issuer,
    authorizationEndpoint: resolve(authorizationEndpoint),
    tokenEndpoint: resolve(tokenEndpoint),
    registrationEndpoint: resolve(registrationEndpoint),
  };
}

async function refresh(ctx: Ctx, s: Session): Promise<Session> {
  if (!s.refreshToken) {
    throw new Error(
      "Tech docs session expired and has no refresh token. Run the login method.",
    );
  }
  const tok = await httpJson(s.tokenEndpoint, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      grant_type: "refresh_token",
      refresh_token: s.refreshToken,
      client_id: s.clientId,
      resource: s.resource,
    }),
  }, ctx.globalArgs.timeoutMs).catch((e) => {
    throw new Error(
      `Tech docs token refresh failed (${
        (e as Error).message
      }). Run the login method.`,
    );
  });
  const next = sessionFromToken(tok, s);
  await ctx.writeResource("session", "session", next);
  return next;
}

async function getSession(ctx: Ctx, force = false): Promise<Session> {
  const raw = await ctx.readResource?.("session");
  if (!raw) {
    throw new Error("No Tech docs session. Run the login method first.");
  }
  const s = raw as unknown as Session;
  if (base(s.url) !== base(ctx.globalArgs.url)) {
    throw new Error(
      `Session is for ${s.url}, not ${ctx.globalArgs.url}. Run login again.`,
    );
  }
  if (force || Date.parse(s.expiresAt) - Date.now() < 60_000) {
    return await refresh(ctx, s);
  }
  return s;
}

/** Extract the JSON-RPC message with `id` from a JSON or SSE response body. */
export function parseRpc(
  body: string,
  contentType: string,
  id: number,
): Record<string, unknown> | undefined {
  const msgs: Record<string, unknown>[] = [];
  if (contentType.includes("text/event-stream")) {
    for (const line of body.split(/\r?\n/)) {
      if (line.startsWith("data:")) {
        try {
          msgs.push(JSON.parse(line.slice(5).trim()));
        } catch { /* ignore keepalives */ }
      }
    }
  } else if (body.trim()) {
    const parsed = JSON.parse(body);
    msgs.push(...(Array.isArray(parsed) ? parsed : [parsed]));
  }
  return msgs.find((m) => m.id === id);
}

type Rpc = { result: Record<string, unknown>; raw: string };

/** Send one MCP request: initialize, notify, then `method`. Retries once on 401. */
async function rpc(
  ctx: Ctx,
  method: string,
  params: Record<string, unknown>,
): Promise<Rpc> {
  let session = await getSession(ctx);
  for (let attempt = 0; attempt < 2; attempt++) {
    const endpoint = base(session.url);
    const headers: Record<string, string> = {
      "content-type": "application/json",
      accept: "application/json, text/event-stream",
      authorization: `Bearer ${session.accessToken}`,
    };
    const post = async (payload: unknown) => {
      const send = () =>
        fetch(endpoint, {
          method: "POST",
          headers,
          body: JSON.stringify(payload),
          signal: AbortSignal.timeout(ctx.globalArgs.timeoutMs),
        });
      const res = await send();
      if (res.status !== 429 && res.status !== 503) return res;
      // One retry, honoring Retry-After (capped at 10 s).
      await res.body?.cancel();
      const wait = Math.min(Number(res.headers.get("retry-after")) || 1, 10);
      await new Promise((r) => setTimeout(r, wait * 1000));
      return await send();
    };

    const init = await post({
      jsonrpc: "2.0",
      id: 1,
      method: "initialize",
      params: {
        protocolVersion: "2025-06-18",
        capabilities: {},
        clientInfo: { name: "swamp-tech-docs", version: "1" },
      },
    });
    if (init.status === 401 && attempt === 0) {
      await init.body?.cancel();
      session = await getSession(ctx, true);
      continue;
    }
    const initBody = await init.text();
    if (!init.ok) {
      throw new Error(
        `MCP initialize -> ${init.status}: ${trim(initBody, 300)}`,
      );
    }
    const sid = init.headers.get("mcp-session-id");
    headers["mcp-protocol-version"] = "2025-06-18";
    if (sid) headers["mcp-session-id"] = sid;
    await (await post({ jsonrpc: "2.0", method: "notifications/initialized" }))
      .body?.cancel();

    const res = await post({ jsonrpc: "2.0", id: 2, method, params });
    const raw = await res.text();
    if (!res.ok) {
      throw new Error(`MCP ${method} -> ${res.status}: ${trim(raw, 300)}`);
    }
    const msg = parseRpc(raw, res.headers.get("content-type") ?? "", 2);
    if (!msg) throw new Error(`MCP ${method}: no response message`);
    if (msg.error) {
      throw new Error(`MCP ${method} error: ${JSON.stringify(msg.error)}`);
    }
    return { result: msg.result as Record<string, unknown>, raw };
  }
  throw new Error("The server rejected the token after refresh. Run login.");
}

async function callRpc(
  ctx: Ctx,
  method: string,
  params: Record<string, unknown>,
): Promise<Record<string, unknown>> {
  return (await rpc(ctx, method, params)).result;
}

async function callTool(
  ctx: Ctx,
  name: string,
  args: Record<string, unknown>,
): Promise<string> {
  const r = await callRpc(ctx, "tools/call", { name, arguments: args });
  const content = (r.content ?? []) as { type: string; text?: string }[];
  const text = content.filter((c) => c.type === "text").map((c) => c.text ?? "")
    .join("\n");
  if (r.isError) throw new Error(`MCP ${name}: ${trim(text, 500)}`);
  return text;
}

function tryJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return undefined;
  }
}

type Passage = {
  content?: { text?: string };
  location?: { s3Location?: { uri?: string } };
  score?: number;
};

/** Map each source file to its original_url; only a document's first chunk has the front matter. */
export function urlsByUri(items: unknown[]): Map<string, string> {
  const m = new Map<string, string>();
  for (const it of items) {
    const p = (typeof it === "string" ? tryJson(it) : it) as
      | Passage
      | undefined;
    const uri = p?.location?.s3Location?.uri;
    const url = p?.content?.text?.match(/^original_url:\s*(\S+)/m)?.[1];
    if (uri && url) m.set(uri, url);
  }
  return m;
}

/** One line per passage: score, source URL, then the body without front matter. */
export function passageLine(
  raw: unknown,
  urls: Map<string, string> = new Map(),
): string {
  const p = (typeof raw === "string" ? tryJson(raw) : raw) as
    | Passage
    | undefined;
  const text = p?.content?.text;
  if (typeof text !== "string") return trim(String(raw), 400);
  const uri = p?.location?.s3Location?.uri ?? "";
  const url = text.match(/^original_url:\s*(\S+)/m)?.[1] ??
    urls.get(uri) ?? uri;
  const body = text.replace(/^---\n[\s\S]*?\n---\n/, "");
  const score = typeof p?.score === "number" ? p.score.toFixed(2) : "?";
  return `[${score}] ${url}  ${trim(body, 300)}`;
}

const ListArgs = NoArgs;
const QueryArgs = z.object({
  query: z.string().describe("Natural language question"),
  knowledgeBaseId: z.string().optional().describe(
    "ID from listKnowledgeBases; defaults to the behavior's knowledgeBaseId",
  ),
  dataSourceIds: z.array(z.string()).optional().describe(
    "Narrow to these data source IDs; defaults to the behavior's dataSourceIds",
  ),
  numberOfResults: z.number().int().min(1).default(5).describe(
    "Default 5, max 20",
  ),
  reranking: z.boolean().default(false),
});

async function saveResult(
  ctx: Ctx,
  method: string,
  data: Record<string, unknown> & { summary: string },
): Promise<{ dataHandles: { name: string }[] }> {
  const handle = await ctx.writeResource("result", method, {
    method,
    timestamp: new Date().toISOString(),
    ...data,
  });
  return { dataHandles: [handle] };
}

/** Behavior definition for @twonines/tech-docs. */
export const model = {
  type: "@twonines/tech-docs",
  version: "2026.12.01.2",
  globalArguments: GlobalArgsSchema,
  resources: {
    session: {
      description:
        "OAuth session for the knowledge base MCP endpoint (tokens are vault-backed)",
      schema: SessionSchema,
      lifetime: "infinite" as const,
      garbageCollection: 2,
      display: false,
    },
    result: {
      description: "Latest result of each method (instance name = method name)",
      schema: ResultSchema,
      lifetime: "30d" as const,
      garbageCollection: 10,
    },
  },
  methods: {
    login: {
      description:
        "Browser OAuth (PKCE) login to the knowledge base. Discovers the authorization server from the MCP endpoint's metadata, registers a client, waits for the loopback redirect, and stores the session.",
      arguments: LoginArgs,
      execute: async (args: z.infer<typeof LoginArgs>, ctx: Ctx) => {
        const B = base(ctx.globalArgs.url);
        const ep = await discoverOAuth(B, ctx.globalArgs.timeoutMs);
        ctx.logger.info(
          `Authorization server ${ep.issuer} (resource ${ep.resource})`,
        );
        const redirectUri = `http://127.0.0.1:${args.port}/callback`;
        const reg = await httpJson(ep.registrationEndpoint, {
          method: "POST",
          headers: { "content-type": "application/json" },
          body: JSON.stringify({
            client_name: "swamp @twonines/tech-docs",
            redirect_uris: [redirectUri],
            grant_types: ["authorization_code", "refresh_token"],
            response_types: ["code"],
            token_endpoint_auth_method: "none",
          }),
        }, ctx.globalArgs.timeoutMs);
        if (typeof reg.client_id !== "string" || !reg.client_id) {
          throw new Error("Client registration returned no client_id");
        }
        const clientId = reg.client_id;
        const verifier = b64url(crypto.getRandomValues(new Uint8Array(32)));
        const challenge = b64url(
          new Uint8Array(
            await crypto.subtle.digest(
              "SHA-256",
              new TextEncoder().encode(verifier),
            ),
          ),
        );
        const state = b64url(crypto.getRandomValues(new Uint8Array(16)));
        const auth = new URL(ep.authorizationEndpoint);
        auth.search = new URLSearchParams({
          ...Object.fromEntries(auth.searchParams),
          response_type: "code",
          client_id: clientId,
          redirect_uri: redirectUri,
          code_challenge: challenge,
          code_challenge_method: "S256",
          state,
          resource: ep.resource,
        }).toString();

        type Callback = { code?: string; error?: string };
        let done!: (v: Callback) => void;
        const got = new Promise<Callback>((r) => (done = r));
        const server = Deno.serve(
          { port: args.port, hostname: "127.0.0.1", onListen() {} },
          (req) => {
            const u = new URL(req.url);
            if (u.pathname !== "/callback") {
              return new Response("Not found", { status: 404 });
            }
            if (u.searchParams.get("state") !== state) {
              return new Response("State mismatch", { status: 400 });
            }
            done({
              code: u.searchParams.get("code") ?? undefined,
              error: u.searchParams.get("error") ?? undefined,
            });
            return new Response(
              "Tech docs login complete. You can close this tab.",
            );
          },
        );
        ctx.logger.info(
          `Open this URL to log in to the knowledge base:\n${auth}`,
        );
        if (args.openBrowser) {
          const opener = Deno.build.os === "darwin"
            ? "open"
            : Deno.build.os === "windows"
            ? "explorer"
            : "xdg-open";
          try {
            // swamp-quality-ignore deno-command: opens the OAuth authorization URL in the user's browser; the only argument is an https URL from the server's OAuth metadata (validated in discoverOAuth) plus PKCE parameters
            new Deno.Command(opener, {
              args: [auth.toString()],
              stdout: "null",
              stderr: "null",
            }).spawn();
          } catch {
            ctx.logger.info(
              "Could not open a browser; open the URL above manually.",
            );
          }
        }
        let timer: ReturnType<typeof setTimeout> | undefined;
        const timeout = new Promise<Callback>((r) => {
          timer = setTimeout(
            () => r({ error: "timed out waiting for login" }),
            args.timeoutSeconds * 1000,
          );
        });
        const result = await Promise.race([got, timeout]);
        clearTimeout(timer);
        await server.shutdown();
        if (!result.code) {
          throw new Error(
            `Tech docs login failed: ${result.error ?? "no code"}`,
          );
        }

        const tok = await httpJson(ep.tokenEndpoint, {
          method: "POST",
          headers: { "content-type": "application/x-www-form-urlencoded" },
          body: new URLSearchParams({
            grant_type: "authorization_code",
            code: result.code,
            redirect_uri: redirectUri,
            client_id: clientId,
            code_verifier: verifier,
            resource: ep.resource,
          }),
        }, ctx.globalArgs.timeoutMs);
        const session = sessionFromToken(tok, {
          url: B,
          resource: ep.resource,
          tokenEndpoint: ep.tokenEndpoint,
          clientId,
          redirectUri,
          refreshToken: undefined,
        });
        const handle = await ctx.writeResource("session", "session", session);
        ctx.logger.info(
          `Logged in to ${B}; token valid until ${session.expiresAt} (auto-refreshes).`,
        );
        return { dataHandles: [handle] };
      },
    },

    listKnowledgeBases: {
      description: "List the knowledge bases and data sources you can query.",
      arguments: ListArgs,
      execute: async (_args: z.infer<typeof ListArgs>, ctx: Ctx) => {
        ctx.logger.info("Listing knowledge bases");
        const text = await callTool(ctx, "ListKnowledgeBases", {});
        const j = tryJson(text) as
          | Record<string, {
            name?: string;
            description?: string;
            type?: string;
            data_sources?: { id: string; name: string }[];
          }>
          | undefined;
        if (!j) {
          ctx.logger.info(trim(text, 2000));
          return await saveResult(ctx, "listKnowledgeBases", {
            summary: "unparsed response",
            text,
          });
        }
        const kbs = Object.entries(j).map(([id, v]) => ({
          id,
          name: v.name,
          description: v.description,
          type: v.type,
          dataSources: v.data_sources ?? [],
        }));
        ctx.logger.info(
          kbs.map((k) =>
            `${k.id}  ${k.name}  ${k.type ?? "?"}  [${
              k.dataSources.map((d) => `${d.id}:${d.name}`).join(", ")
            }]`
          ).join("\n"),
        );
        return await saveResult(ctx, "listKnowledgeBases", {
          summary: `${kbs.length} knowledge bases`,
          knowledgeBases: kbs,
        });
      },
    },

    query: {
      description:
        "Search one knowledge base and return the top passages (text trimmed).",
      arguments: QueryArgs,
      execute: async (args: z.infer<typeof QueryArgs>, ctx: Ctx) => {
        const kbId = args.knowledgeBaseId ?? ctx.globalArgs.knowledgeBaseId;
        if (!kbId) {
          throw new Error(
            "Pass knowledgeBaseId (see listKnowledgeBases) or set it on the behavior.",
          );
        }
        const dataSourceIds = args.dataSourceIds ??
          ctx.globalArgs.dataSourceIds;
        ctx.logger.info("Querying knowledge base {kb}", { kb: kbId });
        const n = Math.min(args.numberOfResults, 20);
        const call: Record<string, unknown> = {
          query: args.query,
          knowledge_base_id: kbId,
          number_of_results: n,
          reranking: args.reranking,
        };
        if (dataSourceIds?.length) {
          call.data_source_ids = dataSourceIds;
        }
        const text = await callTool(ctx, "QueryKnowledgeBases", call);
        const j = tryJson(text);
        const items = Array.isArray(j) ? j : text.split(/\n{2,}/);
        const urls = urlsByUri(items);
        const lines = items.map((it, i) =>
          `${i + 1}. ${passageLine(it, urls)}`
        );
        ctx.logger.info(lines.join("\n"));
        return await saveResult(ctx, "query", {
          summary: `${items.length} passages for '${trim(args.query, 80)}'`,
          query: args.query,
          knowledgeBaseId: kbId,
          passages: items,
          capped: args.numberOfResults > n,
        });
      },
    },

    tools: {
      description: "List the MCP tools and input schemas the endpoint offers.",
      arguments: NoArgs,
      execute: async (_args: z.infer<typeof NoArgs>, ctx: Ctx) => {
        ctx.logger.info("Listing MCP tools");
        const r = await callRpc(ctx, "tools/list", {});
        const tools = (r.tools ?? []) as { name: string }[];
        ctx.logger.info(JSON.stringify(r, null, 2));
        return await saveResult(ctx, "tools", {
          summary: `${tools.length} tools: ${
            tools.map((t) => t.name).join(", ")
          }`,
          tools,
        });
      },
    },
  },
};
