/**
 * Outlook Shared Mailbox Model — find and file mail in a shared mailbox via
 * the Microsoft Graph API.
 *
 * Authenticates as a public client through the device code flow, with the
 * OAuth2 and Graph plumbing in `auth.ts` and `graph.ts` (adapted from @webframp/microsoft/teams;
 * attribution in those file headers). The registry's Outlook extensions are
 * read-only, personal-mailbox only, or app-only with tenant-wide mail access;
 * none can walk a shared mailbox's folder tree or move a message. This one
 * does both, as the signed-in user, by folder path rather than by opaque id.
 *
 * @module
 */
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import {
  DEFAULT_MAILBOX_SCOPES,
  initiateDeviceCode,
  pollDeviceCode,
  refreshAccessToken,
} from "./auth.ts";
import { GraphApiError, graphRequest, graphRequestPaginated } from "./graph.ts";

const EXTENSION_NAME = "@twonines/outlook-shared-mailbox";

/** What swamp writes in place of a vaulted secret inside stored data. */
const REDACTED = "***";

/**
 * Where the rotated refresh token is kept. `main` is the bootstrap record the
 * definition's vault key points at; rotation writes beside it.
 */
const TOKEN_INSTANCE = "refresh_token";

/**
 * Folders that hold the mailbox's own copies rather than mail to be filed.
 * Query and conversation hits in these are left alone unless the caller names
 * one as the source folder; explicit message ids are always honoured.
 */
const OWN_COPY_FOLDERS = /^(sent items|drafts|deleted items|outbox)$/i;

const MESSAGE_SELECT = [
  "id",
  "subject",
  "from",
  "receivedDateTime",
  "isRead",
  "parentFolderId",
  "conversationId",
  "bodyPreview",
  "webLink",
].join(",");

// =============================================================================
// Schemas
// =============================================================================

const GlobalArgsSchema = z.object({
  tenantId: z.string().min(1).describe(
    "Entra tenant GUID (e.g. aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee)",
  ),
  clientId: z.string().min(1).describe(
    "Azure public client app registration ID",
  ),
  refreshToken: z.string().min(1).meta({ sensitive: true }).describe(
    "OAuth2 refresh token obtained via bootstrap. Re-run bootstrap if expired.",
  ),
  mailbox: z.string().email().describe(
    "The shared mailbox's PRIMARY SMTP address. Graph rejects a mailbox's " +
      "sign-in name (UPN) with ErrorInvalidUser when the two differ.",
  ),
  scopes: z.string().default(DEFAULT_MAILBOX_SCOPES).describe(
    "Space-separated delegated scopes. Changing this requires re-running " +
      "bootstrap — a refresh token is bound to the scopes it was issued with.",
  ),
});

type GlobalArgs = z.infer<typeof GlobalArgsSchema>;

const MetaFields = {
  fetchedAt: z.string().describe("ISO 8601 timestamp when the call ran"),
  durationMs: z.number().optional().describe(
    "Method execution duration in milliseconds",
  ),
  collectedBy: z.string().optional().describe(
    "Extension that collected this data",
  ),
};

const BootstrapResultSchema = z.object({
  status: z.string().describe("Authentication result status"),
  message: z.string().describe("Human-readable guidance for the caller"),
  scopes: z.string().optional().describe(
    "Space-separated delegated scopes the sign-in actually granted",
  ),
  account: z.string().nullable().optional().describe(
    "Signed-in user principal name, when Graph returned it",
  ),
  refreshToken: z.string().meta({ sensitive: true }).describe(
    "OAuth2 refresh token to store in the vault",
  ),
  ...MetaFields,
  fetchedAt: z.string().optional().describe(
    "ISO 8601 timestamp when the call ran",
  ),
});

const FolderSchema = z.object({
  id: z.string().describe("Graph mail folder id"),
  name: z.string().describe("Folder display name"),
  path: z.string().describe(
    "Full path from the mailbox root, e.g. 'Inbox/Tickets/Facilities'",
  ),
  totalCount: z.number(),
  unreadCount: z.number(),
  childCount: z.number(),
});

const FoldersSchema = z.object({
  mailbox: z.string(),
  folderCount: z.number(),
  truncated: z.boolean().describe(
    "True when maxDepth stopped the walk with child folders still unread",
  ),
  folders: z.array(FolderSchema).describe("Sorted by path"),
  ...MetaFields,
});

const MessageSchema = z.object({
  id: z.string(),
  subject: z.string(),
  from: z.string().nullable().describe("Sender display name"),
  fromAddress: z.string().nullable(),
  receivedAt: z.string(),
  isRead: z.boolean(),
  folderId: z.string(),
  folderPath: z.string().nullable().describe(
    "Resolved from the folder tree; null when the folder is outside it",
  ),
  conversationId: z.string().nullable(),
  preview: z.string().describe("bodyPreview, whitespace-collapsed"),
  webLink: z.string().nullable().describe("Opens the message in OWA"),
});

const MessagesSchema = z.object({
  mailbox: z.string(),
  query: z.string().nullable(),
  folder: z.string().nullable().describe("Folder path searched, or null"),
  messageCount: z.number(),
  truncated: z.boolean().describe("True when more messages matched than limit"),
  messages: z.array(MessageSchema).describe("Newest first"),
  ...MetaFields,
});

const MoveResultSchema = z.object({
  id: z.string().describe("Message id before the move"),
  newId: z.string().nullable().describe("Graph assigns a new id on move"),
  subject: z.string(),
  receivedAt: z.string().nullable(),
  fromPath: z.string().nullable(),
  status: z.enum(["moved", "would-move", "skipped", "failed"]),
  error: z.string().nullable(),
});

const MoveSchema = z.object({
  mailbox: z.string(),
  dryRun: z.boolean(),
  destination: z.object({ id: z.string(), path: z.string() }),
  selected: z.number().describe("Messages selected for the move"),
  moved: z.number(),
  skipped: z.number().describe("Already in the destination folder"),
  failed: z.number(),
  results: z.array(MoveResultSchema),
  ...MetaFields,
});

const ListFoldersArgsSchema = z.object({
  maxDepth: z.number().int().min(1).max(10).default(6).describe(
    "How many folder levels below the root to walk",
  ),
});

const FindArgsSchema = z.object({
  query: z.string().default("").describe(
    "Graph $search text (subject, body, sender). Blank lists newest first.",
  ),
  folder: z.string().default("").describe(
    "Folder path or a folder name unique in the mailbox; blank searches all",
  ),
  limit: z.number().int().min(1).max(250).default(25),
});

const MoveArgsSchema = z.object({
  destination: z.string().min(1).describe(
    "Destination folder path ('Inbox/Tickets/Facilities') or a name unique in the " +
      "mailbox. '>' and '\\' are accepted as separators.",
  ),
  messageIds: z.array(z.string().min(1)).default([]).describe(
    "Exact message ids to move, e.g. from find_messages",
  ),
  query: z.string().default("").describe(
    "Alternatively, move every message matching this $search text",
  ),
  folder: z.string().default("").describe(
    "With query: only take matches from this folder path (e.g. 'Inbox')",
  ),
  wholeConversation: z.boolean().default(false).describe(
    "Also move the other messages in the selected messages' conversations. " +
      "Like query hits, copies in Sent Items, Drafts, Deleted Items and Outbox " +
      "are left alone.",
  ),
  maxMessages: z.number().int().min(1).max(200).default(20).describe(
    "Refuse to run if the selection is larger than this — a safety stop for " +
      "broad queries",
  ),
  dryRun: z.boolean().default(true).describe(
    "Preview only. Set false to actually move.",
  ),
});

// =============================================================================
// Graph response shapes
// =============================================================================

interface GraphMailFolder {
  id: string;
  displayName?: string | null;
  totalItemCount?: number | null;
  unreadItemCount?: number | null;
  childFolderCount?: number | null;
}

interface GraphMessage {
  id: string;
  subject?: string | null;
  from?: { emailAddress?: { name?: string; address?: string } } | null;
  receivedDateTime?: string | null;
  isRead?: boolean | null;
  parentFolderId?: string | null;
  conversationId?: string | null;
  bodyPreview?: string | null;
  webLink?: string | null;
}

type Folder = z.infer<typeof FolderSchema>;

interface Context {
  globalArgs: GlobalArgs;
  writeResource: (
    specName: string,
    name: string,
    data: Record<string, unknown>,
  ) => Promise<{ name: string }>;
  /** Newest version of one data instance, or null; used for token rotation. */
  readResource?: (
    name: string,
    version?: number,
  ) => Promise<Record<string, unknown> | null>;
  logger: {
    info: (msg: string, props?: Record<string, unknown>) => void;
    warn: (msg: string, props?: Record<string, unknown>) => void;
    error: (msg: string, props?: Record<string, unknown>) => void;
  };
}

/** The swamp check context the pre-flight checks use. */
interface CheckContext {
  globalArgs: GlobalArgs;
  logger: {
    info: (msg: string, props?: Record<string, unknown>) => void;
  };
}

/** The parts of a method or check context token rotation can use. */
interface TokenStore {
  readResource?: Context["readResource"];
  writeResource?: Context["writeResource"];
  logger?: { warn?: (msg: string, props?: Record<string, unknown>) => void };
}

// =============================================================================
// Helpers
// =============================================================================

/**
 * Exchange the newest refresh token for an access token, and persist the
 * rotated one Entra returns.
 *
 * An Entra refresh token expires 90 days after it was *issued*; each refresh
 * returns a new one with a fresh 90 days. swamp vaults a sensitive field under
 * a key that includes the writing method's name, so the rotated token cannot
 * be written back to the key the definition points at — it is kept in its own
 * `bootstrap/refresh_token` record and read back from there, with the
 * definition's `refreshToken` as the seed and the fallback. Same scheme as
 * @twonines/sharepoint-list.
 */
async function getAccessToken(
  globalArgs: GlobalArgs,
  store?: TokenStore,
): Promise<string> {
  let stored: string | null = null;
  if (typeof store?.readResource === "function") {
    try {
      const rec = await store.readResource(TOKEN_INSTANCE);
      const t = rec?.["refreshToken"];
      if (typeof t === "string" && t.length > 0 && !t.includes(REDACTED)) {
        stored = t;
      }
    } catch {
      stored = null;
    }
  }

  const creds = {
    tenantId: globalArgs.tenantId,
    clientId: globalArgs.clientId,
    scopes: globalArgs.scopes,
  };
  let used = stored ?? globalArgs.refreshToken;
  let tokens;
  try {
    tokens = await refreshAccessToken({ ...creds, refreshToken: used });
  } catch (e) {
    // A stored token can be stale when someone re-vaulted by hand; the
    // definition's token gets one try before giving up.
    if (!stored || stored === globalArgs.refreshToken) throw e;
    used = globalArgs.refreshToken;
    tokens = await refreshAccessToken({ ...creds, refreshToken: used });
  }

  if (
    typeof store?.writeResource === "function" && tokens.refresh_token &&
    tokens.refresh_token !== used
  ) {
    try {
      await store.writeResource("bootstrap", TOKEN_INSTANCE, {
        status: "refreshed",
        message:
          "Refresh token rotated on use. It expires 90 days after this " +
          "rotation, so a model that runs at least that often never needs " +
          "re-bootstrapping.",
        scopes: tokens.scope ?? globalArgs.scopes,
        refreshToken: tokens.refresh_token,
        collectedBy: EXTENSION_NAME,
        fetchedAt: new Date().toISOString(),
      });
    } catch (e) {
      // The previous token stays valid until its own expiry, so a failed
      // write costs time to expiry, not this run.
      store.logger?.warn?.(
        "Could not persist the rotated refresh token: {error}",
        { error: e instanceof Error ? e.message : String(e) },
      );
    }
  }
  return tokens.access_token;
}

/**
 * Rethrow a Graph failure with the operation prepended and, for the two
 * errors a shared-mailbox caller actually hits, what to do about it.
 */
async function withGraphContext<T>(
  op: string,
  fn: () => Promise<T>,
): Promise<T> {
  try {
    return await fn();
  } catch (e) {
    let hint = "";
    if (e instanceof GraphApiError) {
      if (e.graphCode === "ErrorInvalidUser") {
        hint =
          " — use the mailbox's primary SMTP address, not its sign-in name";
      } else if (e.graphCode === "ErrorAccessDenied" || e.statusCode === 403) {
        hint = " — the signed-in user needs Full Access to this mailbox";
      }
    }
    throw new Error(
      `${op}: ${e instanceof Error ? e.message : String(e)}${hint}`,
      { cause: e },
    );
  }
}

/** Graph path prefix for the configured mailbox. */
function mailboxRoot(mailbox: string): string {
  return `/users/${encodeURIComponent(mailbox)}`;
}

/**
 * Walk the folder tree breadth-first and return every folder with its full
 * path. `truncated` is set when maxDepth left child folders unread.
 */
async function walkFolders(
  token: string,
  mailbox: string,
  maxDepth: number,
): Promise<{ folders: Folder[]; truncated: boolean }> {
  const root = mailboxRoot(mailbox);
  const out: Folder[] = [];
  let frontier: { id: string | null; path: string }[] = [
    { id: null, path: "" },
  ];
  let depth = 0;
  for (; depth < maxDepth && frontier.length > 0; depth++) {
    const next: typeof frontier = [];
    for (const node of frontier) {
      const path = node.id === null
        ? `${root}/mailFolders`
        : `${root}/mailFolders/${encodeURIComponent(node.id)}/childFolders`;
      const { items } = await withGraphContext(
        `list folders under '${node.path || "/"}'`,
        () =>
          graphRequestPaginated<GraphMailFolder>(token, path, {
            $top: "100",
          }),
      );
      for (const f of items) {
        const name = String(f.displayName ?? "");
        const full = node.path ? `${node.path}/${name}` : name;
        const childCount = Number(f.childFolderCount ?? 0);
        out.push({
          id: f.id,
          name,
          path: full,
          totalCount: Number(f.totalItemCount ?? 0),
          unreadCount: Number(f.unreadItemCount ?? 0),
          childCount,
        });
        if (childCount > 0) next.push({ id: f.id, path: full });
      }
    }
    frontier = next;
  }
  out.sort((a, b) => a.path.localeCompare(b.path));
  return { folders: out, truncated: frontier.length > 0 };
}

function norm(value: string): string {
  return value
    .replace(/\s*[>\\]\s*/g, "/")
    .replace(/\s*\/\s*/g, "/")
    .replace(/^\/+|\/+$/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

/**
 * Resolve a folder by exact path first, then by a name that is unique in the
 * tree. An ambiguous or unknown name fails with the candidates, so a renamed
 * folder is an error rather than a move to the wrong place.
 */
export function resolveFolder(folders: Folder[], wanted: string): Folder {
  const key = norm(wanted);
  const byPath = folders.find((f) => norm(f.path) === key);
  if (byPath) return byPath;
  const byName = folders.filter((f) => norm(f.name) === key);
  if (byName.length === 1) return byName[0];
  if (byName.length > 1) {
    throw new Error(
      `Folder name "${wanted}" is ambiguous: ${
        byName.map((f) => f.path).join(", ")
      }. Give the full path.`,
    );
  }
  const leaf = key.split("/").pop() ?? key;
  const near = folders.filter((f) => norm(f.path).includes(leaf))
    .map((f) => f.path).slice(0, 10);
  throw new Error(
    `No folder "${wanted}" in this mailbox.` +
      (near.length ? ` Close matches: ${near.join(", ")}` : ""),
  );
}

function toMessage(m: GraphMessage, pathById: Map<string, string>) {
  const folderId = String(m.parentFolderId ?? "");
  return {
    id: m.id,
    subject: String(m.subject ?? ""),
    from: m.from?.emailAddress?.name ?? null,
    fromAddress: m.from?.emailAddress?.address ?? null,
    receivedAt: String(m.receivedDateTime ?? ""),
    isRead: Boolean(m.isRead),
    folderId,
    folderPath: pathById.get(folderId) ?? null,
    conversationId: m.conversationId ?? null,
    preview: String(m.bodyPreview ?? "").replace(/\s+/g, " ").trim().slice(
      0,
      300,
    ),
    webLink: m.webLink ?? null,
  };
}

/**
 * Search the mailbox or one folder. `$search` cannot be combined with
 * `$orderby`, so results are sorted newest first here instead.
 */
async function searchMessages(
  token: string,
  mailbox: string,
  query: string,
  folder: Folder | null,
  limit: number,
): Promise<{ messages: GraphMessage[]; truncated: boolean }> {
  const root = mailboxRoot(mailbox);
  const path = folder
    ? `${root}/mailFolders/${encodeURIComponent(folder.id)}/messages`
    : `${root}/messages`;
  const top = Math.min(limit, 50);
  const params: Record<string, string> = {
    $select: MESSAGE_SELECT,
    $top: String(top),
  };
  if (query.trim()) params.$search = `"${query.replace(/"/g, "")}"`;
  else params.$orderby = "receivedDateTime desc";
  const maxPages = Math.ceil((limit + 1) / top);
  const { items, truncated } = await withGraphContext(
    `search messages${folder ? ` in '${folder.path}'` : ""}`,
    () =>
      graphRequestPaginated<GraphMessage>(
        token,
        path,
        params,
        { ConsistencyLevel: "eventual" },
        fetch,
        maxPages,
      ),
  );
  items.sort((a, b) =>
    String(b.receivedDateTime ?? "").localeCompare(
      String(a.receivedDateTime ?? ""),
    )
  );
  return {
    messages: items.slice(0, limit),
    truncated: truncated || items.length > limit,
  };
}

// =============================================================================
// Model Definition
// =============================================================================

/** Shared-mailbox folder listing, search and filing via Graph API. */
export const model = {
  type: "@twonines/outlook-shared-mailbox",
  version: "2026.12.10.1",
  globalArguments: GlobalArgsSchema,

  resources: {
    bootstrap: {
      description: "Device code flow authentication result",
      schema: BootstrapResultSchema,
      lifetime: "infinite" as const,
      garbageCollection: 3,
    },
    folders: {
      description: "The shared mailbox's folder tree with full paths",
      schema: FoldersSchema,
      lifetime: "1h" as const,
      garbageCollection: 5,
    },
    messages: {
      description: "Messages found in the shared mailbox",
      schema: MessagesSchema,
      lifetime: "1h" as const,
      garbageCollection: 10,
    },
    moves: {
      description: "Result of a move, or of its dry-run preview",
      schema: MoveSchema,
      lifetime: "infinite" as const,
      garbageCollection: 50,
    },
  },

  methods: {
    bootstrap: {
      description:
        "Authenticate via device code flow. Displays a user code and " +
        "verification URL, then polls until authentication completes. " +
        "Outputs the refresh token to store in the vault.",
      arguments: z.object({}),
      execute: async (_args: Record<string, never>, context: Context) => {
        const startMs = Date.now();
        const { tenantId, clientId, scopes } = context.globalArgs;

        const deviceCode = await initiateDeviceCode(
          tenantId,
          clientId,
          scopes,
        );
        context.logger.info(
          "Device code flow initiated. Go to {uri} and enter code: {code}",
          { uri: deviceCode.verification_uri, code: deviceCode.user_code },
        );

        const tokens = await pollDeviceCode(
          tenantId,
          clientId,
          deviceCode.device_code,
          deviceCode.interval,
          deviceCode.expires_in * 1000,
        );

        if (!tokens.refresh_token) {
          throw new Error(
            "Authentication succeeded but Entra issued no refresh token. The " +
              "`offline_access` scope is what grants one — add it to `scopes` " +
              `(currently "${scopes}") and re-run bootstrap.`,
          );
        }

        let account: string | null = null;
        try {
          const me = await graphRequest<{ userPrincipalName?: string }>(
            tokens.access_token,
            "GET",
            "/me?$select=userPrincipalName",
          );
          account = me.userPrincipalName ?? null;
        } catch {
          account = null;
        }
        context.logger.info("Authenticated as {account}", {
          account: account ?? "(unknown)",
        });

        // A fresh sign-in restarts the rotation chain, so the next run does not
        // reach for a rotated token from a chain this bootstrap replaced.
        await context.writeResource("bootstrap", TOKEN_INSTANCE, {
          status: "authenticated",
          message: "Rotation chain restarted by bootstrap.",
          scopes: tokens.scope ?? scopes,
          account,
          refreshToken: tokens.refresh_token,
          collectedBy: EXTENSION_NAME,
          fetchedAt: new Date().toISOString(),
        });

        const handle = await context.writeResource("bootstrap", "main", {
          status: "authenticated",
          message:
            "Store the refreshToken in your vault. Each later run rotates " +
            "it, so it only expires if the model goes 90 days without running.",
          scopes: tokens.scope ?? scopes,
          account,
          refreshToken: tokens.refresh_token,
          durationMs: Date.now() - startMs,
          collectedBy: EXTENSION_NAME,
          fetchedAt: new Date().toISOString(),
        });

        return { dataHandles: [handle] };
      },
    },

    list_folders: {
      description:
        "List the shared mailbox's folder tree with full paths, ids and item " +
        "counts. Start here — the paths are what find_messages and " +
        "move_messages accept.",
      arguments: ListFoldersArgsSchema,
      execute: async (
        args: z.infer<typeof ListFoldersArgsSchema>,
        context: Context,
      ) => {
        const startMs = Date.now();
        const { mailbox } = context.globalArgs;
        const token = await getAccessToken(context.globalArgs, context);
        context.logger.info("Listing folders in {mailbox}", { mailbox });
        const { folders, truncated } = await walkFolders(
          token,
          mailbox,
          args.maxDepth,
        );
        context.logger.info("Found {n} folders{more}", {
          n: folders.length,
          more: truncated ? " (truncated by maxDepth)" : "",
        });
        const handle = await context.writeResource("folders", "folders", {
          mailbox,
          folderCount: folders.length,
          truncated,
          folders,
          durationMs: Date.now() - startMs,
          collectedBy: EXTENSION_NAME,
          fetchedAt: new Date().toISOString(),
        });
        return { dataHandles: [handle] };
      },
    },

    find_messages: {
      description:
        "Search the shared mailbox, or one folder in it, and return messages " +
        "with their ids and resolved folder paths, ready for move_messages.",
      arguments: FindArgsSchema,
      execute: async (
        args: z.infer<typeof FindArgsSchema>,
        context: Context,
      ) => {
        const startMs = Date.now();
        const { mailbox } = context.globalArgs;
        const token = await getAccessToken(context.globalArgs, context);
        const { folders } = await walkFolders(token, mailbox, 6);
        const pathById = new Map(folders.map((f) => [f.id, f.path]));
        const folder = args.folder.trim()
          ? resolveFolder(folders, args.folder)
          : null;
        context.logger.info("Searching {mailbox} in {folder} for {query}", {
          mailbox,
          folder: folder?.path ?? "all folders",
          query: args.query.trim() || "(newest)",
        });
        const { messages, truncated } = await searchMessages(
          token,
          mailbox,
          args.query,
          folder,
          args.limit,
        );
        context.logger.info("Found {n} message(s){more}", {
          n: messages.length,
          more: truncated ? ", more matched than limit" : "",
        });
        const handle = await context.writeResource("messages", "messages", {
          mailbox,
          query: args.query.trim() || null,
          folder: folder?.path ?? null,
          messageCount: messages.length,
          truncated,
          messages: messages.map((m) => toMessage(m, pathById)),
          durationMs: Date.now() - startMs,
          collectedBy: EXTENSION_NAME,
          fetchedAt: new Date().toISOString(),
        });
        return { dataHandles: [handle] };
      },
    },

    move_messages: {
      description:
        "Fan-out: move messages in the shared mailbox to a folder given by " +
        "path, in ONE execution. Select by exact ids and/or a search query " +
        "(optionally limited to a source folder, optionally widened to whole " +
        "conversations). Dry-run by default; pass dryRun=false to move. " +
        "Refuses selections larger than maxMessages, and never takes the " +
        "mailbox's own Sent Items, Drafts, Deleted Items or Outbox copies " +
        "unless that folder is named.",
      arguments: MoveArgsSchema,
      execute: async (
        args: z.infer<typeof MoveArgsSchema>,
        context: Context,
      ) => {
        const startMs = Date.now();
        const { mailbox } = context.globalArgs;
        if (args.messageIds.length === 0 && !args.query.trim()) {
          throw new Error("Give messageIds, a query, or both.");
        }
        const token = await getAccessToken(context.globalArgs, context);
        const root = mailboxRoot(mailbox);
        const { folders } = await walkFolders(token, mailbox, 6);
        const pathById = new Map(folders.map((f) => [f.id, f.path]));
        const dest = resolveFolder(folders, args.destination);
        const ownCopies = new Set(
          folders.filter((f) => OWN_COPY_FOLDERS.test(f.path)).map((f) => f.id),
        );

        const selected = new Map<string, GraphMessage>();
        for (const id of args.messageIds) {
          const m = await withGraphContext(
            `read message ${id.slice(0, 16)}…`,
            () =>
              graphRequest<GraphMessage>(
                token,
                "GET",
                `${root}/messages/${
                  encodeURIComponent(id)
                }?$select=${MESSAGE_SELECT}`,
              ),
          );
          selected.set(m.id, m);
        }

        if (args.query.trim()) {
          const from = args.folder.trim()
            ? resolveFolder(folders, args.folder)
            : null;
          const { messages } = await searchMessages(
            token,
            mailbox,
            args.query,
            from,
            args.maxMessages + 1,
          );
          for (const m of messages) {
            if (from || !ownCopies.has(String(m.parentFolderId))) {
              selected.set(m.id, m);
            }
          }
        }

        if (args.wholeConversation) {
          const conversations = new Set(
            [...selected.values()].map((m) => m.conversationId).filter(
              (c): c is string => typeof c === "string" && c.length > 0,
            ),
          );
          for (const cid of conversations) {
            const { items, truncated } = await withGraphContext(
              "read conversation",
              () =>
                graphRequestPaginated<GraphMessage>(
                  token,
                  `${root}/messages`,
                  {
                    $select: MESSAGE_SELECT,
                    $filter: `conversationId eq '${cid.replace(/'/g, "''")}'`,
                    $top: "50",
                  },
                  undefined,
                  fetch,
                  4,
                ),
            );
            // A thread too long to read whole would be moved in part, which
            // is worse than not at all: refuse before anything moves.
            if (truncated) {
              throw new Error(
                "A selected conversation has more than 200 messages; " +
                  "wholeConversation would move only part of it. Select by " +
                  "query or messageIds instead.",
              );
            }
            for (const m of items) {
              if (!ownCopies.has(String(m.parentFolderId))) {
                selected.set(m.id, m);
              }
            }
          }
        }

        if (selected.size === 0) {
          throw new Error("Nothing matched the selection.");
        }
        if (selected.size > args.maxMessages) {
          throw new Error(
            `Selection has ${selected.size} messages, over maxMessages=` +
              `${args.maxMessages}. Narrow the query or raise the cap.`,
          );
        }

        context.logger.info(
          "{mode} {n} message(s) to {dest} in {mailbox}",
          {
            mode: args.dryRun ? "Previewing a move of" : "Moving",
            n: selected.size,
            dest: dest.path,
            mailbox,
          },
        );
        const results: z.infer<typeof MoveResultSchema>[] = [];
        for (const m of selected.values()) {
          const base = {
            id: m.id,
            subject: String(m.subject ?? ""),
            receivedAt: m.receivedDateTime ?? null,
            fromPath: pathById.get(String(m.parentFolderId ?? "")) ?? null,
          };
          if (m.parentFolderId === dest.id) {
            results.push({
              ...base,
              newId: null,
              status: "skipped",
              error: null,
            });
            continue;
          }
          if (args.dryRun) {
            results.push({
              ...base,
              newId: null,
              status: "would-move",
              error: null,
            });
            continue;
          }
          try {
            const moved = await withGraphContext(
              `move '${base.subject.slice(0, 60)}'`,
              () =>
                graphRequest<{ id?: string }>(
                  token,
                  "POST",
                  `${root}/messages/${encodeURIComponent(m.id)}/move`,
                  { destinationId: dest.id },
                ),
            );
            results.push({
              ...base,
              newId: moved.id ?? null,
              status: "moved",
              error: null,
            });
          } catch (e) {
            results.push({
              ...base,
              newId: null,
              status: "failed",
              error: e instanceof Error ? e.message : String(e),
            });
          }
        }

        const count = (s: string) =>
          results.filter((r) => r.status === s).length;
        if (count("failed") > 0) {
          context.logger.warn("{n} message(s) failed to move", {
            n: count("failed"),
          });
        }
        context.logger.info(
          "Moved {moved}, would move {preview}, skipped {skipped}, failed {failed}",
          {
            moved: count("moved"),
            preview: count("would-move"),
            skipped: count("skipped"),
            failed: count("failed"),
          },
        );
        const handle = await context.writeResource("moves", "move", {
          mailbox,
          dryRun: args.dryRun,
          destination: { id: dest.id, path: dest.path },
          selected: results.length,
          moved: count("moved"),
          skipped: count("skipped"),
          failed: count("failed"),
          results,
          durationMs: Date.now() - startMs,
          collectedBy: EXTENSION_NAME,
          fetchedAt: new Date().toISOString(),
        });
        return { dataHandles: [handle] };
      },
    },
  },
  checks: {
    "write-scope-granted": {
      description:
        "The configured scopes include a mail write scope, so a move can succeed",
      labels: ["policy"],
      appliesTo: ["move_messages"],
      execute: (
        context: CheckContext,
      ): { pass: boolean; errors?: string[] } => {
        // A refresh token is bound to the scopes it was issued with, so a
        // read-only deployment reaching move_messages would only learn so from
        // a 403 on the first move, after the selection was already made.
        if (!/mail\.readwrite/i.test(context.globalArgs.scopes)) {
          return {
            pass: false,
            errors: [
              `The configured scopes ("${context.globalArgs.scopes}") carry ` +
              "no mail write permission, so Graph would refuse the move. Add " +
              "Mail.ReadWrite.Shared to `scopes` and re-run `bootstrap`.",
            ],
          };
        }
        return { pass: true };
      },
    },

    "mailbox-reachable": {
      description:
        "The refresh token still exchanges for an access token and the mailbox opens",
      labels: ["live"],
      appliesTo: ["move_messages"],
      execute: async (
        context: CheckContext,
      ): Promise<{ pass: boolean; errors?: string[] }> => {
        let token: string;
        const store = context as unknown as TokenStore;
        try {
          token = await getAccessToken(context.globalArgs, store);
        } catch (e) {
          // swamp does not hand checks readResource, so a check can only try
          // the definition's token, which rotation supersedes. That
          // invalid_grant says nothing about the token the method will use,
          // so skip rather than block; the method fails with the bootstrap
          // guidance itself if its token is dead too.
          const code = (e as { code?: unknown })?.code;
          if (
            code === "invalid_grant" &&
            typeof store.readResource !== "function"
          ) {
            context.logger.info(
              "Pre-flight: skipped — the definition's refresh token has been " +
                "superseded by rotation; the method will verify credentials",
            );
            return { pass: true };
          }
          return {
            pass: false,
            errors: [
              "Could not exchange the stored refresh token for an access " +
              `token: ${e instanceof Error ? e.message : String(e)}. Re-run ` +
              "`bootstrap`.",
            ],
          };
        }

        const mailbox = context.globalArgs.mailbox;
        try {
          await withGraphContext(
            `open ${mailbox}`,
            () =>
              graphRequest(
                token,
                "GET",
                `${mailboxRoot(mailbox)}/mailFolders/inbox?$select=id`,
              ),
          );
        } catch (e) {
          return {
            pass: false,
            errors: [e instanceof Error ? e.message : String(e)],
          };
        }
        context.logger.info("Pre-flight: {mailbox} is reachable", { mailbox });
        return { pass: true };
      },
    },
  },
};
