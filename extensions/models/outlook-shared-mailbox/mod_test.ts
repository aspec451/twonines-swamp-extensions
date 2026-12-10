// Outlook Shared Mailbox Model Tests
// SPDX-License-Identifier: MIT
// deno-lint-ignore-file no-import-prefix

import {
  assertEquals,
  assertRejects,
  assertStringIncludes,
  assertThrows,
} from "jsr:@std/assert@1";
import {
  createModelTestContext,
  withMockedFetch,
} from "@systeminit/swamp-testing";
import { model, resolveFolder } from "./mod.ts";

// ---------------------------------------------------------------------------
// Fixtures
// ---------------------------------------------------------------------------

const MAILBOX = "shared@example.com";
const ROOT = `/v1.0/users/${MAILBOX}`;

const GLOBAL_ARGS = {
  tenantId: "test-tenant",
  clientId: "test-client",
  refreshToken: "test-refresh-token",
  mailbox: MAILBOX,
  scopes: "offline_access User.Read Mail.ReadWrite.Shared",
};

const DEFINITION = {
  id: "test-id",
  name: "test-mailbox",
  version: 1,
  tags: {},
};

const TOKEN_OK = {
  access_token: "test-access-token",
  refresh_token: "rotated-refresh-token",
  expires_in: 3600,
  token_type: "Bearer",
  scope: "offline_access User.Read Mail.ReadWrite.Shared",
};

// Inbox -> Tickets -> Facilities, plus Sent Items at the root.
const ROOT_FOLDERS = [
  {
    id: "inbox",
    displayName: "Inbox",
    totalItemCount: 3,
    unreadItemCount: 1,
    childFolderCount: 1,
  },
  {
    id: "sent",
    displayName: "Sent Items",
    totalItemCount: 9,
    unreadItemCount: 0,
    childFolderCount: 0,
  },
];
const INBOX_CHILDREN = [
  {
    id: "tickets",
    displayName: "Tickets",
    totalItemCount: 0,
    unreadItemCount: 0,
    childFolderCount: 1,
  },
];
const TICKETS_CHILDREN = [
  {
    id: "facilities",
    displayName: "Facilities",
    totalItemCount: 0,
    unreadItemCount: 0,
    childFolderCount: 0,
  },
];

const MSG_INBOX = {
  id: "m-inbox",
  subject: "RE: Printer offline on floor 3",
  from: { emailAddress: { name: "Requester", address: "r@example.com" } },
  receivedDateTime: "2026-12-10T16:36:43Z",
  isRead: false,
  parentFolderId: "inbox",
  conversationId: "conv-1",
  bodyPreview: "Driver   reinstalled\r\n still offline",
  webLink: "https://outlook.office365.com/owa/?ItemID=m-inbox",
};
const MSG_SENT = {
  ...MSG_INBOX,
  id: "m-sent",
  subject: "Re: Printer offline on floor 3",
  receivedDateTime: "2026-12-10T16:25:08Z",
  parentFolderId: "sent",
};

function json(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json" },
  });
}

function graphError(code: string, message: string, status: number): Response {
  return json({ error: { code, message } }, status);
}

/**
 * Route Entra and Graph calls by decoded pathname. The folder tree is always
 * served; `extra` handles the message endpoints a test cares about.
 */
function handlerFor(
  extra: (path: string, u: URL, req: Request) => Response | undefined,
): (req: Request) => Response | Promise<Response> {
  return (req: Request) => {
    const u = new URL(req.url);
    const path = decodeURIComponent(u.pathname);

    if (path.endsWith("/oauth2/v2.0/token")) return json(TOKEN_OK);
    if (path === `${ROOT}/mailFolders`) return json({ value: ROOT_FOLDERS });
    if (path === `${ROOT}/mailFolders/inbox/childFolders`) {
      return json({ value: INBOX_CHILDREN });
    }
    if (path === `${ROOT}/mailFolders/tickets/childFolders`) {
      return json({ value: TICKETS_CHILDREN });
    }

    const response = extra(path, u, req);
    if (response) return response;

    return graphError(
      "unexpectedCall",
      `No mock route for ${req.method} ${path}`,
      500,
    );
  };
}

/** Drop the rotated-token record every authenticated method writes. */
function withoutRotation<T extends { specName: string; name?: string }>(
  rs: T[],
): T[] {
  return rs.filter((r) =>
    !(r.specName === "bootstrap" && r.name === "refresh_token")
  );
}

// deno-lint-ignore no-explicit-any
type ExecCtx = any;

function ctx() {
  return createModelTestContext({
    globalArgs: GLOBAL_ARGS,
    definition: DEFINITION,
  });
}

// ---------------------------------------------------------------------------
// Model export structure
// ---------------------------------------------------------------------------

Deno.test("outlook-shared-mailbox model: has correct type", () => {
  assertEquals(model.type, "@twonines/outlook-shared-mailbox");
});

Deno.test("outlook-shared-mailbox model: has valid version format", () => {
  assertEquals(/^\d{4}\.\d{2}\.\d{2}\.\d+$/.test(model.version), true);
});

Deno.test("outlook-shared-mailbox model: refreshToken is marked sensitive", () => {
  const meta = model.globalArguments.shape.refreshToken.meta();
  assertEquals(meta?.sensitive, true);
});

Deno.test("outlook-shared-mailbox model: default scopes request shared mail write and a refresh token", () => {
  const parsed = model.globalArguments.parse({
    tenantId: "t",
    clientId: "c",
    refreshToken: "r",
    mailbox: MAILBOX,
  });
  assertStringIncludes(parsed.scopes, "Mail.ReadWrite.Shared");
  assertStringIncludes(parsed.scopes, "offline_access");
});

Deno.test("outlook-shared-mailbox model: has required methods and resources", () => {
  assertEquals(Object.keys(model.methods).sort(), [
    "bootstrap",
    "find_messages",
    "list_folders",
    "move_messages",
  ]);
  assertEquals(Object.keys(model.resources).sort(), [
    "bootstrap",
    "folders",
    "messages",
    "moves",
  ]);
});

Deno.test("outlook-shared-mailbox model: move_messages is a dry run by default", () => {
  const args = model.methods.move_messages.arguments.parse({
    destination: "Inbox",
  });
  assertEquals(args.dryRun, true);
  assertEquals(args.maxMessages, 20);
});

// ---------------------------------------------------------------------------
// resolveFolder
// ---------------------------------------------------------------------------

const FOLDERS = [
  {
    id: "a",
    name: "Facilities",
    path: "Inbox/Tickets/Facilities",
    totalCount: 0,
    unreadCount: 0,
    childCount: 0,
  },
  {
    id: "b",
    name: "Alerts",
    path: "Inbox/Alerts",
    totalCount: 0,
    unreadCount: 0,
    childCount: 0,
  },
  {
    id: "c",
    name: "Alerts",
    path: "Archive/Alerts",
    totalCount: 0,
    unreadCount: 0,
    childCount: 0,
  },
];

Deno.test("resolveFolder: matches a full path case-insensitively", () => {
  assertEquals(resolveFolder(FOLDERS, "inbox/tickets/facilities").id, "a");
});

Deno.test("resolveFolder: accepts '>' and '\\' as separators", () => {
  assertEquals(resolveFolder(FOLDERS, "Inbox > Tickets > Facilities").id, "a");
  assertEquals(resolveFolder(FOLDERS, "Inbox\\Tickets\\Facilities").id, "a");
});

Deno.test("resolveFolder: matches a bare name that is unique", () => {
  assertEquals(resolveFolder(FOLDERS, "Facilities").id, "a");
});

Deno.test("resolveFolder: an ambiguous name lists the candidates", () => {
  const err = assertThrows(() => resolveFolder(FOLDERS, "Alerts"));
  assertStringIncludes((err as Error).message, "Inbox/Alerts");
  assertStringIncludes((err as Error).message, "Archive/Alerts");
});

Deno.test("resolveFolder: an unknown folder suggests close matches", () => {
  const err = assertThrows(() => resolveFolder(FOLDERS, "Tickets/Facility"));
  assertStringIncludes((err as Error).message, "No folder");
});

// ---------------------------------------------------------------------------
// bootstrap
// ---------------------------------------------------------------------------

Deno.test("bootstrap: completes device code flow and restarts the rotation chain", async () => {
  const { context, getWrittenResources } = ctx();
  let tokenCalls = 0;
  const { result } = await withMockedFetch(
    (req: Request) => {
      const path = new URL(req.url).pathname;
      if (path.endsWith("/oauth2/v2.0/devicecode")) {
        return json({
          device_code: "dc-1",
          user_code: "ABC-DEF",
          verification_uri: "https://microsoft.com/devicelogin",
          expires_in: 900,
          interval: 0,
          message: "Enter ABC-DEF",
        });
      }
      if (path.endsWith("/oauth2/v2.0/token")) {
        tokenCalls++;
        if (tokenCalls === 1) {
          return json({ error: "authorization_pending" }, 400);
        }
        return json(TOKEN_OK);
      }
      if (path === "/v1.0/me") {
        return json({ userPrincipalName: "me@example.com" });
      }
      return graphError("unexpectedCall", path, 500);
    },
    () => model.methods.bootstrap.execute({}, context as ExecCtx),
  );

  assertEquals(result.dataHandles.length, 1);
  assertEquals(tokenCalls, 2);
  const all = getWrittenResources();
  const rotation = all.find((r) => r.name === "refresh_token");
  assertEquals(rotation?.data.refreshToken, "rotated-refresh-token");
  const main = withoutRotation(all)[0];
  assertEquals(main.data.status, "authenticated");
  assertEquals(main.data.account, "me@example.com");
  assertEquals(main.data.refreshToken, "rotated-refresh-token");
});

Deno.test("bootstrap: a token response with no refresh token fails", async () => {
  const { context } = ctx();
  await assertRejects(
    () =>
      withMockedFetch(
        (req: Request) => {
          const path = new URL(req.url).pathname;
          if (path.endsWith("/oauth2/v2.0/devicecode")) {
            return json({
              device_code: "dc",
              user_code: "X",
              verification_uri: "https://microsoft.com/devicelogin",
              expires_in: 900,
              interval: 0,
              message: "",
            });
          }
          const { refresh_token: _drop, ...noRefresh } = TOKEN_OK;
          return json(noRefresh);
        },
        () => model.methods.bootstrap.execute({}, context as ExecCtx),
      ),
    Error,
    "offline_access",
  );
});

// ---------------------------------------------------------------------------
// list_folders
// ---------------------------------------------------------------------------

Deno.test("list_folders: walks nested folders into full paths and rotates the token", async () => {
  const { context, getWrittenResources } = ctx();
  await withMockedFetch(
    handlerFor(() => undefined),
    () =>
      model.methods.list_folders.execute(
        { maxDepth: 6 },
        context as ExecCtx,
      ),
  );

  const all = getWrittenResources();
  assertEquals(
    all.some((r) =>
      r.name === "refresh_token" &&
      r.data.refreshToken === "rotated-refresh-token"
    ),
    true,
  );
  const out = withoutRotation(all)[0].data;
  assertEquals(
    (out.folders as { path: string }[]).map((f) => f.path),
    [
      "Inbox",
      "Inbox/Tickets",
      "Inbox/Tickets/Facilities",
      "Sent Items",
    ],
  );
  assertEquals(out.truncated, false);
});

Deno.test("list_folders: reports truncation when maxDepth stops the walk", async () => {
  const { context, getWrittenResources } = ctx();
  await withMockedFetch(
    handlerFor(() => undefined),
    () =>
      model.methods.list_folders.execute(
        { maxDepth: 1 },
        context as ExecCtx,
      ),
  );
  const out = withoutRotation(getWrittenResources())[0].data;
  assertEquals(out.folderCount, 2);
  assertEquals(out.truncated, true);
});

Deno.test("list_folders: a sign-in name gets primary-address guidance", async () => {
  const { context } = ctx();
  await assertRejects(
    () =>
      withMockedFetch(
        (req: Request) => {
          const path = new URL(req.url).pathname;
          if (path.endsWith("/oauth2/v2.0/token")) return json(TOKEN_OK);
          return graphError(
            "ErrorInvalidUser",
            "The requested user is invalid.",
            404,
          );
        },
        () =>
          model.methods.list_folders.execute(
            { maxDepth: 6 },
            context as ExecCtx,
          ),
      ),
    Error,
    "primary SMTP address",
  );
});

// ---------------------------------------------------------------------------
// find_messages
// ---------------------------------------------------------------------------

Deno.test("find_messages: searches one folder and resolves folder paths", async () => {
  const { context, getWrittenResources } = ctx();
  let searched = "";
  await withMockedFetch(
    handlerFor((path, u) => {
      if (path === `${ROOT}/mailFolders/inbox/messages`) {
        searched = u.searchParams.get("$search") ?? "";
        return json({ value: [MSG_INBOX] });
      }
      return undefined;
    }),
    () =>
      model.methods.find_messages.execute(
        { query: "Printer", folder: "Inbox", limit: 25 },
        context as ExecCtx,
      ),
  );
  assertEquals(searched, '"Printer"');
  const out = withoutRotation(getWrittenResources())[0].data;
  const msgs = out.messages as { folderPath: string; preview: string }[];
  assertEquals(out.folder, "Inbox");
  assertEquals(msgs[0].folderPath, "Inbox");
  assertEquals(msgs[0].preview, "Driver reinstalled still offline");
});

// ---------------------------------------------------------------------------
// move_messages
// ---------------------------------------------------------------------------

Deno.test("move_messages: dry run leaves Sent Items copies out of a query", async () => {
  const { context, getWrittenResources } = ctx();
  await withMockedFetch(
    handlerFor((path, _u, req) => {
      if (req.method === "POST") {
        return graphError("unexpectedCall", "dry run must not move", 500);
      }
      if (path === `${ROOT}/messages`) {
        return json({ value: [MSG_INBOX, MSG_SENT] });
      }
      return undefined;
    }),
    () =>
      model.methods.move_messages.execute(
        model.methods.move_messages.arguments.parse({
          destination: "Inbox/Tickets/Facilities",
          query: "Printer",
        }),
        context as ExecCtx,
      ),
  );
  const out = withoutRotation(getWrittenResources())[0].data;
  const results = out.results as { id: string; status: string }[];
  assertEquals(out.dryRun, true);
  assertEquals(results.map((r) => [r.id, r.status]), [
    ["m-inbox", "would-move"],
  ]);
});

Deno.test("move_messages: moves by id to the resolved destination", async () => {
  const { context, getWrittenResources } = ctx();
  let posted: unknown = null;
  await withMockedFetch(
    handlerFor((path, _u, req) => {
      if (path === `${ROOT}/messages/m-inbox` && req.method === "GET") {
        return json(MSG_INBOX);
      }
      if (path === `${ROOT}/messages/m-inbox/move` && req.method === "POST") {
        return req.json().then((b) => {
          posted = b;
          return json({ id: "m-inbox-new" }, 201);
        }) as unknown as Response;
      }
      return undefined;
    }),
    () =>
      model.methods.move_messages.execute(
        model.methods.move_messages.arguments.parse({
          destination: "Facilities",
          messageIds: ["m-inbox"],
          dryRun: false,
        }),
        context as ExecCtx,
      ),
  );
  assertEquals(posted, { destinationId: "facilities" });
  const out = withoutRotation(getWrittenResources())[0].data;
  assertEquals(out.moved, 1);
  assertEquals(
    (out.results as { newId: string }[])[0].newId,
    "m-inbox-new",
  );
});

Deno.test("move_messages: a message already in the destination is skipped", async () => {
  const { context, getWrittenResources } = ctx();
  await withMockedFetch(
    handlerFor((path, _u, req) => {
      if (path === `${ROOT}/messages/m-filed` && req.method === "GET") {
        return json({ ...MSG_INBOX, id: "m-filed", parentFolderId: "facilities" });
      }
      return undefined;
    }),
    () =>
      model.methods.move_messages.execute(
        model.methods.move_messages.arguments.parse({
          destination: "Facilities",
          messageIds: ["m-filed"],
          dryRun: false,
        }),
        context as ExecCtx,
      ),
  );
  const out = withoutRotation(getWrittenResources())[0].data;
  assertEquals(out.skipped, 1);
  assertEquals(out.moved, 0);
});

Deno.test("move_messages: refuses a selection over maxMessages", async () => {
  const { context } = ctx();
  const many = Array.from({ length: 5 }, (_, i) => ({
    ...MSG_INBOX,
    id: `m-${i}`,
  }));
  await assertRejects(
    () =>
      withMockedFetch(
        handlerFor((path) =>
          path === `${ROOT}/messages` ? json({ value: many }) : undefined
        ),
        () =>
          model.methods.move_messages.execute(
            model.methods.move_messages.arguments.parse({
              destination: "Inbox",
              query: "x",
              maxMessages: 3,
            }),
            context as ExecCtx,
          ),
      ),
    Error,
    "over maxMessages=3",
  );
});

Deno.test("move_messages: an unknown destination fails before anything moves", async () => {
  const { context } = ctx();
  await assertRejects(
    () =>
      withMockedFetch(
        handlerFor(() => undefined),
        () =>
          model.methods.move_messages.execute(
            model.methods.move_messages.arguments.parse({
              destination: "Inbox/Nowhere",
              messageIds: ["m-inbox"],
              dryRun: false,
            }),
            context as ExecCtx,
          ),
      ),
    Error,
    "No folder",
  );
});

Deno.test("move_messages: needs messageIds or a query", async () => {
  const { context } = ctx();
  await assertRejects(
    () =>
      model.methods.move_messages.execute(
        model.methods.move_messages.arguments.parse({ destination: "Inbox" }),
        context as ExecCtx,
      ),
    Error,
    "messageIds, a query",
  );
});

// ---------------------------------------------------------------------------
// Pre-flight checks
// ---------------------------------------------------------------------------

// deno-lint-ignore no-explicit-any
const checks = (model as any).checks;

function checkCtx(globalArgs: Record<string, unknown> = GLOBAL_ARGS) {
  return { globalArgs, logger: { info: () => {} } };
}

Deno.test("write-scope-granted: passes with Mail.ReadWrite.Shared", () => {
  assertEquals(checks["write-scope-granted"].execute(checkCtx()).pass, true);
});

Deno.test("write-scope-granted: fails on a read-only scope set", () => {
  const r = checks["write-scope-granted"].execute(
    checkCtx({ ...GLOBAL_ARGS, scopes: "offline_access User.Read Mail.Read" }),
  );
  assertEquals(r.pass, false);
  assertStringIncludes(r.errors[0], "Mail.ReadWrite.Shared");
});

Deno.test("mailbox-reachable: passes when the inbox opens", async () => {
  const { result } = await withMockedFetch(
    handlerFor((path) =>
      path === `${ROOT}/mailFolders/inbox` ? json({ id: "inbox" }) : undefined
    ),
    () => checks["mailbox-reachable"].execute(checkCtx()),
  );
  assertEquals(result.pass, true);
});

Deno.test("mailbox-reachable: fails with guidance when access is denied", async () => {
  const { result } = await withMockedFetch(
    handlerFor((path) =>
      path === `${ROOT}/mailFolders/inbox`
        ? graphError("ErrorAccessDenied", "Access is denied.", 403)
        : undefined
    ),
    () => checks["mailbox-reachable"].execute(checkCtx()),
  );
  assertEquals(result.pass, false);
  assertStringIncludes(result.errors[0], "Full Access");
});

Deno.test("mailbox-reachable: a superseded refresh token is skipped, not blocked", async () => {
  const { result } = await withMockedFetch(
    (req: Request) =>
      new URL(req.url).pathname.endsWith("/oauth2/v2.0/token")
        ? json({ error: "invalid_grant", error_description: "expired" }, 400)
        : graphError("unexpectedCall", "no graph call expected", 500),
    () => checks["mailbox-reachable"].execute(checkCtx()),
  );
  assertEquals(result.pass, true);
});
