import { assertStringIncludes } from "jsr:@std/assert@1";
import { passageLine } from "./mod.ts";

Deno.test("passageLine strips front matter and shows url and score", () => {
  const raw = JSON.stringify({
    content: {
      text: "---\noriginal_url: https://x/y\ntitle: T\n---\nBody here",
    },
    score: 0.5,
  });
  const line = passageLine(raw);
  assertStringIncludes(line, "[0.50] https://x/y");
  assertStringIncludes(line, "Body here");
});

Deno.test("a continuation chunk takes the url of its document's first chunk", async () => {
  const { urlsByUri } = await import("./mod.ts");
  const uri = "s3://b/a.md";
  const first = {
    content: { text: "---\noriginal_url: https://x/a\n---\nOne" },
    location: { s3Location: { uri } },
  };
  const next = { content: { text: "Two" }, location: { s3Location: { uri } } };
  const urls = urlsByUri([JSON.stringify(first), JSON.stringify(next)]);
  assertStringIncludes(passageLine(JSON.stringify(next), urls), "https://x/a");
});

import { assertEquals, assertRejects } from "jsr:@std/assert@1";
import {
  discoverOAuth,
  model,
  parseRpc,
  resourceMetadataFromChallenge,
  wellKnownUrl,
} from "./mod.ts";

const MCP = "https://mcp.example.com/knowledgebase";
const json = (body: unknown, init: ResponseInit = {}) =>
  new Response(JSON.stringify(body), {
    headers: { "content-type": "application/json" },
    ...init,
  });

/** Replace fetch with a router for one test; records the calls. */
async function withFetch(
  route: (req: Request) => Response | Promise<Response>,
  fn: (calls: Request[]) => Promise<void>,
) {
  const real = globalThis.fetch;
  const calls: Request[] = [];
  globalThis.fetch = (input, init) => {
    const req = new Request(input, init);
    calls.push(req);
    return Promise.resolve(route(req));
  };
  try {
    await fn(calls);
  } finally {
    globalThis.fetch = real;
  }
}

Deno.test("OAuth helpers and RPC parsing", () => {
  assertEquals(
    wellKnownUrl("https://a.example.com/x/", "oauth-authorization-server"),
    "https://a.example.com/.well-known/oauth-authorization-server/x",
  );
  assertEquals(
    resourceMetadataFromChallenge('Bearer resource_metadata="https://m/p"'),
    "https://m/p",
  );
  assertEquals(
    parseRpc('{"id":2,"result":1}', "application/json", 2)?.result,
    1,
  );
  assertEquals(
    parseRpc('data: {"id":2,"result":2}\n\n', "text/event-stream", 2)?.result,
    2,
  );
});

/** JSON-RPC body of a request, or {} for anything else (e.g. the form-encoded token call). */
async function rpcBody(req: Request) {
  return req.headers.get("content-type")?.includes("json")
    ? await req.clone().json()
    : {};
}

function oauthRoutes(req: Request): Response | undefined {
  const u = new URL(req.url);
  if (u.pathname === "/.well-known/oauth-protected-resource") {
    return json({
      resource: "https://mcp.example.com/",
      authorization_servers: ["https://mcp.example.com/"],
    });
  }
  if (u.pathname === "/.well-known/oauth-authorization-server") {
    return json({
      authorization_endpoint: "https://mcp.example.com/auth",
      token_endpoint: "https://mcp.example.com/token",
      registration_endpoint: "https://mcp.example.com/register",
      code_challenge_methods_supported: ["S256"],
    });
  }
}

Deno.test("discoverOAuth finds endpoints without a challenge header", async () => {
  await withFetch(
    (req) =>
      oauthRoutes(req) ??
        new Response('{"error":"Unauthorized"}', { status: 401 }),
    async () => {
      const ep = await discoverOAuth(MCP, 5000);
      assertEquals(ep.tokenEndpoint, "https://mcp.example.com/token");
      assertEquals(ep.resource, "https://mcp.example.com/");
    },
  );
});

Deno.test("discoverOAuth rejects anonymous access and non-https endpoints", async () => {
  await withFetch(() => json({ ok: true }), async () => {
    await assertRejects(() => discoverOAuth(MCP, 5000), Error, "anonymous");
  });
  await withFetch(
    (req) => {
      const u = new URL(req.url);
      if (u.pathname === "/.well-known/oauth-authorization-server") {
        return json({
          authorization_endpoint: "http://evil.example.com/auth",
          token_endpoint: "https://mcp.example.com/token",
          registration_endpoint: "https://mcp.example.com/register",
        });
      }
      return oauthRoutes(req) ?? new Response("", { status: 401 });
    },
    async () => {
      await assertRejects(() => discoverOAuth(MCP, 5000), Error, "non-https");
    },
  );
});

type Written = { spec: string; name: string; data: Record<string, unknown> };

function makeCtx(written: Written[]) {
  const session = {
    url: MCP,
    resource: "https://mcp.example.com/",
    tokenEndpoint: "https://mcp.example.com/token",
    clientId: "c1",
    redirectUri: "http://127.0.0.1:1/callback",
    accessToken: "old",
    refreshToken: "r1",
    expiresAt: new Date(Date.now() + 3_600_000).toISOString(),
    updatedAt: new Date().toISOString(),
  };
  return {
    globalArgs: { url: MCP, timeoutMs: 5000 },
    logger: { info: (_m: string) => {} },
    readResource: (_n: string) => Promise.resolve(session),
    writeResource: (
      spec: string,
      name: string,
      data: Record<string, unknown>,
    ) => {
      written.push({ spec, name, data });
      return Promise.resolve({ name });
    },
  };
}

/** MCP server stub: rejects the "old" token once, then answers tools/call with `text`. */
function mcpRoute(text: string) {
  return async (req: Request) => {
    if (new URL(req.url).pathname === "/token") {
      return json({
        access_token: "new",
        refresh_token: "r2",
        expires_in: 3600,
      });
    }
    if (req.headers.get("authorization") === "Bearer old") {
      return new Response("", { status: 401 });
    }
    const body = await rpcBody(req);
    if (body.method === "initialize") {
      return json({ jsonrpc: "2.0", id: 1, result: {} }, {
        headers: { "content-type": "application/json", "mcp-session-id": "s" },
      });
    }
    if (body.method === "tools/call") {
      return json({
        jsonrpc: "2.0",
        id: 2,
        result: { content: [{ type: "text", text }] },
      });
    }
    return new Response("", { status: 202 });
  };
}

Deno.test("query refreshes the token after a 401 and writes a schema-valid result", async () => {
  const written: Written[] = [];
  const text = JSON.stringify([{
    content: { text: "---\noriginal_url: https://x/a\n---\nBody" },
    location: { s3Location: { uri: "s3://b/a.md" } },
    score: 0.9,
  }]);
  await withFetch(mcpRoute(text), async (calls) => {
    await model.methods.query.execute(
      model.methods.query.arguments.parse({
        query: "q",
        knowledgeBaseId: "kb",
      }),
      makeCtx(written),
    );
    assertEquals(calls.some((c) => new URL(c.url).pathname === "/token"), true);
  });
  const session = written.find((w) => w.spec === "session")!;
  assertEquals(session.data.accessToken, "new");
  const result = written.find((w) => w.spec === "result")!;
  model.resources.result.schema.parse(result.data);
  assertEquals((result.data.passages as unknown[]).length, 1);
});

Deno.test("query clamps numberOfResults to 20 and says so", async () => {
  const written: Written[] = [];
  let sent: number | undefined;
  await withFetch(async (req) => {
    const body = await rpcBody(req);
    if (body.method === "tools/call") {
      sent = body.params.arguments.number_of_results;
    }
    return mcpRoute("[]")(req);
  }, async () => {
    await model.methods.query.execute(
      model.methods.query.arguments.parse({
        query: "q",
        knowledgeBaseId: "kb",
        numberOfResults: 99,
      }),
      makeCtx(written),
    );
  });
  assertEquals(sent, 20);
  assertEquals(written.find((w) => w.spec === "result")!.data.capped, true);
});

Deno.test("listKnowledgeBases output matches the result schema", async () => {
  const written: Written[] = [];
  const kbs = {
    KB1: { name: "n", type: "VECTOR", data_sources: [{ id: "d", name: "ds" }] },
  };
  await withFetch(mcpRoute(JSON.stringify(kbs)), async () => {
    await model.methods.listKnowledgeBases.execute({}, makeCtx(written));
  });
  const result = written.find((w) => w.spec === "result")!;
  model.resources.result.schema.parse(result.data);
  assertEquals(result.data.summary, "1 knowledge bases");
});

Deno.test("a tool error is thrown before any result is written", async () => {
  const written: Written[] = [];
  await withFetch(async (req) => {
    const body = await rpcBody(req);
    if (
      body.method === "tools/call" &&
      req.headers.get("authorization") !== "Bearer old"
    ) {
      return json({
        jsonrpc: "2.0",
        id: 2,
        result: { isError: true, content: [{ type: "text", text: "boom" }] },
      });
    }
    return mcpRoute("")(req);
  }, async () => {
    await assertRejects(
      () =>
        model.methods.query.execute(
          model.methods.query.arguments.parse({
            query: "q",
            knowledgeBaseId: "kb",
          }),
          makeCtx(written),
        ),
      Error,
      "boom",
    );
  });
  assertEquals(written.filter((w) => w.spec === "result").length, 0);
});

Deno.test("query uses the behavior's defaults and fails without a knowledge base", async () => {
  const written: Written[] = [];
  const sent: Record<string, unknown>[] = [];
  const route = async (req: Request) => {
    const body = await rpcBody(req);
    if (body.method === "tools/call") sent.push(body.params.arguments);
    return mcpRoute("[]")(req);
  };
  const ctx = makeCtx(written);
  ctx.globalArgs = {
    ...ctx.globalArgs,
    knowledgeBaseId: "kb-default",
    dataSourceIds: ["ds1"],
  } as typeof ctx.globalArgs;
  await withFetch(route, async () => {
    await model.methods.query.execute(
      model.methods.query.arguments.parse({ query: "q" }),
      ctx,
    );
    await model.methods.query.execute(
      model.methods.query.arguments.parse({
        query: "q",
        knowledgeBaseId: "kb-arg",
        dataSourceIds: ["ds2"],
      }),
      ctx,
    );
    await assertRejects(
      () =>
        model.methods.query.execute(
          model.methods.query.arguments.parse({ query: "q" }),
          makeCtx([]),
        ),
      Error,
      "knowledgeBaseId",
    );
  });
  assertEquals(sent[0].knowledge_base_id, "kb-default");
  assertEquals(sent[0].data_source_ids, ["ds1"]);
  assertEquals(sent[1].knowledge_base_id, "kb-arg");
  assertEquals(sent[1].data_source_ids, ["ds2"]);
});

Deno.test("a 429 is retried once after Retry-After", async () => {
  const written: Written[] = [];
  let tries = 0;
  await withFetch(async (req) => {
    const body = await rpcBody(req);
    if (body.method === "tools/call" && tries++ === 0) {
      return new Response("", { status: 429, headers: { "retry-after": "0" } });
    }
    return mcpRoute("[]")(req);
  }, async () => {
    await model.methods.query.execute(
      model.methods.query.arguments.parse({
        query: "q",
        knowledgeBaseId: "kb",
      }),
      makeCtx(written),
    );
  });
  assertEquals(tries, 2);
  assertEquals(written.filter((w) => w.spec === "result").length, 1);
});
