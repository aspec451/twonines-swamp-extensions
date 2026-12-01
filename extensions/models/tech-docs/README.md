# @twonines/tech-docs

Tech docs knowledge base search for
[swamp](https://github.com/swamp-club/swamp).

Calls the MCP endpoint of a knowledge base service (for example an Amazon
Bedrock knowledge base behind an MCP gateway) and keeps the output small:

- **Output is compact.** `query` prints one line per passage:
  `[score] source-url  excerpt`. Excerpts are cut at 300 characters and the
  front matter is removed. The structured result is stored as data (instance
  name = method name).
- **Results are capped.** `numberOfResults` defaults to 5. Values above 20 are
  lowered to 20, and the stored result has `capped: true`.
- **Source URLs are filled in.** Only the first chunk of a document carries its
  `original_url`. A later chunk of the same document in the results takes that
  URL. A chunk with no match shows its storage path.

The extension also ships a `tech-docs` agent skill that tells the agent when to
run `query`.

Adapted from `@twonines/sourcebot` (MIT).

## Methods

| Method               | Description                                                                   |
| -------------------- | ----------------------------------------------------------------------------- |
| `login`              | Browser OAuth (PKCE) login; stores a vault-backed session that auto-refreshes |
| `listKnowledgeBases` | Knowledge bases you can access, with type, description and data sources       |
| `query`              | Top passages from one knowledge base; narrow with `dataSourceIds`             |
| `tools`              | The raw MCP tools and input schemas the endpoint offers                       |

## Quick Start

```bash
swamp extension pull @twonines/tech-docs
swamp behavior create @twonines/tech-docs tech-docs \
  --global-arg url=https://mcp.example.com/knowledgebase
swamp behavior run tech-docs login
swamp behavior run tech-docs listKnowledgeBases
```

`listKnowledgeBases` prints one line per knowledge base: its ID, name, type, and
the `id:name` of each data source. Put the ID you want in the behavior
definition, then search:

```bash
swamp behavior edit tech-docs   # add knowledgeBaseId (and dataSourceIds) under globalArguments
swamp behavior run tech-docs query --input query="how do I request a DNS record"
```

To override the defaults for one run:

```bash
swamp behavior run tech-docs query --input query="zabbix" \
  --input knowledgeBaseId=<knowledge base id> \
  --input 'dataSourceIds:json=["<data source id>"]' \
  --input numberOfResults=10
```

## Reading results

The terminal output is usually enough. To re-read the last result of a method
without calling the server again:

```bash
swamp data query 'behavior("tech-docs") && name == "query"' --select attributes
swamp data query 'behavior("tech-docs") && name == "listKnowledgeBases"' \
  --select attributes
```

## Global arguments

| Argument          | Required | Notes                                                               |
| ----------------- | -------- | ------------------------------------------------------------------- |
| `url`             | yes      | Full MCP endpoint URL, e.g. `https://mcp.example.com/knowledgebase` |
| `knowledgeBaseId` | no       | Default knowledge base for `query` (ID from `listKnowledgeBases`)   |
| `dataSourceIds`   | no       | Default data sources for `query`; leave unset to search all of them |
| `timeoutMs`       | no       | Per-request timeout, default `60000`                                |

`query` fails with a clear message when neither the `knowledgeBaseId` input nor
the global argument is set. An input always wins over the global argument.

For several knowledge base services, create one behavior per service with its
own `url` and run `login` on each.

## Authentication

`login` signs in with OAuth 2.0 and PKCE:

1. It sends an unauthenticated request to the endpoint and reads the
   `WWW-Authenticate` challenge to find the protected-resource metadata (RFC
   9728). If there is no challenge, it tries
   `/.well-known/oauth-protected-resource` with the endpoint path appended, then
   without it, on the endpoint's host.
2. It reads the authorization server's metadata (RFC 8414) to find the
   authorize, token and registration endpoints. It refuses endpoints that are
   not https.
3. It registers a public client (RFC 7591), opens the browser, and receives the
   code on `http://127.0.0.1:53682/callback`. Pass `--input port=<port>` to use
   another port.

Tokens are stored in the repo's default vault as a hidden `session` resource.
Later calls refresh the token when it is close to expiry. When the refresh token
stops working, methods fail with "Run the login method".

Requirements: the service must support OAuth for MCP with dynamic client
registration.

## Caveats

- `query` returns passages (chunks), not whole pages. Open the source URL when
  you need the full procedure.
- `query` does not follow `nextToken` paging.
- The agentic tool `AgenticQueryKnowledgeBases` works only on MANAGED knowledge
  bases and is not wrapped. `listKnowledgeBases` shows each knowledge base's
  type. Use `tools` to see the raw tool list.
- The passage format was checked against one vector knowledge base. A passage
  that does not match it prints as raw text.
