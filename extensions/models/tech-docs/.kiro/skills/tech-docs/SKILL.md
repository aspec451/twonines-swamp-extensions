---
name: tech-docs
description: >-
  Search the internal tech docs knowledge base with the @twonines/tech-docs
  swamp behavior. Use for how-tos, runbooks, procedures and reference pages
  from techdocs and the indexed git repos. Triggers on "techdocs", "tech
  docs", "technical documentation", "knowledge base", "KB", "runbook",
  "how-to", "procedure", "standard procedure", "internal docs", "wiki", or
  when the user asks how the team does something or needs an internal doc
  link.
---

# Tech docs

The `tech-docs` behavior queries a knowledge base through its MCP endpoint. Each
run prints one line per passage: score, source URL, excerpt. Read that output.
Do not query the data again.

## Search

```bash
swamp behavior run tech-docs query --input query="how do I request a DNS record"
```

- The behavior's `knowledgeBaseId` and `dataSourceIds` are the defaults. Pass
  `--input knowledgeBaseId=<id>` or `--input 'dataSourceIds:json=["<id>"]'` to
  override them for one run.
- `numberOfResults` defaults to 5 and is capped at 20. Raise it only when the
  first results miss.
- Write the query as a natural language question or topic. Retry with other
  words before you raise `numberOfResults`.

## Answer from the results

1. Quote or summarize the passages. Do not add facts they do not contain.
2. Give the source URL for each claim. A line that starts with `s3://` has no
   public URL. Give the path.
3. Passages are chunks. A chunk can miss the start of its page. Open the URL
   when the answer needs the full procedure.
4. Say so when the results do not answer the question.

## Other methods

- `listKnowledgeBases` shows the knowledge bases, their type and their data
  sources, with the IDs to use above.
- `tools` lists the raw MCP tools. `AgenticQueryKnowledgeBases` works only on
  MANAGED knowledge bases. Use `query` for VECTOR knowledge bases.

## Setup (once per repo)

```bash
swamp behavior create @twonines/tech-docs tech-docs \
  --global-arg url=<MCP endpoint URL> \
  --global-arg knowledgeBaseId=<id from listKnowledgeBases>
swamp behavior run tech-docs login   # opens a browser; tokens auto-refresh
```

Find the existing instance with `swamp behavior list` first. If a method fails
with "Run login", run `login` again. To set `dataSourceIds` as a default, edit
the behavior definition.
