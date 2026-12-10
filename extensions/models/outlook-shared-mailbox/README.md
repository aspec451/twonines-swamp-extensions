# @twonines/outlook-shared-mailbox

Find and file mail in an Exchange Online **shared mailbox** via the Microsoft
Graph API, using a public client app registration with device code flow — no
client secret.

The `auth.ts` and `graph.ts` helpers are the same ones
`@twonines/sharepoint-list` ships, adapted from
[`@webframp/microsoft/teams`][teams], which is Apache-2.0; attribution and the
list of changes are in those file headers. The registry's other Outlook
extensions are read-only, personal-mailbox only, or app-only with tenant-wide
mail access, and none can walk a shared mailbox's folder tree or move a message.
This one does both, and addresses folders by **path** (`Inbox/Tickets/Facilities`)
rather than by Graph's opaque folder ids.

[teams]: https://github.com/webframp/swamp-extensions

## Methods

| Method          | Description                                                             |
| --------------- | ----------------------------------------------------------------------- |
| `bootstrap`     | Device code flow auth; outputs refresh token for the vault              |
| `list_folders`  | The whole folder tree with full paths and counts — start here           |
| `find_messages` | Search the mailbox or one folder; returns ids and resolved folder paths |
| `move_messages` | Fan-out move to a folder by path; dry run unless `dryRun=false`         |

## Prerequisite: app registration

This model needs an Entra **public client** app registration with delegated
scopes `offline_access`, `User.Read`, and `Mail.ReadWrite.Shared`, and "Allow
public client flows" enabled. Keep `offline_access` in any `scopes` override:
without it Entra issues no refresh token and `bootstrap` fails rather than
reporting a success you cannot store.

Delegated, not application: every call runs as the signed-in user, so the model
can only reach a mailbox that user already holds **Full Access** to in Exchange.
An app-only `Mail.ReadWrite` would instead reach every mailbox in the tenant.

## The mailbox address

Set `mailbox` to the shared mailbox's **primary SMTP address**. A shared
mailbox's sign-in name (UPN) is often different —
`support-mbx@corp.example.com` versus `Support@example.com` — and Graph
rejects the UPN with `ErrorInvalidUser`. The model says so when it happens.

## Setup

```bash
# Each command prompts for its value, so nothing lands in shell history.
swamp vault put my-vault mailboxTenantId      # the tenant GUID
swamp vault put my-vault mailboxClientId      # the app registration's client ID
swamp vault put my-vault mailboxRefreshToken  # any placeholder; bootstrap replaces it

swamp model create @twonines/outlook-shared-mailbox support-mailbox
# then set globalArguments in the model definition:
#   tenantId:     ${{ vault.get(my-vault, mailboxTenantId) }}
#   clientId:     ${{ vault.get(my-vault, mailboxClientId) }}
#   refreshToken: ${{ vault.get(my-vault, mailboxRefreshToken) }}
#   mailbox:      Support@example.com

swamp model method run support-mailbox bootstrap
# Follow the device code prompt. swamp vaults the issued refreshToken itself,
# under a key ending in -bootstrap-bootstrap-main-refreshToken:
swamp vault list-keys my-vault
# Point refreshToken at that key. Later runs rotate the token on their own
# (bootstrap/refresh_token), so this is a one-time step.
```

## Usage

```bash
# What folders are there, and what are their paths?
swamp model method run support-mailbox list_folders

# Find a message
swamp model method run support-mailbox find_messages \
  --input query="printer" --input folder=Inbox

# Preview filing everything matching a search out of the Inbox
cat > move.json <<'EOF'
{
  "destination": "Inbox/Tickets/Facilities",
  "query": "printer",
  "folder": "Inbox"
}
EOF
swamp model method run support-mailbox move_messages --input-file move.json

# Then do it: same selection, dryRun false
cat > move.json <<'EOF'
{
  "destination": "Inbox/Tickets/Facilities",
  "query": "printer",
  "folder": "Inbox",
  "dryRun": false
}
EOF
swamp model method run support-mailbox move_messages --input-file move.json

# What moved?
swamp data query 'modelName == "support-mailbox" && name == "move"' --select content
```

## Selecting what to move

`move_messages` takes `messageIds`, a `query`, or both, merged and deduped:

- **`messageIds`** are taken as given, from any folder.
- **`query`** is Graph `$search` text. With `folder`, only matches in that
  folder are taken. Without it, matches in **Sent Items, Drafts, Deleted Items
  and Outbox** are dropped: those are the mailbox's own copies, not mail waiting
  to be filed. Name one of them as `folder` to override that.
- **`wholeConversation`** widens the selection to the rest of each selected
  message's thread, with the same own-copy folders left out.

Safety stops:

- `dryRun` defaults to `true`. A preview writes the same `moves` record with
  each message's status set to `would-move`.
- `maxMessages` (default 20) refuses a selection larger than the cap rather than
  moving part of it.
- The destination is resolved before anything moves. A folder name that matches
  nothing, or matches more than one folder, fails with the candidates instead of
  guessing.
- A message already in the destination is reported as `skipped`.

Graph gives a moved message a **new id**; `newId` in each result carries it.

## Folder paths

`list_folders` walks the tree from the mailbox root (default depth 6) and
reports each folder's full path. `find_messages` and `move_messages` accept a
full path, matched case-insensitively with `/`, `>` or `\` as separators, or a
bare folder name when it is unique in the mailbox. `truncated` on the `folders`
record says when `maxDepth` stopped the walk with child folders still unread.

## Token lifetime

An Entra refresh token expires 90 days after it was issued, not after its last
use. Every method therefore keeps the rotated token Entra returns in a
`bootstrap/refresh_token` record and uses it on the next run, with the
definition's `refreshToken` as the seed and fallback. A model that runs at least
once every 90 days never needs another `bootstrap`; one that sits idle longer
fails at token refresh with `invalid_grant` and asks for one.

## Data

| Resource    | Instance        | Lifetime | Contents                                  |
| ----------- | --------------- | -------- | ----------------------------------------- |
| `bootstrap` | `main`          | infinite | Sign-in result; the token the vault holds |
| `bootstrap` | `refresh_token` | infinite | The rotated token later runs read         |
| `folders`   | `folders`       | 1h       | Folder tree with paths, ids, counts       |
| `messages`  | `messages`      | 1h       | Search hits with ids and folder paths     |
| `moves`     | `move`          | infinite | Each move or preview, message by message  |

## License

MIT — see [LICENSE.md](LICENSE.md). The portions of `auth.ts` and
`graph.ts` derived from `@webframp/microsoft/teams` remain under the Apache
License 2.0, as noted in those files.
