# Lists record discussions

PostgreSQL and SQL Server implement the optional `IListRecordDiscussions`
interface. Cast the configured `IListEngine` to that interface to use it from
trusted server code. To expose the HTTP adapter, set
`options.EnableRecordDiscussions = true` in `AddCellBridgeLists`. The flag
defaults to `false` and controls HTTP access. The SDK works independently of
the flag. Discussions use Lists storage and authorization.

## Permissions and authors

The caller needs workspace admission and `Read` to see discussions. Starting
a thread, posting a reply, resolving, and reopening each require both `Read`
and `Write`. Built-in workspaces check membership and list grants.
Host-authorized workspaces check `UseLists` and the corresponding list actions.
Only a live list and live record expose their threads. Missing and unauthorized
targets both return HTTP 404. The routes use the standard Lists authentication,
request limits, deadline, and antiforgery rules. Only the configured integration
scheme can bypass antiforgery, with valid credentials and no cookie header.

The writer's `ListActor` supplies the author. A host may populate
`ListActor.DisplayName` from its authenticated user directory. The server
stores this name with the message and assigns the UTC timestamp. A message
returns `authorDisplayName: null` if the host omitted the name. The authorized
audit log keeps the actor's subject. Discussion responses omit the subject.
Request bodies cannot supply authors or timestamps.

## HTTP and SDK

The routes below are relative to
`/api/workspaces/{workspaceId}/lists/{listId}/records/{recordId}`.

| Request | SDK method | Result |
| --- | --- | --- |
| `GET /discussions` | `GetRecordDiscussionsAsync` | Current `recordRevision` and all `threads`. Each thread has `state` and `messages` in posting order. |
| `POST /discussions` | `StartRecordDiscussionAsync` | HTTP 201 and a thread state with `id`, `anchorRevision`, `version`, and `resolved`. |
| `POST /discussions/{threadId}/replies` | `ReplyToRecordDiscussionAsync` | HTTP 201 and the updated thread state. |
| `PATCH /discussions/{threadId}` | `SetRecordDiscussionResolutionAsync` | HTTP 200 and the updated thread state. |

Start a thread against the exact revision the caller read.

```json
{
  "threadId": "26d6979c-c84f-4b13-88be-4763858773c4",
  "expectedRecordRevision": 7,
  "text": "Can we confirm this address?"
}
```

The root message has the same ID as the thread, and the thread starts at
version 1. Reply using the current thread version and a new message ID.

```json
{
  "messageId": "5bec02df-6ba7-4e1b-af8d-302dacc7cd3f",
  "expectedVersion": 1,
  "text": "I confirmed it this morning."
}
```

Resolve the thread with `{"expectedVersion":2,"resolved":true}`. Reopen it
with `{"expectedVersion":3,"resolved":false}`. A resolved thread must be
reopened before it accepts replies. Every successful discussion write advances
the thread version. It leaves the record revision, values and modification
metadata intact. Later record edits preserve the original anchor revision.

Stale revisions, stale thread versions, reused IDs, and requests to set the
status it already has return HTTP 409. After a response is lost, reload the
discussion and look for the same thread or message ID before trying again.
Keep the ID across retries so a successful but unacknowledged write cannot be
duplicated. `threadId` is scoped to the record and `messageId` to the thread.

## Limits, recovery and feed

- A record can hold up to 16 threads, including resolved threads. Each thread
  can hold 16 messages, including its root. Reads return this bounded collection
  in one response.
- A message must contain non-whitespace plain text. The maximum is 2,048 UTF-16
  code units and 4,096 UTF-8 bytes. Tabs and line breaks are allowed. The optional
  author name is limited to 128 UTF-16 code units. Render both values as text.
- New threads and messages consume the configured logical workspace byte quota.
  Successful operations also consume ordinary audit quota. Count, byte and
  quota violations return HTTP 413. Invalid or overlength text returns HTTP 400.
- Record deletion and list archive hide threads without reclaiming their quota.
  A successful restore makes the history visible again. Anchors are revision
  numbers and do not extend the retention window of record history.
- The adapter offers append-only messages and a resolved status. Editing or
  deleting messages, mentions, attachments and notifications are outside its scope.

Each successful write commits its audit event with the discussion change. When
the [Lists change feed](list-changes.md) is in use, it publishes a `record.discussion`
invalidation identifying the record and its current revision. Reload discussions
on this event even when the record revision matches the last seen value.

## Upgrade and runtime grants

Apply migration `20261227120000_RecordDiscussions` before starting the updated
runtime. It adds empty discussion tables and preserves existing records and
history. PostgreSQL setup advances schema version 8 to 9 and refreshes the
runtime grants. SQL Server setup records the migration in its Lists EF history.
Use the Lists setup account to apply migrations. For a manually managed SQL
Server runtime account, add these permissions to the existing Lists grants.

```sql
GRANT SELECT, INSERT, UPDATE ON OBJECT::cellbridge_lists.record_discussions TO cellbridge_lists_runtime;
GRANT SELECT, INSERT ON OBJECT::cellbridge_lists.record_discussion_messages TO cellbridge_lists_runtime;
```

Both tables use workspace row-level security. The runtime can append messages
and update thread state. Table ownership and schema changes belong to setup.
