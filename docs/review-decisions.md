# Browser suggestions and review decisions

The **Discuss** panel in the Word, Excel and PowerPoint browser editors works
with saved revisions. Select a Word paragraph, Excel range or PowerPoint slide
or object. Write the proposed edit, then choose **Propose change**. The proposal
has a discussion thread. Use **@Mention people**, assignments and replies the
same way as in other threads. Writers can accept or dismiss a pending proposal
on the current revision. A writer must apply an accepted edit and save it
separately. Accepting a proposal only records the writer's decision.

On the **Review** tab, a writer can request review of the current saved revision.
Choose an eligible reviewer to send a request to their **Inbox**, or leave the
request open to any eligible reviewer other than the requester. The named
reviewer or the first eligible reviewer on an open request can approve or
request changes. Each request records one decision. A writer can request another
review of the same revision, which supersedes the earlier request.

The panel shows pending requests, outcomes and who recorded them. After a later
save, decisions and pending items for earlier revisions are marked obsolete and
remain visible as history. Review approval is advisory. Writers can continue to
save from the browser or desktop. The workflow does not modify Office files or
enforce approval at save time.

## Permissions and storage

Writers can request review and decide suggestions. Current readers allowed
to post by `IEditorDiscussionReaderPolicy` can propose changes and respond to
eligible review requests. To enable these comment-only rights in WebDemo, grant
the collaborator read access and set `EditorDiscussions__AllowReadersToPost=true`.
The hosted editor checks current access again before publishing a change.

Suggestions are stored with their threads in the protected
`IEditorDiscussionStore` snapshot. Requests, decisions and inbox entries commit
through the same optimistic version check. Store implementations should
preserve `EditorDiscussionSnapshot.ReviewRequests` and
`EditorDiscussionThread.Suggestion` in addition to the discussion fields.
Existing threads and snapshots without these fields open as ordinary discussions.
The host retains up to 40 review requests per document lifetime. The existing
thread and notification limits also apply.

## API

Use the mounted `POST /api/{section}/{id}/discussions` endpoint with the editor's
`X-CellBridge-CSRF` token. Sections are `word`, `workbooks` and `slides`.
The `read` action returns the current `documentVersion`, the saved revision
number, the discussion `version`, eligible `reviewRecipients`, suggestions in
the threads and `reviewRequests`. Use the version and revision token from
that view when sending a review change.

| Action | Required fields besides `action`, `version` and `documentVersion` |
| --- | --- |
| `propose` | `anchor` and `text`, with optional `mentions` and `assignee` |
| `acceptSuggestion`, `dismissSuggestion` | `thread` |
| `requestReview` | Optional `assignee` from `reviewRecipients` |
| `approve`, `requestChanges` | `review` |

A conflict (`409`) means the discussion, review request or saved revision
changed. Refresh and check the new state before acting again. A request to an
ineligible recipient returns `422`. Reviews and suggestions on a prior
lifetime are inaccessible after deletion or replacement.
