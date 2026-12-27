# Desktop Office presence in browser editors

The Word, Excel and PowerPoint browser editors show other authorized browser
participants. A separate desktop editor count needs a trusted way to identify
which active leases came from desktop Office.

## What the lease records establish

CellBridge records an editor's authenticated owner, editing permission and
expiry in the document control state. Both native Office and the public .NET
client can create this record. The .NET client's eager writer joins through
the same coauthor operation and receives an active edit lease with the same
fields. The one-shot browser save uses a schema lock and does not join that
coauthor roster. Excluding browser locks still leaves native Office and
programmatic coauthors indistinguishable.

The editor record has no host-issued client kind or binding to the original
authentication session. The Office RTC ticket also lacks a desktop client
kind, and the .NET client can use the RTC session store. Request headers,
client IDs and editor metadata do not establish that a desktop application
holds a lease. An anonymous count from those records could include a
programmatic writer or misclassify another platform as desktop.

The retained traces contain `JoinCoauthoring` in both the fresh desktop Excel
case and the iPhone Word, Excel and PowerPoint case. That operation establishes
participation in coauthoring. The trace's client classification is separate
from the application lease and is unavailable to the browser presence reader.

## Evidence needed for a desktop count

A desktop projection needs host-verified desktop provenance bound to the
authenticated lease, document lifecycle and current authorization. An
authorized browser read could then reuse the existing control snapshot to
count distinct active desktop owners, excluding the viewer. The count would
need a bounded refresh cadence and would disappear if the host could no
longer verify it. Displaying names would also require a host-approved public
display label. The browser only needs the resulting count or public label.

`ProgrammaticEditLeaseDoesNotAppearInBrowserPresence` opens a real .NET client
session against the in-process host for each file format. It verifies the
active edit lease and checks the browser presence HTTP and WebSocket responses.
