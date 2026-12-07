# Optional native Outlook reader

The `native-outlook` provider reads enterprise mail using the signed-in Windows
account and an optional Windows module. The module also exposes a bounded
default-calendar read to explicitly integrated application consumers. It does not require a new Graph app
registration. This is an **experimental, explicitly enabled provider** using the
private OWA protocol; availability depends on the Windows account and tenant.
Existing Graph and classic-Outlook COM configurations remain unchanged.

The Node and .NET NativeAOT CLIs use the same module and account format. WAM,
Windows SDK and OWA implementation code live in `src\native-outlook`, not in the
portable CLI. The module is an on-demand child process, not a server or a
dynamically loaded assembly: NativeAOT cannot load arbitrary managed plugins.
Omitting the module does not prevent normal Graph/COM use.

## Install and enable

Prerequisites: Windows with the intended organizational account signed in through
Windows/New Outlook, a usable native Outlook broker context, and .NET 10 for the
framework-dependent module. The module never opens an interactive sign-in window.
It is a user-session component, not a Linux container or unattended service account.

From the repository root:

```powershell
dotnet publish src\native-outlook\Microsoft.M365Tool.Native.Outlook.csproj `
    -c Release -r win-x64 --self-contained false -o publish\native-outlook

$module = (Resolve-Path .\publish\native-outlook\outlook-native.dll).Path
node .\bin\outlook-cli.js account add-native work-native `
    --module $module --use-broker-default
```

Keep the **entire publish directory**, including the runtime configuration,
contracts and Windows SDK/WinRT dependencies. Copying only the DLL is insufficient.
Alternatively publish with `--self-contained true` and configure the resulting
absolute `outlook-native.exe` path. Use the appropriate Windows RID for the host.
An explicitly configured module is executable code; only configure a trusted build.

`--use-broker-default` is an explicit choice **only during registration**. To select
an exact catalog account instead, replace it with:

```powershell
--native-account user@example.com
```

Exactly one selector is required. Registration records the full tenant/object ID,
host-local account locator and routing identity. Subsequent reads validate the
saved identity and do not silently switch to a new broker default.

Registration refuses to overwrite an existing alias. Existing default accounts
and other configuration fields are preserved. If this is the first configured
default, it becomes the default using the existing account-registry convention.
Use `--account work-native` explicitly in scripts.

After registering once, either runtime can use the account:

```powershell
node .\bin\outlook-cli.js mail inbox --account work-native --top 10 --json
.\publish\win-x64\outlook-cli.exe mail inbox --account work-native --top 10 --json
```

The second command requires the separately published NativeAOT CLI. Its default
build does not build/install the optional Windows module.

## Supported commands

| Command | Native behavior |
| --- | --- |
| `account add-native <alias>` | Bind an explicitly selected Windows account; no mailbox request |
| `account list/rename/remove/set-default` | Existing local account management; no Windows sign-out |
| `auth status`, `auth login` | Check bound silent Windows authentication; no Graph login or interactive fallback |
| `mail inbox` | Bounded folder listing, `--top` 1-100, `--skip`, `--unread`, native-scoped `--page next/prev` |
| `mail inbox --folder SentItems` | Sent-time ordering with explicitly projected sent timestamps |
| `mail inbox --folder <native-folder-id>` | List a folder returned by `mail folders`; Sent Items is recognized by identity and uses sent time, other folders use received time |
| `mail read <id>` | HTML body by default; `--plain` requests text. Existing output/body/short-ID options remain available |
| `mail folders` | Bounded deep enumeration, up to 1000 folders; fails explicitly rather than returning an unmarked partial list |
| `mail drafts` | List existing drafts only; does not create or alter them |
| `mail attachments <id>` / `mail read <id> --attachments` | Attachment metadata, not content downloads |

Examples:

```powershell
node .\bin\outlook-cli.js mail folders --account work-native --json
node .\bin\outlook-cli.js mail inbox --account work-native --unread --top 10
node .\bin\outlook-cli.js mail read 1 --account work-native --plain
node .\bin\outlook-cli.js mail inbox --account work-native --folder SentItems --top 10
node .\bin\outlook-cli.js mail inbox --account work-native --folder SentItems --page next
node .\bin\outlook-cli.js auth status --account work-native --json
```

Repeat the folder/unread options when using `--page`; native pagination state is
scoped to the bound tenant/user, folder and unread filter. It cannot consume a
Graph cursor or another native query's state. The saved page size is reused when
`--top` is omitted. Concurrent mailbox changes do not have snapshot guarantees;
repeat a bounded list if items move or arrive while paging.

Message lists explicitly request To/Cc/ReplyTo metadata before body enrichment.
The shared module maps both direct recipient mailboxes and wrapped From/Sender
mailboxes for Node and .NET callers. `recipientsAvailable` indicates whether a
recipient array was supplied; absence is not evidence that a message was not
addressed to an alias. ReplyTo and From are distinct from To/Cc. Subject/display
names alone must not be used to resolve a distribution-list SMTP address.
When FindItem omits recipient arrays, the module fetches metadata-only GetItem
batches of at most 25 within the same authenticated process (up to four batches
per 100-item page). These requests do not fetch bodies or change read state.

The optional protocol also advertises `supportsStdioLines` in status responses.
Contracts package `0.1.0-preview.2` provides `NativeModuleSession` for sequential
`--stdio-lines` requests. A session is bound to its first saved account, cannot
register or switch accounts, is limited to 256 operations and ten minutes, and
retains the existing per-request size/time/network limits. Cancelling a caller's
`InvokeAsync` token only stops that caller's wait: the in-flight frame completes
and its response is discarded, so the warm process is reused. Only a protocol,
I/O or per-request timeout failure (or disposal) terminates the child process; a
well-formed module error response does not. Dispose the session
to terminate its owned child process. Legacy `--stdio` callers in both Node and
.NET remain compatible; no tokens are returned by either transport.

Full IDs begin with `native-v1.` and include source kind and account scope.
They are opaque to callers, not Graph IDs or immutable IDs across mailbox moves.
They prevent accidental cross-account/type reuse; they are not signatures or
authorization grants. Source authorization remains with Windows/Exchange.

## Deliberate limitations

Server-side search, delegated/shared mailboxes (`--as`), individual attachment
downloads, direct CLI calendar commands, contacts, drive and watch/change-feed
operations are not implemented for this provider. They fail without falling back
to Graph. The module-only calendar-window operation below is not a claim that
either direct Node/.NET CLI implements native calendar commands.

The feasibility investigation established a full-MIME read route, but MIME
extraction/download is **not exposed by this initial module**. The first module
also does not add an attachment-presence CLI filter or persistent content index.

All native write operations are unavailable, including sending, creating drafts,
replying, forwarding, moving, flags, read-state changes and deletion.
Changing an account to `mode: full` does not enable them. Sending remains a future
writer capability; existing authorized Graph/COM behavior is not disabled.

Native `auth logout` does not revoke a shared Windows sign-in. It explains how to
remove the CLI binding instead:

```powershell
node .\bin\outlook-cli.js account remove work-native
```

Removing the binding does not sign out Windows/New Outlook, uninstall the module
or purge unrelated configuration/output files. Remove explicitly chosen saved
outputs separately if required; do not delete the entire configuration directory.

## Native token and operation policy

Choosing `account add-native` opts into `exchange-delegated-read-v1`, a policy
separate from Graph/MSAL validation:

- Fixed native Outlook client ID `5d661950-3475-41cd-a2c3-d671a3162bc1` and Exchange
  resource `https://outlook.office365.com`.
- Tokens come only from WAM, stay inside the module and are never accepted from
  callers or returned to the CLI.
- Consistency checks bind issuer, Exchange audience, client, tenant/object ID,
  lifetime and delegated mail scopes. App-only context is rejected.
- `Mail.ReadWrite.All` can occur as an Exchange delegated scope. Its spelling is
  not treated as proof of Graph application permission. Existing Graph validators
  remain unchanged and continue rejecting it in their own context.
- The underlying native token has broader privileges than this module. Read-only
  behavior is enforced by the closed typed operation set and fixed OWA builders,
  **not** by claiming that the broker issued a read-only token.
- No arbitrary URL, raw OWA action, token-export, caller-supplied mailbox or writer
  operation is exposed. Source IDs must match the configured account and kind.
- Token lifetime/account checks run before outbound requests. An HTTP 401 permits
  one silent reacquisition/retry; other failures surface without an unbounded retry.

The claims checks are not a JWT-signature validator for caller-supplied tokens.
The trust boundary is the Windows broker and the trusted installed module under
the current OS user. Shared/delegated mailbox isolation, sign-out/Conditional
Access cases and long-running unattended behavior need further qualification.
The module must not be wrapped in an unauthenticated remote service.

## Protocol and limits

`src\native-contracts` defines the portable generated-JSON protocol and .NET
subprocess client. Node uses the same wire contract. Each invocation accepts one
UTF-8 request on stdin with `--stdio`, returns one JSON envelope on stdout and
exits. It has no listening socket and does not receive tokens on command lines.

Protocol version 1 operations are `bind`, `status`, `listFolders`, `listMessages`,
`getMessage`, `listAttachments` and `listCalendarEvents`. Unknown request
members/operations are rejected.
Responses contain `protocol`, `ok`, and either `data` or an actionable `error`.
The helper's raw stderr is not copied into user-facing errors.

Messages returned with a body (`getMessage`, `getConversation`) carry
`sensitivityLabel: {id, name, isHighlyConfidential}` when Exchange reports an enabled
Microsoft Purview label, and `attachments` (the same metadata as `listAttachments`:
id, name, contentType, size, isInline) when the message has attachments. Both come
from the same `GetItem` call (the label from the `msip_labels` named property of the
InternetHeaders property set), so there is no extra round trip; messages without them
omit the keys. Only the label id, its display name and the derived flag are returned;
the raw header value never leaves the module. Labels stamped by some tenants carry no
display name (`name` is null), so consumers may map label ids to names. The flag is
true when an enabled label's name contains "Highly Confidential" (sublabels included).

Messages from `listMessages`, `getMessage` and `getConversation` also carry read-only
classification hints, requested in the same `FindItem` or `GetItem` (no extra round trip):
`categories` (the user's Outlook category names, trimmed, de-duplicated, at most 25),
`sensitivity` (`private`, `personal` or `confidential`), and `inferenceClassification`
(`focused` or `other`, the Focused Inbox verdict). `importance` is returned as before.
Each new key appears only when Exchange returned a meaningful value. No categories, Normal
sensitivity or an unclassified item leaves the key out. Exchange reports items outside the
Inbox as `focused`. Calendar events from `listCalendarEvents` carry `categories` and
`sensitivity` the same way. The module never writes categories, flags or classifications.

The portable .NET boundary can also be packed as
`OutlookCli.Native.Contracts` for application consumers. It does not contain WAM
or OWA implementations and does not replace the separately installed module.
Use pinned artifacts and an explicit package feed, not sibling project references.

Limits: 64 KiB request, 16 MiB module response, 8 MiB per OWA response, 24 HTTP
requests per invocation, 30 seconds per HTTP request, a 110-second module deadline
and a 120-second caller deadline. Cancellation/limit failures terminate the owned
helper. Native reads use fixed HTTPS origins with cookies/redirects disabled.

Requested mail data is returned to the CLI for normal output; the module has no
body/token logging or persistent content cache. Account bindings, source IDs and
pagination state are local configuration and should still be treated as private.

## Isolated profiles and validation

Both CLI runtimes honor `OUTLOOK_CLI_CONFIG_DIR` for account configuration, aliases,
token-cache paths, paging/short IDs, version metadata and local operational state.
The default remains `~\.outlook-cli`. Set the override **before launching** a CLI:

```powershell
$env:OUTLOOK_CLI_CONFIG_DIR = 'C:\LocalProfiles\outlook-native'
```

This is useful for independent consumers and read-only acceptance without changing
the normal profile. It is not a new Windows account or authorization boundary;
WAM still runs as the signed-in OS user. Clear the variable in the calling shell
to return to the default profile.

Offline checks:

```powershell
dotnet test test\native\OutlookNative.Tests.csproj
dotnet build src\dotnet\OutlookCli.csproj
npx vitest run test\unit\providers\native.test.js test\shared\native-module.test.js
```

The .NET tests build a synthetic protocol peer used by the shared CLI suite.
Publishing `publish\win-x64\outlook-cli.exe` additionally enables NativeAOT cases.
All these tests are offline; only separately invoked real-module commands use
Windows authentication and live mail. Live acceptance must stay read-only unless
specific write destinations/payloads are approved.

## Bounded own-calendar evidence (module protocol only)

Contracts package `OutlookCli.Native.Contracts` `0.1.0-preview.3` adds the optional
`startDateTime`, `endDateTime` and `maxItems` request fields. Older modules reject
the operation; check the module's `status.data.capabilities` before routing it.
The capability is available through both `--stdio` and `--stdio-lines`. Neither
direct Outlook CLI routes a native `calendar` command yet.

```json
{
  "protocol": 1,
  "operation": "listCalendarEvents",
  "account": {
    "accountId": "<saved account locator>",
    "tenantId": "<saved tenant GUID>",
    "objectId": "<saved user GUID>",
    "userName": "<saved routing identity>"
  },
  "startDateTime": "2026-11-16T00:00:00-08:00",
  "endDateTime": "2026-11-23T00:00:00-08:00",
  "maxItems": 100
}
```

All three bounds are required. Timestamps require ISO-8601 seconds and explicit
UTC/offset notation; the positive interval cannot exceed 168 hours, and maxItems
must be 1–100. Compute local reporting boundaries in the consumer, with the
correct offset at each boundary. No folder/calendar selector, other-user mailbox,
item ID, offset or continuation is accepted. Mail-only options are rejected.

The fixed OWA `FindItem` request uses `CalendarPageView` against the bound user's
distinguished `calendar` folder. Unlike an indexed mail listing, this expands
recurring meetings into `Occurrence` and `Exception` records. The module rejects
unexpanded masters, non-calendar items, duplicate IDs, out-of-window times and
malformed coverage. It requests details only for those returned IDs, using
`GetItem` batches of at most 25. Changed/missing IDs, times, types or change keys
fail the operation instead of returning a mixed partial report.

Successful `data` contains:

- `events`, ordered by UTC start and source ID. Each event has a `native-v1.`
  account-scoped **event-kind** `id`, `changeKey`, `subject`, UTC
  `startDateTime`/`endDateTime`, original `startTimeZone`/`endTimeZone` identifiers
  when supplied, `organizer`, `attendees`, and `attendeesAvailable`.
- Organizer and attendee addresses use `emailAddress: {name, address}`. Attendees
  additionally have `type` (`required`, `optional`, `resource`) and optional
  service `response`. Missing participant metadata is unknown, not proof of no
  invitees or attendance. An invitation or response does not prove participation.
- Nullable `isCancelled`, `isAllDay`, `isMeeting`; `type` (`singleInstance`,
  `occurrence`, `exception`); `isSeriesInstance`; optional `iCalUId` and `location`.
  `iCalUId` is the service UID, not a supported series-master lookup identifier.
  Retain occurrence source IDs and start times rather than collapsing a series.
- `bodyAvailable`, a plain-text `bodyPreview` of at most 2,000 characters,
  `bodyPreviewTruncated`, up to five `onlineMeetingUrls` extracted from recognized
  HTTPS Teams meeting paths, and an Outlook `webLink` when supplied. URLs are
  evidence only: they are not visited or independently verified.
- The normalized requested bounds, `calendar: "default"`, `hasMore`,
  `windowComplete`, `recurrenceExpanded`, optional `totalItemsInView` and
  `coverageNotes`.

`windowComplete` concerns the requested default-calendar view only, not all
meetings, all sources, full body text or a transactional snapshot. Deleted
occurrences and invitations not present in the calendar are not returned.
Cancellation flags are preserved when available; cancellations are not silently
filtered. Missing optional metadata remains null/explicitly unavailable.

CalendarView has no supported offset continuation here. If `hasMore` is true,
the bounded events are returned with `windowComplete: false`; split into smaller
windows and deduplicate event IDs. Items overlapping a boundary can appear in
both windows (an end exactly at the start boundary can be included by Exchange).
Never infer success from HTTP 200 without the validated event/coverage envelope.
This is supplemental **calendar evidence**, distinct from meeting mentions in mail
or chats; consumers must not claim the user attended an event just because it exists.

A read-only live qualification on 2026-11-20 used one explicitly bound work account
and a one-week local window: FindItem expanded recurring meetings into occurrence
and exception records with complete-window coverage. Single, occurrence and
exception detail reads preserved IDs, times and change keys. This is dated
evidence for that account/tenant, not a permission guarantee
for other accounts. The existing Exchange delegated-context consistency checks
and Graph validators are unchanged. No sends, drafts, meeting responses, read-state
updates, calendar writes, token exports or extra calendar scopes were introduced.
