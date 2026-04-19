/// <summary>
/// Mail Graph API wrappers.
///
/// Every method takes a <see cref="GraphClient"/> created by GraphClient.CreateGraphClient().
/// The client exposes <see cref="GraphClient.UserPath"/> which is either "/me" (own mailbox) or
/// "/users/{delegate-email}" (shared/delegate mailbox). This single property is
/// what enables delegate access — all URL construction just prepends UserPath.
///
/// DESIGN: CreateDraftAsync and SendDraftAsync are deliberately separate methods because
/// they require different permission scopes (Mail.ReadWrite vs Mail.Send). The
/// two-step draft-then-send flow lets the app request Mail.Send ONLY when the
/// user actually sends, keeping the default permission footprint minimal.
///
/// All methods use raw Graph REST API calls (not the Microsoft.Graph SDK) so the
/// OData query parameters are explicit and testable.
/// </summary>

using System.Text.Json;
using System.Text.Json.Nodes;

namespace Microsoft.M365Tool.Cli.Graph;

public static class MailService
{
    /// <summary>
    /// Default $select fields — keep this minimal to reduce payload size.
    ///
    /// WHY these specific fields:
    ///   - id: Required for all follow-up operations (read, move, flag, delete)
    ///   - subject, from, receivedDateTime: Core display fields for list view
    ///   - bodyPreview: 255-char snippet for --body-preview without fetching full body
    ///   - isRead, importance, flag: Status indicators shown in list formatting
    ///   - hasAttachments: Shown in list view (📎 indicator)
    ///
    /// WHY NOT include body: Full body content can be 100KB+ per message. For a list of 25
    /// messages, that's 2.5MB+ of unnecessary data transfer. Body is fetched only on detail view.
    ///
    /// MUST MATCH: The delta query in DeltaService.cs uses the same field list so that
    /// watch mode results have identical shape to inbox listing results.
    /// </summary>
    private const string MailFields =
        "id,subject,from,receivedDateTime,bodyPreview,isRead,importance,flag,hasAttachments";

    /// <summary>
    /// List messages in a folder.
    ///
    /// Graph endpoint: GET {userPath}/mailFolders/{folder}/messages
    /// Key OData params: $top, $select, $orderby, $filter (optional unread filter).
    /// Uses well-known folder names (Inbox, Drafts, etc.) which Graph resolves automatically.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="folder">Folder name (default: "Inbox").</param>
    /// <param name="top">Maximum number of messages to return (default: 25).</param>
    /// <param name="unreadOnly">If true, only return unread messages.</param>
    /// <param name="skip">Number of messages to skip for pagination.</param>
    public static async Task<(JsonElement? Messages, bool HasNextLink)> ListMessagesAsync(
        GraphClient client, string folder = "Inbox", int top = 25, bool unreadOnly = false, int skip = 0)
    {
        var orderby = Uri.EscapeDataString("receivedDateTime desc");
        var path = $"{client.UserPath}/mailFolders/{Uri.EscapeDataString(folder)}/messages" +
                   $"?$top={top}&$select={MailFields}&$orderby={orderby}";

        if (skip > 0)
        {
            path += $"&$skip={skip}";
        }

        if (unreadOnly)
        {
            // Append $filter — can coexist with $orderby on this endpoint
            path += "&$filter=isRead eq false";
        }

        var response = await client.GetAsync(path);
        var hasNext = HasNextLink(response);
        return (GetValue(response), hasNext);
    }

    /// <summary>
    /// Get a single message by ID.
    ///
    /// Graph endpoint: GET {userPath}/messages/{id}
    /// The Prefer header tells Graph to return the body as plain text instead of
    /// HTML — useful for CLI display. Without it, body.content is HTML.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="messageId">The message ID.</param>
    /// <param name="preferPlainText">If true, request plain text body format.</param>
    public static async Task<JsonElement?> GetMessageAsync(
        GraphClient client, string messageId, bool preferPlainText = false)
    {
        Dictionary<string, string>? headers = null;
        if (preferPlainText)
        {
            // outlook.body-content-type forces the body.content format; avoids
            // needing an HTML-to-text conversion on the client side.
            headers = new() { ["Prefer"] = "outlook.body-content-type=\"text\"" };
        }

        return await client.GetAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}", headers);
    }

    /// <summary>
    /// Search messages using Graph API $search.
    ///
    /// Graph endpoint: GET {userPath}/messages?$search="..."
    /// $search uses KQL (Keyword Query Language) — supports from:, subject:, etc.
    /// NOTE: $search and $orderby cannot be combined; Graph returns relevance-ranked results.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="query">KQL search query.</param>
    /// <param name="top">Maximum number of results (default: 25).</param>
    public static async Task<(JsonElement? Messages, bool HasNextLink)> SearchMessagesAsync(
        GraphClient client, string query, int top = 25, int skip = 0)
    {
        var path = $"{client.UserPath}/messages?$search=\"{Uri.EscapeDataString(query)}\"" +
                   $"&$top={top}&$select={MailFields}";
        if (skip > 0)
        {
            path += $"&$skip={skip}";
        }
        var response = await client.GetAsync(path);
        var hasNext = HasNextLink(response);
        return (GetValue(response), hasNext);
    }

    /// <summary>
    /// List mail folders.
    ///
    /// Graph endpoint: GET {userPath}/mailFolders
    /// $top=100 is a practical ceiling; most mailboxes have far fewer top-level folders.
    /// Does NOT recurse into child folders — call mailFolders/{id}/childFolders for that.
    /// </summary>
    public static async Task<JsonElement?> ListFoldersAsync(GraphClient client)
    {
        var response = await client.GetAsync($"{client.UserPath}/mailFolders?$top=100");
        return GetValue(response);
    }

    /// <summary>
    /// Create a draft message in the Drafts folder.
    ///
    /// Graph endpoint: POST {userPath}/messages
    /// POSTing to /messages (without /send) creates a draft. This only requires
    /// Mail.ReadWrite scope, NOT Mail.Send — keeping the permission footprint small
    /// until the user explicitly sends via SendDraftAsync().
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="draft">Pre-serialized JSON draft message body.</param>
    public static async Task<JsonElement?> CreateDraftAsync(GraphClient client, string draft)
    {
        return await client.PostAsync($"{client.UserPath}/messages", draft);
    }

    /// <summary>
    /// Create a reply draft for a message.
    ///
    /// Graph endpoint: POST {userPath}/messages/{id}/createReply (or createReplyAll)
    ///
    /// Two-step process:
    ///   1. POST createReply — Graph creates a new draft with headers pre-filled
    ///   2. PATCH the draft to set body text (Graph doesn't accept body in createReply)
    /// This two-step is required because the createReply endpoint ignores body content.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="messageId">ID of the message to reply to.</param>
    /// <param name="body">Optional reply body text.</param>
    /// <param name="contentType">Body content type: "Text" or "HTML".</param>
    /// <param name="replyAll">If true, reply to all recipients.</param>
    public static async Task<JsonElement?> CreateReplyDraftAsync(
        GraphClient client, string messageId, string? body = null,
        string contentType = "Text", bool replyAll = false)
    {
        var endpoint = replyAll
            ? $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/createReplyAll"
            : $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/createReply";

        // Step 1: Create the reply shell (recipients, subject "RE:" prefix pre-populated)
        var replyDraft = await client.PostAsync(endpoint, "{}");

        // Step 2: If a body was provided, patch the reply draft
        if (!string.IsNullOrEmpty(body) && replyDraft.HasValue)
        {
            var draftId = replyDraft.Value.GetProperty("id").GetString()!;
            var patch = new JsonObject
            {
                ["body"] = new JsonObject
                {
                    ["contentType"] = contentType,
                    ["content"] = body
                }
            };
            await client.PatchAsync(
                $"{client.UserPath}/messages/{Uri.EscapeDataString(draftId)}",
                patch.ToJsonString());
        }

        return replyDraft;
    }

    /// <summary>
    /// Create a forward draft for a message.
    ///
    /// Graph endpoint: POST {userPath}/messages/{id}/createForward
    ///
    /// Same two-step pattern as CreateReplyDraftAsync:
    ///   1. POST createForward — creates the draft with original message attached
    ///   2. PATCH — add toRecipients and optional comment (body)
    /// createForward doesn't accept recipients inline, so PATCH is mandatory.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="messageId">ID of the message to forward.</param>
    /// <param name="to">Comma-separated list of recipient email addresses.</param>
    /// <param name="comment">Optional comment to include in the forward.</param>
    public static async Task<JsonElement?> CreateForwardDraftAsync(
        GraphClient client, string messageId, string to, string? comment = null)
    {
        // Step 1: Create forward shell (original message content included)
        var forwardDraft = await client.PostAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/createForward",
            "{}");

        if (!forwardDraft.HasValue) return forwardDraft;

        // Step 2: Patch with recipients and optional comment
        var draftId = forwardDraft.Value.GetProperty("id").GetString()!;
        var toRecipients = new JsonArray();
        foreach (var addr in to.Split(','))
        {
            toRecipients.Add((JsonNode)new JsonObject
            {
                ["emailAddress"] = new JsonObject { ["address"] = addr.Trim() }
            });
        }

        var patch = new JsonObject { ["toRecipients"] = toRecipients };
        if (!string.IsNullOrEmpty(comment))
            patch["body"] = new JsonObject { ["contentType"] = "Text", ["content"] = comment };

        await client.PatchAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(draftId)}", patch.ToJsonString());

        return forwardDraft;
    }

    /// <summary>
    /// Move a message to a folder (by name or ID).
    ///
    /// Graph endpoint: POST {userPath}/messages/{id}/move
    /// The /move action requires a folder ID, not a name. For well-known folder
    /// names (Inbox, Drafts, etc.) we first resolve the name to its ID via a GET.
    /// If resolution fails, we pass the value through as-is — it may already be an ID.
    /// </summary>
    public static async Task<JsonElement?> MoveMessageAsync(
        GraphClient client, string messageId, string folderNameOrId)
    {
        var wellKnown = new[] { "Inbox", "Drafts", "SentItems", "DeletedItems", "Archive", "JunkEmail" };
        var destinationId = folderNameOrId;

        // Resolve well-known folder names to their IDs so the move action succeeds
        if (wellKnown.Contains(folderNameOrId))
        {
            try
            {
                var folder = await client.GetAsync($"{client.UserPath}/mailFolders/{folderNameOrId}");
                if (folder.HasValue)
                    destinationId = folder.Value.GetProperty("id").GetString() ?? folderNameOrId;
            }
            catch
            {
                // Fall through — maybe it's already an ID
            }
        }

        var moveBody = new JsonObject { ["destinationId"] = destinationId };
        return await client.PostAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/move",
            moveBody.ToJsonString());
    }

    /// <summary>
    /// Flag or unflag a message.
    ///
    /// Graph endpoint: PATCH {userPath}/messages/{id}
    /// Uses the flag.flagStatus property — Graph only supports 'flagged' and 'notFlagged'
    /// (there's also 'complete' but we don't expose it).
    /// </summary>
    public static async Task<JsonElement?> FlagMessageAsync(
        GraphClient client, string messageId, bool flagged)
    {
        var flagBody = new JsonObject
        {
            ["flag"] = new JsonObject { ["flagStatus"] = flagged ? "flagged" : "notFlagged" }
        };
        return await client.PatchAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}",
            flagBody.ToJsonString());
    }

    /// <summary>
    /// Mark a message as read or unread.
    ///
    /// Graph endpoint: PATCH {userPath}/messages/{id}
    /// </summary>
    public static async Task<JsonElement?> MarkReadAsync(
        GraphClient client, string messageId, bool isRead)
    {
        var readBody = new JsonObject { ["isRead"] = isRead };
        return await client.PatchAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}",
            readBody.ToJsonString());
    }

    /// <summary>
    /// Send an existing draft message.
    ///
    /// Graph endpoint: POST {userPath}/messages/{id}/send
    /// Requires Mail.Send (own mailbox) or Mail.Send.Shared (delegate mailbox).
    /// The body is null because /send takes no payload — it sends the draft as-is.
    /// This is intentionally separate from CreateDraftAsync so the app can operate with
    /// only Mail.ReadWrite until the user explicitly chooses to send.
    /// </summary>
    public static async Task<JsonElement?> SendDraftAsync(GraphClient client, string messageId)
    {
        return await client.PostAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/send", null);
    }

    /// <summary>
    /// Delete a message (soft-delete to Deleted Items).
    /// If the message is already in Deleted Items, it is permanently deleted.
    /// </summary>
    public static async Task DeleteMessageAsync(GraphClient client, string messageId)
    {
        await client.DeleteAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}");
    }

    /// <summary>Extract the "value" property from a Graph API response, or return the whole response.</summary>
    private static JsonElement? GetValue(JsonElement? response)
    {
        if (response?.ValueKind == JsonValueKind.Object &&
            response.Value.TryGetProperty("value", out var value))
            return value;
        return response;
    }

    private static bool HasNextLink(JsonElement? response)
    {
        return response?.ValueKind == JsonValueKind.Object &&
               response.Value.TryGetProperty("@odata.nextLink", out _);
    }

    /// <summary>
    /// Replace the body with bodyPreview for --body-preview flag.
    /// Returns a modified JsonElement with body.content set to the preview text.
    /// </summary>
    public static JsonElement? ApplyBodyPreview(JsonElement message)
    {
        if (message.TryGetProperty("bodyPreview", out var preview))
        {
            var obj = JsonNode.Parse(message.GetRawText())?.AsObject();
            if (obj != null)
            {
                obj["body"] = new JsonObject
                {
                    ["contentType"] = "Text",
                    ["content"] = preview.GetString() ?? "",
                };
                return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
            }
        }
        return message;
    }

    /// <summary>
    /// Truncate body content to maxChars for --truncate flag.
    /// Appends a truncation notice if the body exceeds the limit.
    /// </summary>
    public static JsonElement? ApplyTruncate(JsonElement message, int maxChars)
    {
        if (message.TryGetProperty("body", out var body) &&
            body.TryGetProperty("content", out var content))
        {
            var text = content.GetString() ?? "";
            if (text.Length > maxChars)
            {
                var obj = JsonNode.Parse(message.GetRawText())?.AsObject();
                if (obj != null)
                {
                    var bodyObj = obj["body"]?.AsObject();
                    if (bodyObj != null)
                    {
                        bodyObj["content"] = text[..maxChars] +
                            $"\n\n... [truncated at {maxChars} chars, full body is {text.Length} chars]";
                    }
                    return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
                }
            }
        }
        return message;
    }

    // ─── Attachment operations ───────────────────────────────────────────

    /// <summary>Default $select fields for attachment metadata.</summary>
    private const string AttachmentFields = "id,name,contentType,size,isInline,lastModifiedDateTime";

    /// <summary>
    /// List attachments on a message.
    /// Returns metadata only (not content bytes) to keep payloads small.
    /// Use GetAttachmentAsync to download individual attachment content.
    /// </summary>
    public static async Task<JsonElement?> ListAttachmentsAsync(
        GraphClient client, string messageId)
    {
        var response = await client.GetAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/attachments?$select={AttachmentFields}");
        return GetValue(response);
    }

    /// <summary>
    /// Get a single attachment with content bytes.
    /// Returns the full attachment object including contentBytes (base64-encoded).
    /// </summary>
    public static async Task<JsonElement?> GetAttachmentAsync(
        GraphClient client, string messageId, string attachmentId)
    {
        return await client.GetAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/attachments/{Uri.EscapeDataString(attachmentId)}");
    }

    /// <summary>
    /// Add a file attachment to a draft message.
    /// Maximum size for inline attachments is 3MB. For larger files, use upload sessions.
    /// </summary>
    public static async Task<JsonElement?> AddAttachmentAsync(
        GraphClient client, string messageId, string name, string contentType, string contentBytes)
    {
        var body = new JsonObject
        {
            ["@odata.type"] = "#microsoft.graph.fileAttachment",
            ["name"] = name,
            ["contentType"] = contentType,
            ["contentBytes"] = contentBytes,
        };
        return await client.PostAsync(
            $"{client.UserPath}/messages/{Uri.EscapeDataString(messageId)}/attachments",
            body.ToJsonString());
    }
}
