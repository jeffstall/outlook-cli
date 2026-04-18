using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// Abstraction for mail operations — the core provider interface.
///
/// WHY AN INTERFACE (not direct static method calls):
///   The CLI currently only talks to Microsoft Graph API. But in enterprise environments,
///   Graph API access is blocked (requires Azure AD app registration + admin consent).
///   The COM Bridge alternative routes operations through Outlook Desktop's COM API instead.
///   
///   By abstracting mail operations behind an interface, Program.cs doesn't need to know
///   which backend is being used — it calls the same methods regardless of whether the
///   account is configured with provider: "graph" or provider: "bridge".
///
/// WHY JsonElement (not strongly-typed DTOs):
///   The CLI already works entirely with JsonElement throughout — parsing Graph API
///   responses as raw JSON, passing them to OutputFormatter for rendering. Using JsonElement
///   in the interface means both Graph and Bridge providers can return data without
///   mapping between incompatible DTO hierarchies. The rendering layer handles the JSON shape.
///
/// IMPLEMENTORS:
///   - GraphMailProvider: wraps existing MailService static methods (Graph API)
///   - BridgeMailProvider: HTTP client to outlook-bridge.exe (COM Bridge, future)
/// </summary>
public interface IMailProvider
{
    // ── Listing & Search ──────────────────────────────────────────────

    /// <summary>List messages in a folder with pagination.</summary>
    Task<(JsonElement? Messages, bool HasNextLink)> ListMessagesAsync(
        string folder = "Inbox", int top = 25, bool unreadOnly = false, int skip = 0);

    /// <summary>Get a single message by ID.</summary>
    Task<JsonElement?> GetMessageAsync(string messageId, bool preferPlainText = false);

    /// <summary>Search messages using KQL query syntax.</summary>
    Task<(JsonElement? Messages, bool HasNextLink)> SearchMessagesAsync(
        string query, int top = 25, int skip = 0);

    /// <summary>List mail folders (Inbox, Sent, Drafts, etc.).</summary>
    Task<JsonElement?> ListFoldersAsync();

    // ── Draft Operations ──────────────────────────────────────────────

    /// <summary>Create a new draft message.</summary>
    Task<JsonElement?> CreateDraftAsync(string draftJson);

    /// <summary>Create a reply draft for an existing message.</summary>
    Task<JsonElement?> CreateReplyDraftAsync(
        string messageId, string? body = null, string contentType = "Text", bool replyAll = false);

    /// <summary>Create a forward draft for an existing message.</summary>
    Task<JsonElement?> CreateForwardDraftAsync(
        string messageId, string to, string? comment = null);

    // ── Message Actions ───────────────────────────────────────────────

    /// <summary>Send a draft message.</summary>
    Task<JsonElement?> SendDraftAsync(string messageId);

    /// <summary>Move a message to a different folder.</summary>
    Task<JsonElement?> MoveMessageAsync(string messageId, string folderNameOrId);

    /// <summary>Flag or unflag a message.</summary>
    Task<JsonElement?> FlagMessageAsync(string messageId, bool flagged);

    /// <summary>Mark a message as read or unread.</summary>
    Task<JsonElement?> MarkReadAsync(string messageId, bool isRead);

    /// <summary>Permanently delete a message.</summary>
    Task DeleteMessageAsync(string messageId);

    // ── Attachments ───────────────────────────────────────────────────

    /// <summary>List attachments on a message.</summary>
    Task<JsonElement?> ListAttachmentsAsync(string messageId);

    /// <summary>Get a single attachment by ID.</summary>
    Task<JsonElement?> GetAttachmentAsync(string messageId, string attachmentId);

    /// <summary>Add an attachment to a draft message.</summary>
    Task<JsonElement?> AddAttachmentAsync(
        string messageId, string name, string contentType, string contentBytes);
}
