using System.Text.Json;
using Microsoft.M365Tool.Cli.Graph;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// IMailProvider implementation backed by Microsoft Graph API.
///
/// WHY THIS CLASS (not just calling MailService directly):
///   MailService methods are static and take a GraphClient as their first parameter.
///   This wrapper holds the GraphClient instance and delegates to MailService, so
///   Program.cs can work with the IMailProvider interface without knowing the backend.
///   
///   When the CLI is configured with provider: "graph" (the default), ProviderFactory
///   creates this class. When configured with provider: "bridge", it creates
///   BridgeMailProvider instead. Program.cs calls the same interface methods either way.
/// </summary>
public class GraphMailProvider : IMailProvider
{
    private readonly GraphClient _client;

    public GraphMailProvider(GraphClient client)
    {
        _client = client;
    }

    // ── Listing & Search ──────────────────────────────────────────────

    public Task<(JsonElement? Messages, bool HasNextLink)> ListMessagesAsync(
        string folder = "Inbox", int top = 25, bool unreadOnly = false, int skip = 0)
        => MailService.ListMessagesAsync(_client, folder, top, unreadOnly, skip);

    public Task<JsonElement?> GetMessageAsync(string messageId, bool preferPlainText = false)
        => MailService.GetMessageAsync(_client, messageId, preferPlainText);

    public Task<(JsonElement? Messages, bool HasNextLink)> SearchMessagesAsync(
        string query, int top = 25, int skip = 0)
        => MailService.SearchMessagesAsync(_client, query, top, skip);

    public Task<JsonElement?> ListFoldersAsync()
        => MailService.ListFoldersAsync(_client);

    // ── Draft Operations ──────────────────────────────────────────────

    public Task<JsonElement?> CreateDraftAsync(string draftJson)
        => MailService.CreateDraftAsync(_client, draftJson);

    public Task<JsonElement?> CreateReplyDraftAsync(
        string messageId, string? body = null, string contentType = "Text", bool replyAll = false)
        => MailService.CreateReplyDraftAsync(_client, messageId, body, contentType, replyAll);

    public Task<JsonElement?> CreateForwardDraftAsync(
        string messageId, string to, string? comment = null)
        => MailService.CreateForwardDraftAsync(_client, messageId, to, comment);

    // ── Message Actions ───────────────────────────────────────────────

    public Task<JsonElement?> SendDraftAsync(string messageId)
        => MailService.SendDraftAsync(_client, messageId);

    public Task<JsonElement?> MoveMessageAsync(string messageId, string folderNameOrId)
        => MailService.MoveMessageAsync(_client, messageId, folderNameOrId);

    public Task<JsonElement?> FlagMessageAsync(string messageId, bool flagged)
        => MailService.FlagMessageAsync(_client, messageId, flagged);

    public Task<JsonElement?> MarkReadAsync(string messageId, bool isRead)
        => MailService.MarkReadAsync(_client, messageId, isRead);

    public Task DeleteMessageAsync(string messageId)
        => MailService.DeleteMessageAsync(_client, messageId);

    // ── Attachments ───────────────────────────────────────────────────

    public Task<JsonElement?> ListAttachmentsAsync(string messageId)
        => MailService.ListAttachmentsAsync(_client, messageId);

    public Task<JsonElement?> GetAttachmentAsync(string messageId, string attachmentId)
        => MailService.GetAttachmentAsync(_client, messageId, attachmentId);

    public Task<JsonElement?> AddAttachmentAsync(
        string messageId, string name, string contentType, string contentBytes)
        => MailService.AddAttachmentAsync(_client, messageId, name, contentType, contentBytes);
}
