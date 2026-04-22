using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Graph;

/// <summary>
/// OneDrive Graph API operations — list, upload, download, search files.
///
/// Uses the same GraphClient and authentication as mail/calendar/contacts.
/// Permissions: Files.Read (list/download), Files.ReadWrite (upload/create/share).
/// These scopes are OPT-IN — see MsalClientFactory.DriveScopes for WHY.
///
/// WHY INLINE UPLOAD LIMIT IS 4MB:
///   Microsoft Graph has a hard 4MB limit for PUT-based inline uploads. Files larger than
///   4MB require upload sessions (POST createUploadSession + chunked PUT). This CLI only
///   supports inline uploads because upload sessions add significant complexity (resumable
///   chunks, conflict handling) for a feature that's secondary to mail/calendar.
///
/// WHY PATH NORMALIZATION (Trim('/')):
///   OneDrive Graph API uses a colon syntax for paths: /root:/{path}:/children.
///   Leading/trailing slashes in user input would create malformed URLs like
///   /root://Documents/:/children. Trimming ensures consistent URL construction.
///
/// Graph API endpoints:
///   List files:    GET /me/drive/root/children  (or /root:/{path}:/children)
///   Upload small:  PUT /me/drive/root:/{path}:/content  (less than 4MB)
///   Download:      GET /me/drive/items/{id}/content
///   Create folder: POST /me/drive/root/children
///   Share link:    POST /me/drive/items/{id}/createLink
///   Search:        GET /me/drive/root/search(q='{query}')
/// </summary>
public static class DriveService
{
    private const string DriveItemFields = "id,name,size,lastModifiedDateTime,folder,file,webUrl";

    /// <summary>List files in a folder.</summary>
    /// <param name="client">Authenticated GraphClient.</param>
    /// <param name="folderPath">Path relative to drive root, or null/empty for root.</param>
    /// <param name="top">Max items to return (default 50).</param>
    public static async Task<JsonElement?> ListFilesAsync(GraphClient client, string? folderPath = null, int top = 50)
    {
        string path;
        if (string.IsNullOrEmpty(folderPath) || folderPath == "/")
        {
            path = $"{client.UserPath}/drive/root/children";
        }
        else
        {
            var normalized = folderPath.Trim('/');
            path = $"{client.UserPath}/drive/root:/{Uri.EscapeDataString(normalized)}:/children";
        }

        path += $"?$top={top}&$select={DriveItemFields}";
        return await client.GetAsync(path);
    }

    /// <summary>Upload a file (less than 4MB inline upload).</summary>
    /// <param name="client">Authenticated GraphClient.</param>
    /// <param name="remotePath">Destination path (e.g., "Documents/report.pdf").</param>
    /// <param name="content">File content as bytes.</param>
    /// <param name="contentType">MIME type (default: application/octet-stream).</param>
    public static async Task<JsonElement?> UploadFileAsync(
        GraphClient client, string remotePath, byte[] content, string? contentType = null)
    {
        var normalized = remotePath.Trim('/');
        var path = $"{client.UserPath}/drive/root:/{Uri.EscapeDataString(normalized)}:/content";
        return await client.PutBytesAsync(path, content, contentType ?? "application/octet-stream");
    }

    /// <summary>Download a file by item ID. Returns raw bytes.</summary>
    public static async Task<byte[]> DownloadFileAsync(GraphClient client, string itemId)
    {
        var path = $"{client.UserPath}/drive/items/{Uri.EscapeDataString(itemId)}/content";
        return await client.GetBytesAsync(path);
    }

    /// <summary>Get file metadata by item ID.</summary>
    public static async Task<JsonElement?> GetFileMetadataAsync(GraphClient client, string itemId)
    {
        var path = $"{client.UserPath}/drive/items/{Uri.EscapeDataString(itemId)}?$select={DriveItemFields}";
        return await client.GetAsync(path);
    }

    /// <summary>Create a folder in OneDrive.</summary>
    public static async Task<JsonElement?> CreateFolderAsync(
        GraphClient client, string name, string? parentPath = null)
    {
        string path;
        if (string.IsNullOrEmpty(parentPath) || parentPath == "/")
        {
            path = $"{client.UserPath}/drive/root/children";
        }
        else
        {
            var normalized = parentPath.Trim('/');
            path = $"{client.UserPath}/drive/root:/{Uri.EscapeDataString(normalized)}:/children";
        }

        var body = new System.Text.Json.Nodes.JsonObject
        {
            ["name"] = name,
            ["folder"] = new System.Text.Json.Nodes.JsonObject(),

            // WHY "rename" instead of "fail" or "replace": Creating a folder that already exists
            // should not fail (frustrating UX) or silently overwrite content (data loss risk).
            // "rename" appends a number suffix (e.g., "Reports 1") — safe and predictable.
            ["@microsoft.graph.conflictBehavior"] = "rename"
        };

        return await client.PostAsync(path, body.ToJsonString());
    }

    /// <summary>Create a sharing link for a file.</summary>
    /// <param name="linkType">"view" (read-only) or "edit" (read-write).</param>
    /// <param name="scope">"anonymous" or "organization".</param>
    public static async Task<JsonElement?> CreateShareLinkAsync(
        GraphClient client, string itemId, string linkType = "view", string scope = "organization")
    {
        var path = $"{client.UserPath}/drive/items/{Uri.EscapeDataString(itemId)}/createLink";
        var body = new System.Text.Json.Nodes.JsonObject
        {
            ["type"] = linkType,
            ["scope"] = scope
        };

        return await client.PostAsync(path, body.ToJsonString());
    }

    /// <summary>Search for files in OneDrive.</summary>
    public static async Task<JsonElement?> SearchFilesAsync(
        GraphClient client, string query, int top = 25)
    {
        var path = $"{client.UserPath}/drive/root/search(q='{Uri.EscapeDataString(query)}')?$top={top}&$select={DriveItemFields}";
        return await client.GetAsync(path);
    }

    /// <summary>Format file size in human-readable form.</summary>
    public static string FormatFileSize(long bytes)
    {
        if (bytes < 1024) return $"{bytes} B";
        if (bytes < 1024 * 1024) return $"{bytes / 1024.0:F1} KB";
        if (bytes < 1024 * 1024 * 1024) return $"{bytes / (1024.0 * 1024.0):F1} MB";
        return $"{bytes / (1024.0 * 1024.0 * 1024.0):F1} GB";
    }
}
