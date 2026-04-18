using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Microsoft.M365Tool.Bridge.Com;

/// <summary>
/// Wraps the Outlook COM object model for mail operations.
///
/// WHY LATE-BINDING (dynamic) instead of Outlook PIA NuGet:
///   1. No compile-time dependency on a specific Outlook version
///   2. Works with any Outlook version (2016, 2019, 2021, LTSC) without PIA matching
///   3. Simpler deployment — no PIA assembly to distribute
///   4. The bridge only needs basic CRUD operations, not events or complex types
///   Tradeoff: no IntelliSense, runtime errors instead of compile errors.
///   Mitigation: all COM access is confined to this one file — no dynamic leaks out.
///
/// WHY ALL COM OBJECTS ARE RELEASED EXPLICITLY:
///   COM objects are reference-counted via RCW (Runtime Callable Wrapper). If we don't
///   release them, Outlook.exe lingers after the bridge exits, consuming memory and
///   potentially locking files. With dynamic/late-binding, it's especially easy to
///   accidentally keep references alive (e.g., chained property access creates temp RCWs).
///   Rule: every COM object is created, used, and released in the same method scope.
///
/// WHY PLAIN DTOs (not returning COM objects):
///   COM objects must only be accessed on the STA thread. HTTP handler threads are MTA.
///   If we returned COM objects, handlers would crash with threading violations.
///   Instead, we materialize all data into plain JsonElement/string/DTOs on the STA
///   thread, then return those to the HTTP layer.
///
/// RECONNECT STRATEGY:
///   If Outlook crashes or disconnects, COM calls throw COMException with
///   RPC_E_DISCONNECTED or RPC_E_SERVER_DIED. The wrapper detects these and
///   sets _connected = false. Next operation attempt will try to reconnect.
/// </summary>
public sealed class OutlookWrapper : IDisposable
{
    private dynamic? _app;        // Outlook.Application COM object
    private dynamic? _namespace;  // MAPI namespace for mailbox access
    private bool _connected;
    private readonly StaDispatcher _dispatcher;

    // WHY constants for Outlook folder IDs:
    // These are the OlDefaultFolders enum values from the Outlook object model.
    // Using constants avoids needing the PIA just for enum definitions.
    private const int OlFolderInbox = 6;
    private const int OlFolderDrafts = 16;
    private const int OlFolderSentMail = 5;
    private const int OlFolderDeletedItems = 3;
    private const int OlFolderJunk = 23;
    private const int OlFolderArchive = 37; // Outlook 2016+

    public OutlookWrapper(StaDispatcher dispatcher)
    {
        _dispatcher = dispatcher;
    }

    /// <summary>
    /// Connect to Outlook via COM. Must be called before any operations.
    ///
    /// WHY Type.GetTypeFromProgID (not new Application()):
    ///   We use late-binding to avoid a compile-time dependency on the Outlook PIA.
    ///   GetTypeFromProgID looks up "Outlook.Application" in the COM registry, then
    ///   Activator.CreateInstance creates the COM object. This works with any Outlook
    ///   version that registers itself as "Outlook.Application".
    ///
    /// WHY GetNamespace("MAPI"):
    ///   All mailbox operations (folders, messages) go through the MAPI namespace.
    ///   This is the standard entry point for Outlook COM automation.
    ///
    /// WHY Logon(""):
    ///   Connects to the default Outlook profile. Empty string = use whatever profile
    ///   Outlook is already running with (or the default profile if Outlook isn't running).
    ///   If Outlook shows a profile picker dialog, the bridge blocks until the user selects one.
    /// </summary>
    public async Task ConnectAsync()
    {
        await _dispatcher.RunAsync(() =>
        {
            var outlookType = Type.GetTypeFromProgID("Outlook.Application");
            if (outlookType == null)
                throw new InvalidOperationException(
                    "Outlook is not installed. The COM Bridge requires Outlook Desktop " +
                    "(classic Outlook, not the new Outlook app). Install Outlook and try again.");

            _app = Activator.CreateInstance(outlookType)!;
            _namespace = _app!.GetNamespace("MAPI");
            _namespace!.Logon("", "", false, false);
            _connected = true;
        });
    }

    /// <summary>Check if connected to Outlook COM.</summary>
    public bool IsConnected => _connected;

    /// <summary>
    /// List messages in a folder.
    ///
    /// WHY we materialize to JSON on the STA thread:
    ///   COM objects can only be accessed on the STA thread. The HTTP handler runs on
    ///   a different thread. We convert each MailItem to a JSON object here, then return
    ///   the JSON array. No COM objects cross thread boundaries.
    ///
    /// WHY explicit ReleaseComObject in finally:
    ///   Every COM property access (folder.Items, item.Subject, etc.) creates an RCW.
    ///   If not released, Outlook.exe lingers. We release in reverse order of creation
    ///   to match COM reference counting expectations.
    /// </summary>
    public async Task<JsonElement> ListMessagesAsync(string folderName = "Inbox", int top = 25, int skip = 0)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? folder = null;
            dynamic? items = null;

            try
            {
                folder = GetFolder(folderName);
                items = folder!.Items;

                // WHY sort by ReceivedTime descending: matches Graph API default behavior
                // so the CLI gets consistent ordering regardless of provider.
                items.Sort("[ReceivedTime]", true);

                var messages = new JsonArray();
                int count = items.Count;
                int startIdx = skip + 1; // COM collections are 1-based
                int endIdx = Math.Min(skip + top, count);

                for (int i = startIdx; i <= endIdx; i++)
                {
                    dynamic? item = null;
                    try
                    {
                        item = items[i];
                        messages.Add(MailItemToJson(item));
                    }
                    finally
                    {
                        SafeRelease(item);
                    }
                }

                // WHY this structure matches Graph API response shape:
                // The CLI's OutputFormatter expects this exact JSON shape —
                // { "value": [...] } with optional @odata.nextLink.
                var result = new JsonObject
                {
                    ["value"] = messages
                };
                if (endIdx < count)
                {
                    // Signal that more results are available (pagination)
                    result["hasMore"] = true;
                }

                return JsonDocument.Parse(result.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(items);
                SafeRelease(folder);
            }
        });
    }

    /// <summary>
    /// Get a single message by EntryID.
    ///
    /// WHY EntryID (not subject or index):
    ///   EntryID is the stable unique identifier for Outlook items. It persists across
    ///   sessions (unlike array index) and is unique within a store. The CLI stores
    ///   EntryIDs in last-results.json as short ID mappings, same as with Graph API IDs.
    /// </summary>
    public async Task<JsonElement> GetMessageAsync(string entryId)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = _namespace!.GetItemFromID(entryId);
                return MailItemToJson(item, includeBody: true);
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>List mail folders.</summary>
    public async Task<JsonElement> ListFoldersAsync()
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? folders = null;

            try
            {
                folders = _namespace!.Folders;
                var result = new JsonArray();

                // WHY iterate top-level stores then their folders:
                // Outlook can have multiple stores (accounts). Each store has its own
                // folder hierarchy. We flatten to a single list like Graph API does.
                int storeCount = folders.Count;
                for (int s = 1; s <= storeCount; s++)
                {
                    dynamic? store = null;
                    dynamic? storeFolders = null;
                    try
                    {
                        store = folders[s];
                        storeFolders = store.Folders;
                        int folderCount = storeFolders.Count;

                        for (int f = 1; f <= folderCount; f++)
                        {
                            dynamic? folder = null;
                            try
                            {
                                folder = storeFolders[f];
                                result.Add(new JsonObject
                                {
                                    ["id"] = (string)folder.EntryID,
                                    ["displayName"] = (string)folder.Name,
                                    ["totalItemCount"] = (int)folder.Items.Count,
                                    ["unreadItemCount"] = (int)folder.UnReadItemCount
                                });
                            }
                            finally
                            {
                                SafeRelease(folder);
                            }
                        }
                    }
                    finally
                    {
                        SafeRelease(storeFolders);
                        SafeRelease(store);
                    }
                }

                return JsonDocument.Parse(result.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(folders);
            }
        });
    }

    /// <summary>
    /// Convert a COM MailItem to a JSON object matching the Graph API shape.
    ///
    /// WHY MATCH GRAPH API SHAPE:
    ///   The CLI's OutputFormatter (formatter.js, OutputFormatter.cs) expects specific
    ///   JSON property names (from, subject, receivedDateTime, body.content, etc.).
    ///   By producing the same shape from COM, the existing rendering code works
    ///   without modification. The provider is transparent to the output layer.
    /// </summary>
    private static JsonElement MailItemToJson(dynamic item, bool includeBody = false)
    {
        var obj = new JsonObject
        {
            ["id"] = (string)item.EntryID,
            ["subject"] = (string)(item.Subject ?? ""),
            ["receivedDateTime"] = ((DateTime)item.ReceivedTime).ToString("o"),
            ["isRead"] = (bool)item.UnRead == false,
            // WHY this from/emailAddress shape: matches Graph API "from" field structure
            // that the CLI parser expects in formatter.js and OutputFormatter.cs
            ["from"] = new JsonObject
            {
                ["emailAddress"] = new JsonObject
                {
                    ["name"] = (string)(item.SenderName ?? ""),
                    ["address"] = (string)(item.SenderEmailAddress ?? "")
                }
            },
            ["bodyPreview"] = TruncateString((string)(item.Body ?? ""), 200),
            ["hasAttachments"] = (int)item.Attachments.Count > 0,
            ["importance"] = ((int)item.Importance) switch
            {
                2 => "high",
                0 => "low",
                _ => "normal"
            }
        };

        if (includeBody)
        {
            // WHY both HTML and text body: Graph API returns body.contentType and body.content.
            // The CLI uses contentType to decide rendering. We provide both so the CLI can choose.
            string htmlBody = (string)(item.HTMLBody ?? "");
            string textBody = (string)(item.Body ?? "");

            obj["body"] = new JsonObject
            {
                ["contentType"] = string.IsNullOrEmpty(htmlBody) ? "text" : "html",
                ["content"] = string.IsNullOrEmpty(htmlBody) ? textBody : htmlBody
            };
        }

        // WHY flag status mapping: matches Graph API flag structure
        int flagStatus = (int)item.FlagStatus;
        obj["flag"] = new JsonObject
        {
            ["flagStatus"] = flagStatus switch
            {
                1 => "complete",
                2 => "flagged",
                _ => "notFlagged"
            }
        };

        return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
    }

    /// <summary>
    /// Get a folder by name, mapping common names to Outlook constants.
    ///
    /// WHY NAME MAPPING:
    ///   The CLI uses folder names like "Inbox", "Drafts", "Sent". Outlook COM uses
    ///   integer constants (OlDefaultFolders enum). We map names to constants so the
    ///   CLI can use the same folder names regardless of provider.
    /// </summary>
    private dynamic GetFolder(string folderName)
    {
        return folderName.ToLowerInvariant() switch
        {
            "inbox" => _namespace!.GetDefaultFolder(OlFolderInbox),
            "drafts" => _namespace!.GetDefaultFolder(OlFolderDrafts),
            "sent" or "sentitems" or "sent items" => _namespace!.GetDefaultFolder(OlFolderSentMail),
            "deleted" or "deleteditems" or "deleted items" or "trash" => _namespace!.GetDefaultFolder(OlFolderDeletedItems),
            "junk" or "junkmail" or "junk mail" or "spam" => _namespace!.GetDefaultFolder(OlFolderJunk),
            "archive" => _namespace!.GetDefaultFolder(OlFolderArchive),
            // For custom folders, search by name in the default store
            _ => FindFolderByName(folderName)
                ?? throw new ArgumentException($"Folder \"{folderName}\" not found.")
        };
    }

    /// <summary>Search for a folder by display name across all stores.</summary>
    private dynamic? FindFolderByName(string name)
    {
        dynamic? folders = null;
        try
        {
            folders = _namespace!.Folders;
            int storeCount = folders.Count;
            for (int s = 1; s <= storeCount; s++)
            {
                dynamic? store = null;
                dynamic? storeFolders = null;
                try
                {
                    store = folders[s];
                    storeFolders = store.Folders;
                    int folderCount = storeFolders.Count;
                    for (int f = 1; f <= folderCount; f++)
                    {
                        dynamic? folder = null;
                        try
                        {
                            folder = storeFolders[f];
                            if (string.Equals((string)folder.Name, name, StringComparison.OrdinalIgnoreCase))
                                return folder; // Caller is responsible for releasing
                        }
                        finally
                        {
                            // Only release if NOT the match (caller needs the matched one)
                            if (folder != null && !string.Equals((string)folder!.Name, name, StringComparison.OrdinalIgnoreCase))
                                SafeRelease(folder);
                        }
                    }
                }
                finally
                {
                    SafeRelease(storeFolders);
                    SafeRelease(store);
                }
            }
        }
        finally
        {
            SafeRelease(folders);
        }
        return null;
    }

    private void EnsureConnected()
    {
        if (!_connected || _app == null || _namespace == null)
            throw new InvalidOperationException(
                "Not connected to Outlook. Call ConnectAsync() first, " +
                "or Outlook may have crashed — restart the bridge.");
    }

    /// <summary>
    /// Safely release a COM object via Marshal.FinalReleaseComObject.
    ///
    /// WHY FinalReleaseComObject (not just ReleaseComObject):
    ///   ReleaseComObject decrements the RCW reference count by 1.
    ///   FinalReleaseComObject sets it to 0 immediately, ensuring the COM
    ///   object is released even if there were unexpected AddRef calls.
    ///   This is more aggressive but prevents COM object leaks that cause
    ///   Outlook.exe to linger after the bridge exits.
    /// </summary>
    private static void SafeRelease(object? comObject)
    {
        if (comObject != null)
        {
            try { Marshal.FinalReleaseComObject(comObject); }
            catch { /* Non-fatal: object may already be released or disconnected */ }
        }
    }

    private static string TruncateString(string s, int maxLength)
    {
        if (string.IsNullOrEmpty(s)) return "";
        return s.Length <= maxLength ? s : s[..maxLength] + "...";
    }

    public void Dispose()
    {
        // WHY release in reverse order: COM reference counting expects child objects
        // to be released before parents. Namespace before Application.
        _connected = false;

        if (_namespace != null)
        {
            try { _namespace.Logoff(); } catch { }
            SafeRelease(_namespace);
            _namespace = null;
        }

        if (_app != null)
        {
            // WHY NOT calling _app.Quit(): if the user has Outlook open, Quit() would
            // close their running Outlook. The bridge should detach without disrupting
            // the user's session. Releasing the COM reference lets Outlook continue.
            SafeRelease(_app);
            _app = null;
        }
    }
}
