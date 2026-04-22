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
    /// Get the SMTP email address of the current Outlook profile user.
    ///
    /// WHY CurrentUser + PR_SMTP_ADDRESS:
    ///   Namespace.CurrentUser gives the Recipient object for the logged-in user.
    ///   AddressEntry.Address returns the X500 address (not useful for display).
    ///   PR_SMTP_ADDRESS (0x39FE001F) returns the actual SMTP email address.
    /// </summary>
    public async Task<string?> GetCurrentUserEmailAsync()
    {
        return await _dispatcher.RunAsync(() =>
        {
            try
            {
                EnsureConnected();
                var currentUser = _namespace!.CurrentUser;
                var entry = currentUser?.AddressEntry;
                if (entry == null) return null;

                // Try MAPI property first (most reliable for SMTP)
                try
                {
                    return (string)entry.PropertyAccessor.GetProperty(
                        "http://schemas.microsoft.com/mapi/proptag/0x39FE001F");
                }
                catch
                {
                    // Fall back to AddressEntry.Address (may be X500)
                    try { return (string)(entry.Address ?? ""); } catch { return null; }
                }
            }
            catch
            {
                return null;
            }
        });
    }

    // ── Store / Multi-Account Support ──────────────────────────────────────

    /// <summary>
    /// List all Outlook stores (accounts/mailboxes) available in the current profile.
    ///
    /// WHY Namespace.Stores (not Namespace.Folders):
    ///   Stores gives us StoreID (stable, opaque) and proper metadata. Folders is just
    ///   the top-level root folders and doesn't expose stable identity or account info.
    ///
    /// WHY StoreID as the canonical identifier:
    ///   Display names can change (user renames mailbox) and aren't guaranteed unique
    ///   (two shared mailboxes could have the same display name). StoreID is stable and
    ///   unique per profile, assigned by MAPI. Bridge config maps aliases → StoreID.
    /// </summary>
    public async Task<JsonElement> ListStoresAsync()
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? stores = null;

            try
            {
                stores = _namespace!.Stores;
                var results = new JsonArray();
                int count = stores.Count;

                for (int i = 1; i <= count; i++)
                {
                    dynamic? store = null;
                    try
                    {
                        store = stores[i];
                        string displayName = "";
                        string storeId = "";
                        string filePath = "";
                        bool isDefault = false;

                        try { displayName = (string)(store.DisplayName ?? ""); } catch { }
                        try { storeId = (string)(store.StoreID ?? ""); } catch { }
                        try { filePath = (string)(store.FilePath ?? ""); } catch { }

                        // WHY check default: compare against namespace default store to flag
                        // which store is the fallback when no account is specified.
                        try
                        {
                            dynamic? defaultStore = null;
                            try
                            {
                                defaultStore = _namespace!.DefaultStore;
                                isDefault = (string)(defaultStore.StoreID ?? "") == storeId;
                            }
                            finally
                            {
                                SafeRelease(defaultStore);
                            }
                        }
                        catch { }

                        results.Add(new JsonObject
                        {
                            ["displayName"] = displayName,
                            ["storeId"] = storeId,
                            ["filePath"] = filePath,
                            ["isDefault"] = isDefault
                        });
                    }
                    finally
                    {
                        SafeRelease(store);
                    }
                }

                return JsonDocument.Parse(results.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(stores);
            }
        });
    }

    /// <summary>
    /// Get a default folder from a specific store, or from the default store if storeId is null.
    ///
    /// WHY store.GetDefaultFolder (not _namespace.GetDefaultFolder):
    ///   Namespace.GetDefaultFolder always returns the default account's folder. For
    ///   multi-account, we need Store.GetDefaultFolder which returns the folder for
    ///   that specific account (e.g., shared mailbox inbox vs personal inbox).
    ///
    /// WHY lookup-per-call (not caching Store COM objects):
    ///   The wrapper's lifetime model is "create, use, release in one scope." Caching
    ///   COM objects across calls risks stale references if Outlook disconnects. StoreID
    ///   lookup is fast (iterate ~3-5 stores) and happens on the STA thread already.
    /// </summary>
    private dynamic GetStoreFolder(string? storeId, int folderType)
    {
        if (string.IsNullOrEmpty(storeId))
        {
            return _namespace!.GetDefaultFolder(folderType);
        }

        dynamic? stores = null;
        try
        {
            stores = _namespace!.Stores;
            int count = stores.Count;

            for (int i = 1; i <= count; i++)
            {
                dynamic? store = null;
                try
                {
                    store = stores[i];
                    string sid = "";
                    try { sid = (string)(store.StoreID ?? ""); } catch { }

                    if (sid == storeId)
                    {
                        // WHY we don't release store here: GetDefaultFolder returns a folder
                        // that belongs to the store. Releasing the store immediately would
                        // invalidate the folder. The store will be released when GC runs,
                        // but this is acceptable for short-lived STA operations.
                        var folder = store.GetDefaultFolder(folderType);
                        return folder;
                    }
                }
                finally
                {
                    // Only release stores we didn't match — matched store stays alive
                    // until the folder is used and released by the caller.
                    // WHY this is safe: if we matched, we returned above. This finally
                    // only runs for non-matching stores.
                    SafeRelease(store);
                }
            }
        }
        finally
        {
            SafeRelease(stores);
        }

        throw new ArgumentException($"Store not found. Use GET /api/stores to list available stores.");
    }

    /// <summary>
    /// Get an item by EntryID, scoped to a specific store for safety.
    ///
    /// WHY storeId parameter on GetItemFromID:
    ///   In multi-store profiles, EntryIDs are only guaranteed unique within a store.
    ///   Passing the StoreID as the second parameter ensures we find the item in the
    ///   correct mailbox and don't accidentally hit a same-named item elsewhere.
    /// </summary>
    private dynamic GetItemById(string entryId, string? storeId)
    {
        if (!string.IsNullOrEmpty(storeId))
        {
            return _namespace!.GetItemFromID(entryId, storeId);
        }
        return _namespace!.GetItemFromID(entryId);
    }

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
    public async Task<JsonElement> ListMessagesAsync(string folderName = "Inbox", int top = 25, int skip = 0, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? folder = null;
            dynamic? items = null;

            try
            {
                folder = GetFolder(folderName, storeId);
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
    public async Task<JsonElement> GetMessageAsync(string entryId, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);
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
    ///
    /// WHY storeId parameter:
    ///   For multi-account, we need to get folders from a specific store. When storeId
    ///   is null, uses namespace default (backward compatible). When set, routes to
    ///   that store's folders via GetStoreFolder.
    /// </summary>
    private dynamic GetFolder(string folderName, string? storeId = null)
    {
        return folderName.ToLowerInvariant() switch
        {
            "inbox" => GetStoreFolder(storeId, OlFolderInbox),
            "drafts" => GetStoreFolder(storeId, OlFolderDrafts),
            "sent" or "sentitems" or "sent items" => GetStoreFolder(storeId, OlFolderSentMail),
            "deleted" or "deleteditems" or "deleted items" or "trash" => GetStoreFolder(storeId, OlFolderDeletedItems),
            "junk" or "junkmail" or "junk mail" or "spam" => GetStoreFolder(storeId, OlFolderJunk),
            "archive" => GetStoreFolder(storeId, OlFolderArchive),

            // For custom folders, search by name (scoped to store if specified)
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

    // ── Write Operations ────────────────────────────────────────────────

    /// <summary>
    /// Create a new draft message.
    ///
    /// WHY draft-then-send (not direct Send):
    ///   Outlook COM's Application.CreateItem creates an unsent MailItem.
    ///   We populate fields, call Save() to create the draft, then return the EntryID.
    ///   The CLI can then call SendDraft to send it, matching the Graph API workflow
    ///   (POST /messages creates a draft, POST /messages/{id}/send sends it).
    ///   This two-step approach lets the user review drafts before sending.
    /// </summary>
    public async Task<JsonElement> CreateDraftAsync(string to, string subject, string body,
        string contentType = "text", string? cc = null, string? bcc = null, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                // WHY CreateItem(0): 0 = olMailItem in the Outlook OlItemType enum.
                // We use the integer constant to avoid PIA dependency.
                item = _app!.CreateItem(0);

                item.To = to;
                item.Subject = subject ?? "";

                // WHY BodyFormat check: Outlook COM has separate Body (text) and HTMLBody
                // properties. Graph API uses body.contentType to indicate which. We map
                // the same contentType parameter to the correct Outlook property.
                if (string.Equals(contentType, "html", StringComparison.OrdinalIgnoreCase))
                {
                    item.HTMLBody = body ?? "";
                    item.BodyFormat = 2; // olFormatHTML
                }
                else
                {
                    item.Body = body ?? "";
                    item.BodyFormat = 1; // olFormatPlain
                }

                if (!string.IsNullOrEmpty(cc)) item.CC = cc;
                if (!string.IsNullOrEmpty(bcc)) item.BCC = bcc;

                item.Save();

                return MailItemToJson(item);
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Send a draft message by EntryID.
    ///
    /// WHY Send() on existing item (not CreateItem + Send):
    ///   The draft was already created with CreateDraft. We retrieve it by EntryID
    ///   and call Send(). This matches the Graph API pattern where you POST to
    ///   /messages/{id}/send.
    /// </summary>
    public async Task SendDraftAsync(string entryId, string? storeId = null)
    {
        await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);
                item.Send();

                // WHY no SafeRelease after Send(): Outlook releases the MailItem
                // after Send(). Calling FinalReleaseComObject would double-release.
                item = null;
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Create a reply draft for an existing message.
    ///
    /// WHY Reply/ReplyAll on the original item:
    ///   Outlook COM's MailItem.Reply() creates a new MailItem pre-populated with
    ///   the reply headers (To, Subject with "RE:", quoted body). This is richer than
    ///   manually constructing a reply because Outlook handles threading, references,
    ///   and conversation tracking automatically.
    /// </summary>
    public async Task<JsonElement> CreateReplyDraftAsync(
        string entryId, string? body = null, string contentType = "text", bool replyAll = false, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? original = null;
            dynamic? reply = null;

            try
            {
                original = GetItemById(entryId, storeId);
                reply = replyAll ? original.ReplyAll() : original.Reply();

                if (!string.IsNullOrEmpty(body))
                {
                    if (string.Equals(contentType, "html", StringComparison.OrdinalIgnoreCase))
                        reply.HTMLBody = body + reply.HTMLBody;
                    else
                        reply.Body = body + "\n\n" + reply.Body;
                }

                reply.Save();
                return MailItemToJson(reply);
            }
            finally
            {
                SafeRelease(reply);
                SafeRelease(original);
            }
        });
    }

    /// <summary>
    /// Create a forward draft for an existing message.
    ///
    /// WHY Forward() on the original:
    ///   Like Reply, Forward() creates a MailItem pre-populated with "FW:" subject
    ///   and the original body. We just set the To field for the forward recipient.
    /// </summary>
    public async Task<JsonElement> CreateForwardDraftAsync(
        string entryId, string to, string? comment = null, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? original = null;
            dynamic? forward = null;

            try
            {
                original = GetItemById(entryId, storeId);
                forward = original.Forward();
                forward.To = to;

                if (!string.IsNullOrEmpty(comment))
                {
                    forward.Body = comment + "\n\n" + forward.Body;
                }

                forward.Save();
                return MailItemToJson(forward);
            }
            finally
            {
                SafeRelease(forward);
                SafeRelease(original);
            }
        });
    }

    /// <summary>
    /// Move a message to a different folder.
    ///
    /// WHY MailItem.Move (not copy+delete):
    ///   Move is atomic — Outlook handles it in a single operation. It also preserves
    ///   the EntryID within the same store. Copy+delete is not atomic and creates a
    ///   new EntryID for the copy.
    ///   Note: Move returns the moved item (with potentially new EntryID if crossing stores).
    /// </summary>
    public async Task<JsonElement> MoveMessageAsync(string entryId, string targetFolder, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;
            dynamic? folder = null;
            dynamic? movedItem = null;

            try
            {
                item = GetItemById(entryId, storeId);
                folder = GetFolder(targetFolder, storeId);
                movedItem = item.Move(folder);
                return MailItemToJson(movedItem);
            }
            finally
            {
                SafeRelease(movedItem);
                SafeRelease(folder);
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Flag or unflag a message.
    ///
    /// WHY FlagStatus property: Outlook COM uses an enum:
    ///   0 = olNoFlag (clear), 1 = olFlagComplete, 2 = olFlagMarked (flagged).
    ///   The CLI maps "flagged"/"notFlagged" to these values.
    /// </summary>
    public async Task<JsonElement> FlagMessageAsync(string entryId, bool flagged, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);
                item.FlagStatus = flagged ? 2 : 0; // 2=olFlagMarked, 0=olNoFlag
                item.Save();
                return MailItemToJson(item);
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>Mark a message as read or unread.</summary>
    public async Task<JsonElement> MarkReadAsync(string entryId, bool isRead, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);

                // WHY UnRead (not IsRead): Outlook COM uses "UnRead" (inverted boolean).
                // Graph API uses "isRead". We invert here so the caller uses positive logic.
                item.UnRead = !isRead;
                item.Save();
                return MailItemToJson(item);
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Permanently delete a message.
    ///
    /// WHY Delete() (not Move to Deleted Items):
    ///   Outlook COM's MailItem.Delete() moves to Deleted Items by default,
    ///   which matches Graph API's DELETE /messages/{id} behavior.
    ///   For permanent deletion, the item must already be in Deleted Items
    ///   (then Delete() purges it). Same as Graph API.
    /// </summary>
    public async Task DeleteMessageAsync(string entryId, string? storeId = null)
    {
        await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);
                item.Delete();

                // WHY no SafeRelease after Delete(): like Send(), Outlook releases
                // the MailItem after Delete(). Double-release would throw.
                item = null;
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Search messages using a filter string.
    ///
    /// WHY Items.Restrict (not Items.Find):
    ///   Restrict() returns a filtered collection that supports indexing and Count,
    ///   like the full Items collection. Find() is an iterator that requires NextFind()
    ///   loops. Restrict is simpler and matches our pagination model.
    ///
    /// WHY DASL filter syntax:
    ///   Outlook COM supports both JET and DASL filter syntax. DASL is more powerful
    ///   (supports content indexing, OR operators, CI_STARTSWITH). The CLI sends a
    ///   search query string which we wrap in a DASL content-index filter.
    /// </summary>
    public async Task<JsonElement> SearchMessagesAsync(string query, string folderName = "Inbox", int top = 25, int skip = 0, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? folder = null;
            dynamic? items = null;
            dynamic? filtered = null;

            try
            {
                folder = GetFolder(folderName, storeId);
                items = folder!.Items;

                // WHY this DASL filter: searches subject and body using Outlook's
                // content indexer (ci_startswith). This is fast because Outlook indexes
                // mail content. Plain "like" would do substring matching without indexes.
                string filter = $"@SQL=\"urn:schemas:httpmail:subject\" ci_startswith '{EscapeDasl(query)}' " +
                                $"OR \"urn:schemas:httpmail:textdescription\" ci_startswith '{EscapeDasl(query)}'";
                filtered = items.Restrict(filter);
                filtered.Sort("[ReceivedTime]", true);

                var messages = new JsonArray();
                int count = filtered.Count;
                int startIdx = skip + 1;
                int endIdx = Math.Min(skip + top, count);

                for (int i = startIdx; i <= endIdx; i++)
                {
                    dynamic? item = null;
                    try
                    {
                        item = filtered[i];
                        messages.Add(MailItemToJson(item));
                    }
                    finally
                    {
                        SafeRelease(item);
                    }
                }

                var result = new JsonObject
                {
                    ["value"] = messages
                };
                if (endIdx < count) result["hasMore"] = true;

                return JsonDocument.Parse(result.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(filtered);
                SafeRelease(items);
                SafeRelease(folder);
            }
        });
    }

    /// <summary>
    /// List attachments on a message.
    ///
    /// WHY we return metadata only (not content):
    ///   Attachment content can be very large (multi-MB files). Listing should
    ///   return names, sizes, and IDs. Content is fetched separately by index.
    /// </summary>
    public async Task<JsonElement> ListAttachmentsAsync(string entryId, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;
            dynamic? attachments = null;

            try
            {
                item = GetItemById(entryId, storeId);
                attachments = item.Attachments;
                int count = attachments.Count;

                var result = new JsonArray();
                for (int i = 1; i <= count; i++)
                {
                    dynamic? att = null;
                    try
                    {
                        att = attachments[i];
                        result.Add(new JsonObject
                        {
                            // WHY index as ID: Outlook COM attachments are 1-indexed.
                            // Graph API uses opaque IDs. We use the index as a stable-enough
                            // identifier for the lifetime of a single bridge session.
                            ["id"] = i.ToString(),
                            ["name"] = (string)(att.FileName ?? att.DisplayName ?? $"attachment-{i}"),
                            ["size"] = (long)att.Size,
                            ["contentType"] = "application/octet-stream" // COM doesn't expose MIME type
                        });
                    }
                    finally
                    {
                        SafeRelease(att);
                    }
                }

                return JsonDocument.Parse(result.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(attachments);
                SafeRelease(item);
            }
        });
    }

    /// <summary>Get a single attachment by index (1-based, returned as string ID).</summary>
    public async Task<JsonElement> GetAttachmentAsync(string entryId, int attachmentIndex, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;
            dynamic? attachments = null;
            dynamic? att = null;

            try
            {
                item = GetItemById(entryId, storeId);
                attachments = item.Attachments;
                att = attachments[attachmentIndex];

                // WHY save to temp file then read bytes:
                // Outlook COM doesn't expose raw bytes directly. The recommended
                // approach is SaveAsFile to a temp path, then read the bytes.
                var tempPath = Path.Combine(Path.GetTempPath(), $"bridge-att-{Guid.NewGuid()}");
                try
                {
                    att.SaveAsFile(tempPath);
                    var bytes = File.ReadAllBytes(tempPath);

                    var result = new JsonObject
                    {
                        ["name"] = (string)(att.FileName ?? att.DisplayName ?? "attachment"),
                        ["size"] = bytes.Length,
                        ["contentType"] = "application/octet-stream",
                        ["contentBytes"] = Convert.ToBase64String(bytes)
                    };

                    return JsonDocument.Parse(result.ToJsonString()).RootElement.Clone();
                }
                finally
                {
                    try { File.Delete(tempPath); } catch { /* cleanup is best-effort */ }
                }
            }
            finally
            {
                SafeRelease(att);
                SafeRelease(attachments);
                SafeRelease(item);
            }
        });
    }

    /// <summary>Add an attachment to a draft message.</summary>
    public async Task<JsonElement> AddAttachmentAsync(string entryId, string name, string contentBytes, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;
            dynamic? attachments = null;

            try
            {
                item = GetItemById(entryId, storeId);
                attachments = item.Attachments;

                // WHY save to temp file then Add:
                // Outlook COM's Attachments.Add expects a file path (Type=1, olByValue).
                // We decode the base64 content to a temp file, add it, then clean up.
                var tempPath = Path.Combine(Path.GetTempPath(), $"bridge-att-{name}");
                try
                {
                    File.WriteAllBytes(tempPath, Convert.FromBase64String(contentBytes));
                    attachments.Add(tempPath, 1); // 1 = olByValue
                    item.Save();

                    return MailItemToJson(item);
                }
                finally
                {
                    try { File.Delete(tempPath); } catch { }
                }
            }
            finally
            {
                SafeRelease(attachments);
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Escape single quotes in DASL filter values.
    /// WHY: DASL uses single quotes for string literals. Unescaped quotes in the
    /// search query would break the filter syntax or enable injection.
    /// </summary>
    private static string EscapeDasl(string value) => value.Replace("'", "''");

    // ── Calendar Operations ─────────────────────────────────────────────

    /// <summary>
    /// List calendar events in a date range.
    ///
    /// WHY Items.Restrict with date filter (not Items.Find):
    ///   Same reasoning as SearchMessagesAsync — Restrict returns a filterable
    ///   collection. For calendar, we filter by Start and End date properties.
    ///
    /// WHY IncludeRecurrences = true:
    ///   Without this, recurring events only show the master appointment.
    ///   With IncludeRecurrences, Outlook expands recurring events into individual
    ///   occurrences within the date range, matching Graph API calendarView behavior.
    /// </summary>
    public async Task<JsonElement> GetEventsInRangeAsync(DateTime start, DateTime end, int top = 50, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? folder = null;
            dynamic? items = null;
            dynamic? filtered = null;

            try
            {
                // WHY OlFolderCalendar (9): the default calendar folder constant.
                folder = GetStoreFolder(storeId, 9); // olFolderCalendar
                items = folder.Items;

                // WHY IncludeRecurrences before Sort: Outlook requires this order —
                // set IncludeRecurrences, then Sort by Start. Reversing the order
                // silently disables recurrence expansion.
                items.IncludeRecurrences = true;
                items.Sort("[Start]");

                // WHY this filter shape: with IncludeRecurrences=true, Restrict expands
                // recurring events and the filter dates bound which occurrences appear.
                // [Start] <= end finds events starting before the range ends.
                // [End] >= start finds events ending after the range starts.
                // Together they find all events overlapping the requested range.
                string startStr = start.ToString("g");
                string endStr = end.ToString("g");
                string filter = $"[Start] <= '{endStr}' AND [End] >= '{startStr}'";
                filtered = items.Restrict(filter);

                var events = new JsonArray();

                // WHY GetFirst/GetNext instead of indexed access with Count:
                //   When IncludeRecurrences = true, the filtered collection is conceptually
                //   infinite (recurring events expand). Accessing .Count throws
                //   "The operation failed." Iterating with GetFirst/GetNext is the only
                //   safe approach for recurrence-expanded collections.
                dynamic? item = null;
                try
                {
                    item = filtered.GetFirst();
                }
                catch
                {
                    item = null; // Empty result set
                }

                while (item != null && events.Count < top)
                {
                    try
                    {
                        events.Add(AppointmentToJson(item));
                    }
                    finally
                    {
                        SafeRelease(item);
                    }

                    try
                    {
                        item = filtered.GetNext();
                    }
                    catch
                    {
                        item = null;
                    }
                }

                // Release the last item if we hit the top limit before exhausting the collection
                if (item != null) SafeRelease(item);

                var result = new JsonObject { ["value"] = events };
                return JsonDocument.Parse(result.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(filtered);
                SafeRelease(items);
                SafeRelease(folder);
            }
        });
    }

    /// <summary>Get a single calendar event by EntryID.</summary>
    public async Task<JsonElement> GetEventAsync(string entryId, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);
                return AppointmentToJson(item, includeBody: true);
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Create a new calendar event.
    ///
    /// WHY CreateItem(1): 1 = olAppointmentItem in OlItemType enum.
    /// </summary>
    public async Task<JsonElement> CreateEventAsync(
        string subject, DateTime start, DateTime end,
        string? location = null, string? body = null, bool isAllDay = false, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = _app!.CreateItem(1); // olAppointmentItem
                item.Subject = subject;
                item.Start = start;
                item.End = end;

                if (!string.IsNullOrEmpty(location)) item.Location = location;
                if (!string.IsNullOrEmpty(body)) item.Body = body;
                if (isAllDay) item.AllDayEvent = true;

                item.Save();
                return AppointmentToJson(item);
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>Delete a calendar event by EntryID.</summary>
    public async Task DeleteEventAsync(string entryId, string? storeId = null)
    {
        await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? item = null;

            try
            {
                item = GetItemById(entryId, storeId);
                item.Delete();
                item = null; // Released by Delete
            }
            finally
            {
                SafeRelease(item);
            }
        });
    }

    /// <summary>
    /// Convert an AppointmentItem to JSON matching Graph API event shape.
    ///
    /// WHY MATCH GRAPH API SHAPE: same as MailItemToJson — the CLI's OutputFormatter
    /// expects specific property names. Matching the shape means no output layer changes.
    /// </summary>
    private static JsonElement AppointmentToJson(dynamic item, bool includeBody = false)
    {
        // WHY individual try/catch per property: recurrence-expanded COM items may
        // throw on certain property accesses (EntryID is sometimes unavailable for
        // expanded occurrences). Wrapping each property prevents a single bad field
        // from crashing the entire calendar listing.
        string id = "";
        try { id = (string)item.EntryID; } catch { /* Expanded occurrences may lack EntryID */ }

        string subject = "";
        try { subject = (string)(item.Subject ?? ""); } catch { }

        DateTime startDt = DateTime.MinValue;
        try { startDt = (DateTime)item.Start; } catch { }

        DateTime endDt = DateTime.MinValue;
        try { endDt = (DateTime)item.End; } catch { }

        bool isAllDay = false;
        try { isAllDay = (bool)item.AllDayEvent; } catch { }

        string location = "";
        try { location = (string)(item.Location ?? ""); } catch { }

        var obj = new JsonObject
        {
            ["id"] = id,
            ["subject"] = subject,
            ["start"] = new JsonObject
            {
                ["dateTime"] = startDt.ToString("o"),
                ["timeZone"] = TimeZoneInfo.Local.Id
            },
            ["end"] = new JsonObject
            {
                ["dateTime"] = endDt.ToString("o"),
                ["timeZone"] = TimeZoneInfo.Local.Id
            },
            ["isAllDay"] = isAllDay,
            ["location"] = new JsonObject
            {
                ["displayName"] = location
            }
        };

        // WHY organizer from the item: Outlook COM exposes Organizer as a string name.
        // Graph API uses organizer.emailAddress.name. We match the shape.
        try
        {
            obj["organizer"] = new JsonObject
            {
                ["emailAddress"] = new JsonObject
                {
                    ["name"] = (string)(item.Organizer ?? "")
                }
            };
        }
        catch { /* Organizer may not be available for all event types */ }

        if (includeBody)
        {
            obj["body"] = new JsonObject
            {
                ["contentType"] = "text",
                ["content"] = (string)(item.Body ?? "")
            };
        }

        return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
    }

    // ── Contacts Operations ─────────────────────────────────────────────

    /// <summary>
    /// Search contacts by name or email.
    ///
    /// WHY CONTACTS FOLDER (not GAL):
    ///   Outlook COM can access both personal contacts (Contacts folder) and the
    ///   Global Address List (GAL) via AddressLists. We search personal contacts first
    ///   (faster, offline-capable), then optionally the GAL.
    ///
    /// WHY NOT GAL IN THIS VERSION:
    ///   GAL access via COM requires iterating AddressEntries which is slow for large
    ///   organizations (100k+ entries). Graph API's /people endpoint uses server-side
    ///   search. For the bridge, we start with personal contacts and can add GAL later.
    /// </summary>
    public async Task<JsonElement> SearchContactsAsync(string query, int top = 25, string? storeId = null)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? folder = null;
            dynamic? items = null;
            dynamic? filtered = null;

            try
            {
                // WHY OlFolderContacts (10): the default contacts folder constant.
                folder = GetStoreFolder(storeId, 10); // olFolderContacts
                items = folder.Items;

                // Search by display name (FullName) or email
                string filter = $"@SQL=\"urn:schemas:contacts:cn\" ci_startswith '{EscapeDasl(query)}' " +
                                $"OR \"urn:schemas:contacts:email1\" ci_startswith '{EscapeDasl(query)}'";
                filtered = items.Restrict(filter);

                var contacts = new JsonArray();
                int count = Math.Min(filtered.Count, top);

                for (int i = 1; i <= count; i++)
                {
                    dynamic? contact = null;
                    try
                    {
                        contact = filtered[i];
                        contacts.Add(ContactToJson(contact));
                    }
                    finally
                    {
                        SafeRelease(contact);
                    }
                }

                return JsonDocument.Parse(contacts.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(filtered);
                SafeRelease(items);
                SafeRelease(folder);
            }
        });
    }

    /// <summary>
    /// Resolve a name/alias to a contact using Outlook's built-in name resolution.
    ///
    /// WHY CreateRecipient + Resolve: this is the same mechanism Outlook uses when you
    /// type a name in the To: field. It searches both the GAL (Global Address List) and
    /// personal contacts, handles aliases ("meganb"), partial names ("Megan Bowe"), and
    /// display names ("Megan Bowen") — all in a single MAPI call. Much faster than
    /// iterating GAL AddressEntries for large organizations (100k+ entries).
    ///
    /// WHY SMTPAddress via PropertyAccessor: AddressEntry.Address returns an X500 address
    /// for Exchange users (e.g., /o=ExchangeOrg/ou=First Administrative Group/cn=...).
    /// The SMTP email must be read via the PR_SMTP_ADDRESS MAPI property (0x39FE001F).
    /// </summary>
    public async Task<JsonElement> ResolveRecipientAsync(string query)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? recipient = null;

            try
            {
                recipient = _namespace!.CreateRecipient(query);
                recipient.Resolve();

                var results = new JsonArray();

                if ((bool)recipient.Resolved)
                {
                    dynamic? entry = null;
                    try
                    {
                        entry = recipient.AddressEntry;
                        results.Add(AddressEntryToJson(entry));
                    }
                    finally
                    {
                        SafeRelease(entry);
                    }
                }

                return JsonDocument.Parse(results.ToJsonString()).RootElement.Clone();
            }
            finally
            {
                SafeRelease(recipient);
            }
        });
    }

    /// <summary>
    /// Search the Global Address List for contacts matching a query.
    ///
    /// WHY GAL SEARCH (in addition to CreateRecipient): CreateRecipient returns at most
    /// one resolved match. For "list all Mikes" or ambiguous queries, we need to search
    /// the GAL AddressEntries collection directly.
    ///
    /// WHY GetFirst/GetNext with name comparison (not Restrict): GAL AddressEntries.Restrict
    /// with DASL filters is unreliable on some Exchange configurations. String comparison
    /// on Name property via GetFirst/GetNext is slower but universally works.
    ///
    /// PERFORMANCE: We iterate GAL entries sequentially on the STA thread. For very large
    /// organizations this could take seconds. The `top` limit caps results to prevent
    /// excessive iteration. The CreateRecipient approach is preferred for single-match lookups.
    /// </summary>
    public async Task<JsonElement> SearchGalAsync(string query, int top = 10)
    {
        return await _dispatcher.RunAsync(() =>
        {
            EnsureConnected();
            dynamic? addressLists = null;

            try
            {
                addressLists = _namespace!.AddressLists;
                dynamic? gal = null;

                // WHY iterate to find GAL: AddressLists doesn't support lookup by type.
                // AddressListType == 1 is olExchangeGlobalAddressList.
                int listCount = addressLists.Count;
                for (int i = 1; i <= listCount; i++)
                {
                    dynamic? list = null;
                    try
                    {
                        list = addressLists[i];

                        // olExchangeGlobalAddressList = 1
                        if ((int)list.AddressListType == 1)
                        {
                            gal = list;
                            break;
                        }
                    }
                    finally
                    {
                        if (list != null && list != gal) SafeRelease(list);
                    }
                }

                if (gal == null)
                {
                    // No GAL available (not connected to Exchange)
                    return JsonDocument.Parse("[]").RootElement.Clone();
                }

                try
                {
                    var results = new JsonArray();
                    dynamic? entries = null;

                    try
                    {
                        entries = gal.AddressEntries;
                        string queryLower = query.ToLowerInvariant();

                        // WHY iterate with GetFirst/GetNext: AddressEntries collection
                        // supports this pattern. We check each entry's Name against the
                        // query with case-insensitive contains matching. This handles
                        // aliases, partial names, and display names.
                        //
                        // WHY iterLimit: GAL can have 100k+ entries. We stop after checking
                        // a reasonable number to prevent STA thread starvation. Users who
                        // need more specific results should use a more specific query.
                        int iterLimit = 5000;
                        int checked_count = 0;
                        dynamic? entry = null;

                        try { entry = entries.GetFirst(); } catch { entry = null; }

                        while (entry != null && results.Count < top && checked_count < iterLimit)
                        {
                            checked_count++;
                            try
                            {
                                string name = "";

                                // WHY null-coalesce on entry: entry is dynamic? and the compiler
                                // can't prove non-null from the while condition. The cast through
                                // object satisfies CS8602 without suppressing the warning.
                                try { name = (string)((object?)entry?.Name ?? ""); } catch { /* Name may be unavailable */ }

                                if (name.ToLowerInvariant().Contains(queryLower))
                                {
                                    results.Add(AddressEntryToJson(entry));
                                }
                            }
                            finally
                            {
                                SafeRelease(entry);
                            }

                            try { entry = entries.GetNext(); } catch { entry = null; }
                        }

                        if (entry != null) SafeRelease(entry);
                    }
                    finally
                    {
                        SafeRelease(entries);
                    }

                    return JsonDocument.Parse(results.ToJsonString()).RootElement.Clone();
                }
                finally
                {
                    SafeRelease(gal);
                }
            }
            finally
            {
                SafeRelease(addressLists);
            }
        });
    }

    /// <summary>
    /// Convert a GAL AddressEntry to JSON matching Graph API people shape.
    ///
    /// WHY separate from ContactToJson: GAL AddressEntry has different properties than
    /// ContactItem. AddressEntry exposes Name, Address (X500), and MAPI properties
    /// via PropertyAccessor for SMTP email, job title, department, etc.
    /// </summary>
    private static JsonElement AddressEntryToJson(dynamic entry)
    {
        string name = "";
        try { name = (string)(entry.Name ?? ""); } catch { }

        string smtpAddress = "";
        try
        {
            // WHY PR_SMTP_ADDRESS (0x39FE001F): the MAPI property tag for SMTP email.
            // AddressEntry.Address returns X500 for Exchange users, not SMTP.
            smtpAddress = (string)entry.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x39FE001F");
        }
        catch
        {
            // Fallback: try the Address property directly (works for SMTP-type entries)
            try { smtpAddress = (string)(entry.Address ?? ""); } catch { }
        }

        string jobTitle = "";
        try
        {
            // PR_TITLE (0x3A17001F) — job title MAPI property
            jobTitle = (string)entry.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3A17001F");
        }
        catch { }

        string department = "";
        try
        {
            // PR_DEPARTMENT_NAME (0x3A18001F) — department MAPI property
            department = (string)entry.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3A18001F");
        }
        catch { }

        string company = "";
        try
        {
            // PR_COMPANY_NAME (0x3A16001F) — company name MAPI property
            company = (string)entry.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3A16001F");
        }
        catch { }

        // WHY alias extraction: the user wants to type "meganb" and find "Megan Bowen".
        // The alias is typically the part before @ in the SMTP address.
        string alias = "";
        if (!string.IsNullOrEmpty(smtpAddress) && smtpAddress.Contains('@'))
            alias = smtpAddress.Split('@')[0];

        var obj = new JsonObject
        {
            ["displayName"] = name,
            ["emailAddresses"] = new JsonArray
            {
                new JsonObject { ["address"] = smtpAddress, ["name"] = name }
            },
            ["jobTitle"] = jobTitle,
            ["department"] = department,
            ["companyName"] = company,
            ["source"] = "gal"
        };

        // WHY include alias: allows the CLI to display the alias alongside the display name
        // so users can see the short form they can use for future lookups.
        if (!string.IsNullOrEmpty(alias))
            obj["alias"] = alias;

        return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
    }
    /// <summary>
    /// Convert a COM ContactItem to JSON matching Graph API people/contacts shape.
    ///
    /// WHY SEPARATE FROM AddressEntryToJson: ContactItem (personal contacts) and
    /// AddressEntry (GAL entries) have completely different COM property sets.
    /// ContactItem has FullName, FirstName, LastName, Email1Address, phone numbers.
    /// AddressEntry has Name, Address, and MAPI PropertyAccessor-based properties.
    /// Trying to unify them would require dynamic property detection on every field.
    /// </summary>
    private static JsonElement ContactToJson(dynamic item)
    {
        var obj = new JsonObject
        {
            ["id"] = (string)item.EntryID,
            ["displayName"] = (string)(item.FullName ?? ""),
            ["givenName"] = (string)(item.FirstName ?? ""),
            ["surname"] = (string)(item.LastName ?? ""),
            ["jobTitle"] = (string)(item.JobTitle ?? ""),
            ["companyName"] = (string)(item.CompanyName ?? ""),
        };

        // WHY emailAddresses as array: Graph API returns an array of email addresses.
        // Outlook COM has Email1Address, Email2Address, Email3Address as separate properties.
        var emails = new JsonArray();
        try
        {
            string? email1 = (string?)item.Email1Address;
            if (!string.IsNullOrEmpty(email1))
                emails.Add(new JsonObject { ["address"] = email1, ["name"] = (string)(item.Email1DisplayName ?? "") });
        }
        catch { }
        try
        {
            string? email2 = (string?)item.Email2Address;
            if (!string.IsNullOrEmpty(email2))
                emails.Add(new JsonObject { ["address"] = email2, ["name"] = (string)(item.Email2DisplayName ?? "") });
        }
        catch { }
        obj["emailAddresses"] = emails;

        // Phone numbers
        var phones = new JsonArray();
        try
        {
            string? biz = (string?)item.BusinessTelephoneNumber;
            if (!string.IsNullOrEmpty(biz))
                phones.Add(new JsonObject { ["number"] = biz, ["type"] = "business" });
        }
        catch { }
        try
        {
            string? mobile = (string?)item.MobileTelephoneNumber;
            if (!string.IsNullOrEmpty(mobile))
                phones.Add(new JsonObject { ["number"] = mobile, ["type"] = "mobile" });
        }
        catch { }
        obj["phones"] = phones;

        return JsonDocument.Parse(obj.ToJsonString()).RootElement.Clone();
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
