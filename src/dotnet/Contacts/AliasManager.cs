/// <summary>
/// Contact alias storage — local shortcut names for email addresses.
///
/// FILE-BASED STORAGE: Aliases are stored as a flat JSON object in
/// ~/.outlook-cli/aliases.json. The format is { "alias": "email@example.com" }.
/// This is intentionally simple — no database, no encryption, no sync.
/// The file is human-editable and can be version-controlled.
///
/// CASE-INSENSITIVITY: All alias names are lowercased on write AND on lookup.
/// This means "Fred", "fred", and "FRED" all map to the same alias. The "@"
/// character is forbidden in alias names so we can distinguish aliases from
/// raw email addresses — if input contains "@", it's treated as a literal email.
///
/// KEY DISTINCTION — ResolveAlias vs ResolveRecipients:
///   - ResolveAlias(value) — resolves a SINGLE token (alias name or email).
///     Used by --as, individual attendee values, etc.
///   - ResolveRecipients(csv) — resolves a COMMA-SEPARATED string, calling
///     ResolveAlias on each token. Used by --to, --cc, --bcc fields.
///
/// FILE FORMAT INTEROP: The aliases.json format is identical to the Node.js
/// implementation, so alias files are portable between implementations.
/// </summary>

using System.Text.Json;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli.Contacts;

public static class AliasManager
{
    private static readonly string ConfigDir = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".outlook-cli");
    private static readonly string AliasesFile = Path.Combine(ConfigDir, "aliases.json");

    /// <summary>
    /// Load aliases from disk. Returns empty dictionary on missing or corrupted file
    /// so the CLI gracefully degrades (no aliases configured yet).
    /// </summary>
    private static Dictionary<string, string> LoadAliases()
    {
        try
        {
            if (File.Exists(AliasesFile))
            {
                // WHY AtomicFileHelper.ReadAllTextSafe instead of File.ReadAllText:
                //   aliases.json can be written by `contacts alias set` while another CLI
                //   process reads it (e.g., resolving --to aliases). ReadAllTextSafe opens
                //   with FileShare.ReadWrite|Delete to avoid blocking concurrent atomic writers.
                //   See AtomicFileHelper.cs for the full rationale on Windows file locking.
                var json = AtomicFileHelper.ReadAllTextSafe(AliasesFile);
                return JsonSerializer.Deserialize(json, OutlookCliJsonContext.Default.DictionaryStringString)
                    ?? new Dictionary<string, string>();
            }
        }
        catch
        {
            // WHY swallow: Corrupted aliases.json (manual edit, partial write) shouldn't crash
            // the CLI. Starting fresh means aliases aren't resolved until re-added, which is
            // better than a hard failure that blocks all commands.
        }
        return new Dictionary<string, string>();
    }

    /// <summary>
    /// Save aliases to disk. Creates config dir if it doesn't exist.
    /// </summary>
    private static void SaveAliases(Dictionary<string, string> aliases)
    {
        Directory.CreateDirectory(ConfigDir);
        var json = JsonSerializer.Serialize(aliases, OutlookCliJsonContext.Default.DictionaryStringString);

        // WHY AtomicFileHelper: aliases.json is read during recipient resolution in every
        // mail send/draft command. Concurrent CLI processes must not see partial writes.
        // See AtomicFileHelper.cs for the temp-file-then-replace pattern details.
        AtomicFileHelper.WriteAllTextAtomic(AliasesFile, json);
    }

    /// <summary>
    /// Set an alias (add or update). Name is lowercased for case-insensitive lookup.
    /// The "@" check prevents confusion between alias names and email addresses.
    /// </summary>
    /// <returns>A tuple of (normalized name, email).</returns>
    /// <exception cref="ArgumentException">Thrown when name or email is missing, or name contains "@".</exception>
    public static (string Name, string Email) SetAlias(string name, string email)
    {
        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrWhiteSpace(email))
            throw new ArgumentException("Both alias name and email are required");

        var key = name.ToLowerInvariant().Trim();
        if (key.Contains('@'))
            throw new ArgumentException("Alias name cannot contain \"@\" — use a short name like \"fred\"");

        var trimmedEmail = email.Trim();
        var aliases = LoadAliases();
        aliases[key] = trimmedEmail;
        SaveAliases(aliases);

        return (key, trimmedEmail);
    }

    /// <summary>
    /// Remove an alias.
    /// </summary>
    /// <returns>A tuple of (normalized name, email that was removed).</returns>
    /// <exception cref="KeyNotFoundException">Thrown when the alias is not found.</exception>
    public static (string Name, string Email) RemoveAlias(string name)
    {
        var key = name.ToLowerInvariant().Trim();
        var aliases = LoadAliases();

        if (!aliases.TryGetValue(key, out var email))
            throw new KeyNotFoundException($"Alias \"{name}\" not found");

        aliases.Remove(key);
        SaveAliases(aliases);

        return (key, email);
    }

    /// <summary>
    /// List all aliases as name-email pairs.
    /// </summary>
    public static List<(string Name, string Email)> ListAliases()
    {
        var aliases = LoadAliases();
        return aliases.Select(kvp => (kvp.Key, kvp.Value)).ToList();
    }

    /// <summary>
    /// Get the email for an alias (case-insensitive).
    /// </summary>
    /// <returns>The email address, or null if not found.</returns>
    public static string? GetAlias(string name)
    {
        var aliases = LoadAliases();
        return aliases.TryGetValue(name.ToLowerInvariant().Trim(), out var email) ? email : null;
    }

    /// <summary>
    /// Resolve a SINGLE name-or-email token to an email address.
    ///
    /// Decision logic:
    ///   1. If input contains "@" → treat as a literal email address, return as-is
    ///   2. Otherwise → look up as an alias; throw if not found
    ///
    /// This is the core resolution function used by --as, individual attendees, etc.
    /// </summary>
    /// <exception cref="KeyNotFoundException">Thrown when the alias is not found.</exception>
    public static string ResolveAlias(string nameOrEmail)
    {
        if (string.IsNullOrWhiteSpace(nameOrEmail))
            return nameOrEmail;

        var trimmed = nameOrEmail.Trim();

        // "@" presence is the heuristic that distinguishes emails from alias names
        if (trimmed.Contains('@'))
            return trimmed;

        var email = GetAlias(trimmed);
        if (email == null)
        {
            throw new KeyNotFoundException(
                $"\"{trimmed}\" is not an email address and no alias found. " +
                $"Add one with: outlook-cli contacts alias set {trimmed} user@example.com");
        }

        return email;
    }

    /// <summary>
    /// Resolve a COMMA-SEPARATED list of names/emails to email addresses.
    ///
    /// Splits on comma, resolves each token via ResolveAlias, then re-joins.
    /// Used for --to, --cc, --bcc fields that accept multiple recipients.
    /// </summary>
    public static string ResolveRecipients(string recipientString)
    {
        if (string.IsNullOrWhiteSpace(recipientString))
            return recipientString;

        var resolved = recipientString
            .Split(',')
            .Select(r => ResolveAlias(r.Trim()));

        return string.Join(",", resolved);
    }
}
