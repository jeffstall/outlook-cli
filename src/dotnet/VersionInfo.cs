using System.Reflection;
using System.Text.Json;

using Microsoft.M365Tool.Common;

namespace Microsoft.M365Tool.Cli;

/// <summary>
/// Version tracking and staleness detection.
///
/// WHY THIS EXISTS:
///   Users may have multiple outlook-cli binaries on their PATH (Node.js and .NET, or
///   different versions). Without staleness detection, running an older binary silently
///   gives outdated behavior. This module stamps the version on every run and warns if
///   the current binary is older than what was previously used.
///
/// WHY EMBEDDED RESOURCE:
///   Version comes from src/shared/version.json, embedded as a .NET manifest resource.
///   Both Node.js and .NET read the same file, so version numbers stay in sync across
///   runtimes. Editing one file updates both implementations.
///
/// WHY SCHEMA VERSION EXISTS SEPARATELY:
///   SchemaVersion tracks the format of shared files (accounts.json, aliases.json, etc.).
///   A schema version bump means the file format changed and older binaries may not be able
///   to read files written by newer ones. This is independent of the display version.
/// </summary>
public static class VersionInfo
{
    public static string Version { get; }
    public static int SchemaVersion { get; }

    private static readonly string VersionFilePath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        ".outlook-cli", ".last-version.json");

    static VersionInfo()
    {
        try
        {
            using var stream = Assembly.GetExecutingAssembly()
                .GetManifestResourceStream("version.json");
            if (stream != null)
            {
                var doc = JsonDocument.Parse(stream);
                Version = doc.RootElement.GetProperty("version").GetString() ?? "0.0.0";
                SchemaVersion = doc.RootElement.GetProperty("schemaVersion").GetInt32();
            }
            else
            {
                Version = "0.0.0";
                SchemaVersion = 1;
            }
        }
        catch
        {
            Version = "0.0.0";
            SchemaVersion = 1;
        }
    }

    /// <summary>
    /// Returns a display string like "2.0.0 (dotnet/win-x64)".
    /// </summary>
    public static string GetDisplayVersion()
    {
        var rid = System.Runtime.InteropServices.RuntimeInformation.RuntimeIdentifier;
        return $"{Version} (dotnet/{rid})";
    }

    /// <summary>
    /// Stamp the current version to disk and warn if a newer version was used before.
    /// Called on every CLI invocation.
    /// </summary>
    public static void StampVersion()
    {
        try
        {
            var dir = Path.GetDirectoryName(VersionFilePath)!;
            if (!Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            if (File.Exists(VersionFilePath))
            {
                // WHY AtomicFileHelper.ReadAllTextSafe: .last-version.json is written on
                // every CLI invocation. During integration tests, rapid back-to-back
                // invocations can overlap. ReadAllTextSafe opens with permissive FileShare
                // flags so concurrent writers aren't blocked. See AtomicFileHelper.cs.
                var prev = JsonDocument.Parse(AtomicFileHelper.ReadAllTextSafe(VersionFilePath));
                var prevVersion = prev.RootElement.GetProperty("version").GetString();
                if (prevVersion != null && CompareSemver(Version, prevVersion) < 0)
                {
                    var prevRuntime = prev.RootElement.TryGetProperty("runtime", out var rt)
                        ? rt.GetString() : "unknown";
                    Console.Error.WriteLine(
                        $"Warning: This binary is v{Version} (dotnet) but v{prevVersion} ({prevRuntime}) was used previously.");
                    Console.Error.WriteLine(
                        "  You may be running an outdated version. Rebuild or upgrade.");
                }
            }

            // WHY AtomicFileHelper: .last-version.json is stamped on every CLI run.
            // During test suites, dozens of CLI processes run sequentially with potential
            // handle overlap on Windows. Without atomic writes, the version file can be
            // corrupted or locked, causing nuisance warnings about version mismatches.
            AtomicFileHelper.WriteAllTextAtomic(VersionFilePath, JsonSerializer.Serialize(
                new Dictionary<string, string>
                {
                    ["version"] = Version,
                    ["runtime"] = "dotnet",
                    ["updatedAt"] = DateTime.UtcNow.ToString("o"),
                },
                OutlookCliJsonContext.Default.DictionaryStringString));
        }
        catch
        {
            // Non-fatal — don't block CLI usage if version file is unwritable
        }
    }

    /// <summary>
    /// Compare two semver strings. Returns negative if a &lt; b, positive if a &gt; b, 0 if equal.
    /// WHY custom implementation instead of System.Version: System.Version requires 2+ parts
    /// and doesn't handle "1.0" vs "1.0.0" consistently. This simple split-and-compare
    /// handles all semver strings we generate from version.json.
    /// </summary>
    private static int CompareSemver(string a, string b)
    {
        var pa = a.Split('.').Select(int.Parse).ToArray();
        var pb = b.Split('.').Select(int.Parse).ToArray();
        for (var i = 0; i < 3; i++)
        {
            var va = i < pa.Length ? pa[i] : 0;
            var vb = i < pb.Length ? pb[i] : 0;
            if (va < vb) return -1;
            if (va > vb) return 1;
        }
        return 0;
    }
}
