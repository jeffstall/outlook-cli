using System.Reflection;
using System.Text.Json;

namespace OutlookCli;

/// <summary>
/// Version tracking and staleness detection.
///
/// On every CLI invocation, writes the current version and runtime to
/// ~/.outlook-cli/.last-version.json. If a newer version was previously
/// used, warns the user that their binary may be out of date.
///
/// Reads version from the embedded src/shared/version.json resource
/// so both Node.js and .NET share the same version source.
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
                var prev = JsonDocument.Parse(File.ReadAllText(VersionFilePath));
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

            File.WriteAllText(VersionFilePath, JsonSerializer.Serialize(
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
