# .NET Implementation

Building, running, and publishing the C# / .NET NativeAOT implementation of outlook-cli.

## Prerequisites

- **.NET 8 SDK** ([download](https://dotnet.microsoft.com/en-us/download/dotnet/8.0))

## Build

```bash
dotnet build src/dotnet/OutlookCli.csproj
```

## Run

```bash
dotnet run --project src/dotnet -- <command>

# Examples
dotnet run --project src/dotnet -- mail inbox
dotnet run --project src/dotnet -- auth login --client-id YOUR_CLIENT_ID
dotnet run --project src/dotnet -- --help
```

> The `--` separator is required so that arguments after it are passed to outlook-cli rather than to `dotnet run`.

## Test

Integration tests can be run against the .NET binary by setting the `OUTLOOK_CLI_BIN` environment variable:

```bash
# Build the .NET project first
dotnet build src/dotnet/OutlookCli.csproj -c Release

# Point integration tests at the .NET binary
$env:OUTLOOK_CLI_BIN = "dotnet run --project src/dotnet --"
npm test -- test/shared/cli.test.js
```

See [src-tests.md](src-tests.md) for full test documentation.

## NativeAOT Publish

NativeAOT compilation produces a **fully self-contained binary** (~10 MB) that requires no .NET runtime on the target machine.

```bash
dotnet publish src/dotnet/OutlookCli.csproj \
  -c Release \
  -r <rid> \
  --self-contained \
  /p:PublishAot=true \
  -o publish/<rid>
```

### Supported Runtime Identifiers (RIDs)

| RID | Platform |
|---|---|
| `win-x64` | Windows x64 |
| `win-arm64` | Windows ARM64 |
| `osx-arm64` | macOS Apple Silicon |
| `linux-x64` | Linux x64 |

### Examples

```bash
# Windows x64
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r win-x64 --self-contained /p:PublishAot=true -o publish/win-x64

# macOS ARM64
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r osx-arm64 --self-contained /p:PublishAot=true -o publish/osx-arm64

# Linux x64
dotnet publish src/dotnet/OutlookCli.csproj -c Release -r linux-x64 --self-contained /p:PublishAot=true -o publish/linux-x64
```

## Unified Build Script

The `build.ps1` PowerShell script provides a convenient wrapper for building, testing, and publishing:

```powershell
# Build and test .NET only
.\build.ps1 dotnet

# Build, test, and publish for current platform
.\build.ps1 dotnet -Publish

# Publish for all 4 platforms
.\build.ps1 dotnet -Publish -Runtime all

# Publish for specific platforms
.\build.ps1 dotnet -Publish -Runtime win-x64,osx-arm64

# Build and test both Node.js and .NET
.\build.ps1 all
```

## Project Structure

```
src/dotnet/
├── Accounts/                  # Multi-account management
├── Auth/                      # MSAL.NET authentication, token cache
├── Contacts/                  # Contact search and alias management
├── Graph/                     # Microsoft Graph API HTTP client
├── Output/                    # Output formatters (text, json, markdown, html)
├── Providers/                 # Provider abstraction (Graph API vs COM Bridge)
│   ├── IMailProvider.cs       # Mail operations interface
│   ├── ICalendarProvider.cs   # Calendar operations interface
│   ├── IContactsProvider.cs   # Contacts operations interface
│   ├── ProviderFactory.cs     # Routes "graph"/"bridge" to correct provider
│   ├── Graph*Provider.cs      # Graph API implementations
│   └── Bridge*Provider.cs     # COM Bridge HTTP client implementations
├── Security/                  # Permission validation, forbidden scopes
├── Program.cs                 # Entry point, System.CommandLine setup
├── OutlookCli.csproj          # Project file with NativeAOT configuration
└── OutlookCliJsonContext.cs   # JSON source generators for NativeAOT
```

## Provider Architecture

The .NET implementation uses a provider abstraction to support multiple backends:

| Provider | Backend | Use Case |
|---|---|---|
| `graph` (default) | Microsoft Graph API via MSAL/OAuth | Standard M365 environments |
| `bridge` | COM Bridge HTTP server | Enterprise environments where Graph API is blocked |

`ProviderFactory.cs` reads the `provider` field from account configuration and creates the appropriate provider. Bridge providers communicate with the COM Bridge server via HMAC-authenticated HTTP requests.

### Bridge Provider Notes

- Bridge providers are in `src/dotnet/Providers/Bridge*.cs`
- They use `JsonObject` (not anonymous types) for POST bodies — required for NativeAOT safety
- HMAC signing is duplicated between the CLI (BridgeMailProvider) and the bridge server (BridgeSecurity.cs) because they are separate executables with no shared project reference
- `BridgeCalendarProvider.ListCalendarsAsync()` returns a hardcoded "default" calendar because Outlook COM has no API to enumerate calendars

## COM Bridge Server

The bridge is a separate project (`src/bridge/`) — see [self-hosting.md](self-hosting.md#18-enterprise-com-bridge-deployment) for deployment instructions.

```bash
# Build the bridge (Windows-only, NOT NativeAOT)
dotnet build src/bridge
dotnet publish src/bridge -c Release -o publish-bridge
```

The bridge is intentionally NOT NativeAOT because COM interop requires runtime reflection.

## Key Dependencies

| Package | Version | Purpose |
|---|---|---|
| [`Microsoft.Identity.Client`](https://www.nuget.org/packages/Microsoft.Identity.Client) | 4.67.* | MSAL.NET — OAuth 2.0 flows, token caching |
| [`System.CommandLine`](https://www.nuget.org/packages/System.CommandLine) | 2.0.0-beta4 | CLI framework — commands, options, help |

## NativeAOT Notes

The .NET implementation is designed for ahead-of-time compilation. Key constraints:

### JSON Source Generators

All JSON serialization uses **source generators** via `OutlookCliJsonContext` — no runtime reflection. Every type that is serialized or deserialized must be registered in the context:

```csharp
[JsonSerializable(typeof(AccountConfig))]
[JsonSerializable(typeof(Dictionary<string, string>))]
// ... all serialized types listed here
internal partial class OutlookCliJsonContext : JsonSerializerContext { }
```

The project sets `JsonSerializerIsReflectionEnabledByDefault` to `false` in the `.csproj` to enforce this at build time.

### No Anonymous Types

Anonymous types cannot be serialized by source generators. All request/response payloads use explicit DTO classes or pre-serialized JSON strings.

### GraphClient Design

The `GraphClient` accepts `string? bodyJson` parameters for request bodies rather than generic objects. The caller is responsible for serializing the body using the source-generated context before passing it to GraphClient:

```csharp
var body = JsonSerializer.Serialize(draft, OutlookCliJsonContext.Default.DraftMessage);
await graphClient.PostAsync("/me/messages", body);
```

### Trimming

The project uses `TrimMode=link` for aggressive dead-code elimination. MSAL internal trimming warnings are acknowledged but suppressed (`SuppressTrimAnalysisWarnings=false` logs them without failing the build).

## Configuration

The .NET implementation reads and writes the same configuration files in `~/.outlook-cli/` as the Node.js implementation. The token cache format is interoperable — you can authenticate with one implementation and use the other.

See [architecture.md](architecture.md) for the shared configuration format.

## Related Documentation

- [architecture.md](architecture.md) — Architecture overview, shared config formats
- [src-tests.md](src-tests.md) — Integration testing with OUTLOOK_CLI_BIN
- [src-node.md](src-node.md) — The Node.js implementation
