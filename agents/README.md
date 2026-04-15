# Agent Guide — outlook-cli

This directory contains everything an AI agent needs to understand, modify, build, test, and validate the outlook-cli codebase. It is the authoritative reference for agents working on this project.

## Documents

| File | Purpose |
|---|---|
| [ARCHITECTURE.md](ARCHITECTURE.md) | System architecture, request flows, module map |
| [BUILDING.md](BUILDING.md) | How to build, test, publish — both runtimes |
| [MAKING-CHANGES.md](MAKING-CHANGES.md) | How to make code changes and keep Node.js + C# in sync |
| [TESTING.md](TESTING.md) | Test infrastructure, patterns, writing new tests |
| [REAL-WORLD-VALIDATION.md](REAL-WORLD-VALIDATION.md) | How to verify changes work beyond unit tests |
| [COMMON-PITFALLS.md](COMMON-PITFALLS.md) | Mistakes agents make repeatedly — read this first |

## Quick Start for Agents

```bash
# 1. Install and verify
npm install
npm test                                    # All ~750 tests should pass

# 2. Build C# implementation
dotnet build src\dotnet\OutlookCli.csproj

# 3. Publish NativeAOT binary (Windows)
dotnet publish src\dotnet\OutlookCli.csproj -r win-x64 --self-contained /p:PublishAot=true -o publish\win-x64

# 4. Verify both runtimes
node bin\outlook-cli.js --version
publish\win-x64\outlook-cli.exe --version
```

## The One Rule

**Every change must work in both Node.js and C#.** If you change behavior in one, you must mirror it in the other. If you add a test for Node.js, the NativeAOT binary tests should also pass. Run `.\build.ps1 all -Publish` to verify everything.
