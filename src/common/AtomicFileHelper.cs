/// <summary>
/// Atomic file read/write helpers for Windows reliability.
///
/// WHY THIS EXISTS:
///   outlook-cli spawns as a short-lived process for each command. Integration tests
///   run commands back-to-back, and on Windows, file handles are not released
///   instantly when a process exits. This causes two classes of failures:
///
///   1. WRITE CORRUPTION: File.WriteAllText/WriteAllBytesAsync hold an exclusive
///      lock during the write. If a reader arrives mid-write, it either gets blocked
///      or sees a partial/empty file. For the token cache, this means MSAL reads
///      a corrupted cache → loses all tokens → all subsequent tests fail.
///
///   2. FILE LOCKING: File.ReadAllText opens files without FileShare.Delete, so a
///      concurrent writer doing a rename/replace gets blocked with "file is being
///      used by another process".
///
/// HOW THIS FIXES IT:
///   - ATOMIC WRITES: Write to a temp file first (unique name with PID + random suffix),
///     then replace the target atomically. File.Replace (when target exists) or File.Move
///     (first write) ensures readers never see a partial file.
///
///   - SAFE READS: Open files with FileShare.ReadWrite | FileShare.Delete so that
///     concurrent writers doing atomic replace are not blocked.
///
///   - RETRY ON CONTENTION: Both reads and writes retry on IOException with exponential
///     backoff. Transient Windows file locking typically resolves within 50-200ms as the
///     previous process fully releases its handles.
///
/// CROSS-RUNTIME PARITY:
///   The Node.js implementation (src/node/auth/token-cache.js) already uses this pattern:
///     const tmpFile = cacheFile + `.tmp.${process.pid}.${randomBytes(4).toString('hex')}`;
///     writeFileSync(tmpFile, encryptedData);
///     renameSync(tmpFile, cacheFile);
///   This C# helper matches that behavior for identical reliability guarantees.
///
/// C# DIFFERENCES FROM NODE.JS:
///   - C# uses File.Replace (NTFS atomic swap) instead of renameSync (POSIX rename).
///     File.Replace is the correct Windows equivalent — it handles existing target
///     files atomically, whereas File.Move(overwrite: true) may delete-then-move.
///   - C# adds FileShare.ReadWrite|Delete on reads, which Node.js doesn't need because
///     POSIX allows unlink/rename while a file is open by another process.
///   - C# adds retry loops because Windows file handle release is asynchronous after
///     process exit, unlike POSIX where handles are released synchronously.
///
/// WHEN TO USE THIS:
///   Use AtomicFileHelper for any shared state file in ~/.outlook-cli/ that may be
///   accessed by concurrent CLI processes:
///     - cache-{alias}.enc (token cache — CRITICAL, corruption = auth failure cascade)
///     - last-results.json (short ID mapping — write after every inbox/search)
///     - page-state.json, accounts.json, aliases.json, delta-*.json (future)
///
///   Do NOT use for one-time reads of user-provided files (e.g. --body-file, --input).
/// </summary>

namespace Microsoft.M365Tool.Common;

public static class AtomicFileHelper
{
    /// <summary>
    /// Maximum number of retry attempts for transient file I/O errors.
    /// 3 retries with exponential backoff (50ms, 100ms, 200ms) covers the typical
    /// Windows file handle release delay of 50-200ms after a process exits.
    /// </summary>
    private const int MaxRetries = 3;

    /// <summary>
    /// Initial delay between retries in milliseconds. Doubles on each retry.
    /// 50ms is short enough to not slow down tests noticeably, but long enough
    /// for Windows to release file handles from a just-exited process.
    /// </summary>
    private const int InitialRetryDelayMs = 50;

    /// <summary>
    /// Write text to a file atomically using temp-file-then-replace.
    ///
    /// WHY NOT File.WriteAllText:
    ///   File.WriteAllText opens the target file directly with an exclusive lock,
    ///   writes content, then closes. During the write window:
    ///   - Concurrent readers are blocked ("file in use by another process")
    ///   - If the process crashes mid-write, the file is left in a partial state
    ///   - On Windows, the lock may persist briefly after process exit
    ///
    /// HOW THIS WORKS:
    ///   1. Write content to a uniquely-named temp file (PID + random suffix prevents
    ///      collisions with concurrent processes)
    ///   2. If target exists: File.Replace atomically swaps the old file with the new one.
    ///      Readers either see the old complete content or the new complete content — never partial.
    ///   3. If target doesn't exist: File.Move puts the temp file in place atomically.
    ///   4. Cleanup: temp file is deleted on any failure.
    ///   5. Retry: If replace/move fails due to locking, wait and retry.
    /// </summary>
    /// <param name="filePath">Target file path.</param>
    /// <param name="content">Text content to write.</param>
    public static void WriteAllTextAtomic(string filePath, string content)
    {
        // Ensure the directory exists before attempting to write the temp file.
        // This is needed for first-run scenarios where ~/.outlook-cli/ doesn't exist yet.
        var dir = Path.GetDirectoryName(filePath)!;
        if (!Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        // Temp file uses PID + random hex to avoid collisions when multiple CLI processes
        // write simultaneously (e.g., during test runs with overlapping processes).
        var tempFile = filePath + $".{Environment.ProcessId}.{Random.Shared.Next():x8}.tmp";

        try
        {
            // Step 1: Write to temp file. This never blocks readers of the target file.
            File.WriteAllText(tempFile, content);

            // Step 2: Atomically replace target with temp file, with retry for locking.
            ReplaceWithRetry(tempFile, filePath);
        }
        catch
        {
            // Cleanup temp file on any failure to avoid leaving orphaned .tmp files
            // in the config directory. These would accumulate over time otherwise.
            CleanupTempFile(tempFile);
            throw;
        }
    }

    /// <summary>
    /// Write binary data to a file atomically using temp-file-then-replace.
    ///
    /// Same safety guarantees as WriteAllTextAtomic — see its documentation.
    /// Used for encrypted token cache files (cache-{alias}.enc) which are binary.
    /// </summary>
    /// <param name="filePath">Target file path.</param>
    /// <param name="data">Binary content to write.</param>
    public static async Task WriteAllBytesAtomicAsync(string filePath, byte[] data)
    {
        var dir = Path.GetDirectoryName(filePath)!;
        if (!Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        var tempFile = filePath + $".{Environment.ProcessId}.{Random.Shared.Next():x8}.tmp";

        try
        {
            await File.WriteAllBytesAsync(tempFile, data);
            ReplaceWithRetry(tempFile, filePath);
        }
        catch
        {
            CleanupTempFile(tempFile);
            throw;
        }
    }

    /// <summary>
    /// Read all text from a file with retry on transient locking errors.
    ///
    /// WHY NOT File.ReadAllText:
    ///   File.ReadAllText opens files with FileShare.Read only (no Delete sharing).
    ///   This means a concurrent writer doing File.Replace/File.Move is blocked because
    ///   those operations need delete access to the old file. The writer then fails with
    ///   "The process cannot access the file because it is being used by another process."
    ///
    /// HOW THIS WORKS:
    ///   Opens the file with FileShare.ReadWrite | FileShare.Delete, which allows
    ///   concurrent writers to replace the file without being blocked by this reader.
    ///   If the file is momentarily locked (e.g., by another process's non-sharing read),
    ///   retries with exponential backoff.
    /// </summary>
    /// <param name="filePath">File to read.</param>
    /// <returns>File contents as a string.</returns>
    /// <exception cref="FileNotFoundException">If the file doesn't exist.</exception>
    /// <exception cref="IOException">If the file can't be read after all retries.</exception>
    public static string ReadAllTextSafe(string filePath)
    {
        for (int attempt = 0; attempt <= MaxRetries; attempt++)
        {
            try
            {
                // Open with full sharing so concurrent atomic writes are not blocked.
                // FileShare.ReadWrite allows other processes to read+write concurrently.
                // FileShare.Delete allows File.Replace/File.Move to proceed while we read.
                using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete);
                using var reader = new StreamReader(stream);
                return reader.ReadToEnd();
            }
            catch (IOException) when (attempt < MaxRetries)
            {
                // Transient locking — another process hasn't fully released the file yet.
                // Sleep with exponential backoff: 50ms, 100ms, 200ms.
                Thread.Sleep(InitialRetryDelayMs * (1 << attempt));
            }
        }

        // This line is unreachable (the last attempt throws without catch),
        // but the compiler needs it for flow analysis.
        throw new IOException($"Could not read {filePath} after {MaxRetries + 1} attempts.");
    }

    /// <summary>
    /// Read all bytes from a file with retry on transient locking errors.
    /// Same safety guarantees as ReadAllTextSafe — see its documentation.
    /// Used for encrypted token cache files (binary data).
    /// </summary>
    public static async Task<byte[]> ReadAllBytesSafeAsync(string filePath)
    {
        for (int attempt = 0; attempt <= MaxRetries; attempt++)
        {
            try
            {
                // Open with full sharing to avoid blocking concurrent atomic writers.
                using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete);
                using var ms = new MemoryStream();
                await stream.CopyToAsync(ms);
                return ms.ToArray();
            }
            catch (IOException) when (attempt < MaxRetries)
            {
                await Task.Delay(InitialRetryDelayMs * (1 << attempt));
            }
        }

        throw new IOException($"Could not read {filePath} after {MaxRetries + 1} attempts.");
    }

    /// <summary>
    /// Atomically replace targetFile with sourceFile, with retry on transient locking.
    ///
    /// WHY File.Replace instead of File.Move(overwrite: true):
    ///   File.Replace is designed for atomic file replacement on NTFS. It swaps the
    ///   source and destination in a single filesystem operation, which is safer than
    ///   File.Move(overwrite) which may delete-then-move as two separate operations.
    ///
    /// FALLBACK to File.Move:
    ///   File.Replace requires the target to already exist. For first-write scenarios
    ///   (new file), we fall back to File.Move which is atomic on NTFS for same-volume moves.
    ///
    /// RETRY:
    ///   The replace/move can fail if another process holds the target file open without
    ///   FileShare.Delete. We retry because this is usually a transient condition — the
    ///   other process is a just-exited CLI invocation whose handle hasn't been released yet.
    /// </summary>
    private static void ReplaceWithRetry(string sourceFile, string targetFile)
    {
        for (int attempt = 0; attempt <= MaxRetries; attempt++)
        {
            try
            {
                if (File.Exists(targetFile))
                {
                    // File.Replace: atomically swap source → target on NTFS.
                    // Third parameter (null) means no backup copy of the old file.
                    // WHY no backup: these are ephemeral state files that are regenerated
                    // on every CLI invocation. Keeping backups would litter the config dir.
                    File.Replace(sourceFile, targetFile, destinationBackupFileName: null);
                }
                else
                {
                    // First write — target doesn't exist yet, so File.Replace would throw.
                    // File.Move on NTFS same-volume is atomic (directory entry update only).
                    File.Move(sourceFile, targetFile);
                }
                return; // Success — exit retry loop
            }
            catch (IOException) when (attempt < MaxRetries)
            {
                // Transient lock — wait and retry.
                Thread.Sleep(InitialRetryDelayMs * (1 << attempt));
            }
        }
    }

    /// <summary>
    /// Best-effort cleanup of a temp file. Non-fatal if it fails.
    /// Temp files are left behind if the process crashes mid-write.
    /// They're harmless (ignored by the app) but messy, so we try to remove them.
    /// </summary>
    private static void CleanupTempFile(string tempFile)
    {
        try { File.Delete(tempFile); }
        catch { /* Non-fatal: orphaned .tmp files don't affect functionality */ }
    }
}
