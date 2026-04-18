using Microsoft.Data.Sqlite;
using SQLitePCL;

namespace Microsoft.M365Tool.Cli.Database;

/// <summary>
/// SQLite database manager for outlook-cli.
///
/// Uses WAL mode for concurrent readers (multiple CLI processes).
/// Schema migrations match the Node.js implementation in db/database.js.
/// </summary>
internal sealed class OperationsDb : IDisposable
{
    private static readonly object Lock = new();
    private static OperationsDb? _instance;
    private static bool _providerInitialized;

    private readonly SqliteConnection _connection;

    public SqliteConnection Connection => _connection;

    private OperationsDb(string dbPath)
    {
        InitProvider();

        var dir = Path.GetDirectoryName(dbPath)!;
        if (!Directory.Exists(dir))
            Directory.CreateDirectory(dir);

        _connection = new SqliteConnection($"Data Source={dbPath}");
        _connection.Open();

        Execute("PRAGMA journal_mode = WAL");
        Execute("PRAGMA busy_timeout = 5000");

        RunMigrations();
    }

    /// <summary>Get the singleton instance using the default path (~/.outlook-cli/outlook-cli.db).</summary>
    public static OperationsDb Instance
    {
        get
        {
            if (_instance != null) return _instance;
            lock (Lock)
            {
                _instance ??= new OperationsDb(DefaultDbPath);
                return _instance;
            }
        }
    }

    public static string DefaultDbPath =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".outlook-cli", "outlook-cli.db");

    /// <summary>Create an instance at a custom path (for tests).</summary>
    public static OperationsDb CreateAt(string dbPath) => new(dbPath);

    private void RunMigrations()
    {
        Execute("CREATE TABLE IF NOT EXISTS schema_version (version INTEGER PRIMARY KEY)");

        int currentVersion;
        using (var cmd = _connection.CreateCommand())
        {
            cmd.CommandText = "SELECT MAX(version) FROM schema_version";
            var result = cmd.ExecuteScalar();
            currentVersion = result is DBNull || result is null ? 0 : Convert.ToInt32(result);
        }

        var migrations = new Action[]
        {
            // Version 1: Operations log + delta state + cache metadata (matches Node.js)
            () =>
            {
                Execute("""
                    CREATE TABLE operations (
                        id TEXT PRIMARY KEY,
                        parent_id TEXT,
                        account TEXT NOT NULL,
                        command TEXT NOT NULL,
                        operation TEXT NOT NULL,
                        status TEXT NOT NULL DEFAULT 'started',
                        started_at TEXT NOT NULL,
                        completed_at TEXT,
                        duration_ms INTEGER,
                        request_summary TEXT,
                        response_summary TEXT,
                        error_message TEXT,
                        error_stack TEXT,
                        metadata TEXT,
                        FOREIGN KEY (parent_id) REFERENCES operations(id)
                    );

                    CREATE TABLE delta_state (
                        account TEXT NOT NULL,
                        resource TEXT NOT NULL,
                        folder TEXT,
                        delta_token TEXT,
                        last_sync_at TEXT,
                        PRIMARY KEY (account, resource, folder)
                    );

                    CREATE TABLE cache_metadata (
                        account TEXT PRIMARY KEY,
                        last_refresh_at TEXT,
                        token_expiry_at TEXT,
                        scopes TEXT
                    );

                    CREATE INDEX idx_operations_account ON operations(account);
                    CREATE INDEX idx_operations_started ON operations(started_at);
                    CREATE INDEX idx_operations_command ON operations(command);
                    CREATE INDEX idx_operations_status ON operations(status);
                    CREATE INDEX idx_operations_parent ON operations(parent_id);
                    """);
            },

            // Version 2: Add correlation_id to operations (matches Node.js migration 2)
            () =>
            {
                Execute("ALTER TABLE operations ADD COLUMN correlation_id TEXT");
                Execute("CREATE INDEX idx_operations_correlation ON operations(correlation_id)");
            },

            // Version 3: Add user, runtime, version columns (matches Node.js migration 3)
            () =>
            {
                Execute("ALTER TABLE operations ADD COLUMN user TEXT");
                Execute("ALTER TABLE operations ADD COLUMN runtime TEXT");
                Execute("ALTER TABLE operations ADD COLUMN version TEXT");
            }
        };

        for (int i = currentVersion; i < migrations.Length; i++)
        {
            using var tx = _connection.BeginTransaction();
            migrations[i]();
            using var cmd = _connection.CreateCommand();
            cmd.CommandText = "INSERT INTO schema_version (version) VALUES (@v)";
            cmd.Parameters.AddWithValue("@v", i + 1);
            cmd.ExecuteNonQuery();
            tx.Commit();
        }
    }

    internal void Execute(string sql)
    {
        using var cmd = _connection.CreateCommand();
        cmd.CommandText = sql;
        cmd.ExecuteNonQuery();
    }

    public void Dispose()
    {
        _connection.Dispose();
        if (_instance == this)
        {
            lock (Lock) { if (_instance == this) _instance = null; }
        }
    }

    /// <summary>Reset singleton (for tests).</summary>
    internal static void ResetInstance()
    {
        lock (Lock)
        {
            _instance?.Dispose();
            _instance = null;
        }
    }

    // ── Query methods for log commands ──

    /// <summary>List operations with optional filters, ordered by most recent first.</summary>
    public List<OperationRecord> ListOperations(string? account = null, string? command = null,
        string? status = null, string? since = null, int top = 50)
    {
        var sql = "SELECT * FROM operations WHERE 1=1";
        var cmd = _connection.CreateCommand();

        if (account != null) { sql += " AND account = @account"; cmd.Parameters.AddWithValue("@account", account); }
        if (command != null) { sql += " AND command LIKE @command"; cmd.Parameters.AddWithValue("@command", $"%{command}%"); }
        if (status != null) { sql += " AND status = @status"; cmd.Parameters.AddWithValue("@status", status); }
        if (since != null) { sql += " AND started_at >= @since"; cmd.Parameters.AddWithValue("@since", since); }

        sql += " ORDER BY started_at DESC LIMIT @top";
        cmd.Parameters.AddWithValue("@top", top);
        cmd.CommandText = sql;

        return ReadOperations(cmd);
    }

    /// <summary>Find all operations sharing a correlation ID.</summary>
    public List<OperationRecord> ListByCorrelationId(string correlationId)
    {
        var cmd = _connection.CreateCommand();
        cmd.CommandText = "SELECT * FROM operations WHERE correlation_id = @cid ORDER BY started_at";
        cmd.Parameters.AddWithValue("@cid", correlationId);
        return ReadOperations(cmd);
    }

    /// <summary>Get aggregate summary over a window of days.</summary>
    public OperationsSummary GetSummary(int days = 7)
    {
        var since = DateTime.UtcNow.AddDays(-days).ToString("o");

        int total = ScalarInt("SELECT COUNT(*) FROM operations WHERE started_at >= @s", since);
        int errors = ScalarInt("SELECT COUNT(*) FROM operations WHERE status = 'failed' AND started_at >= @s", since);
        int? avgLatency = ScalarNullableInt("SELECT AVG(duration_ms) FROM operations WHERE duration_ms IS NOT NULL AND started_at >= @s", since);
        int throttled = ScalarInt("SELECT COUNT(*) FROM operations WHERE error_message LIKE '%throttl%' AND started_at >= @s", since);

        // Per-day breakdown
        var perDay = new List<DayCount>();
        using (var cmd = _connection.CreateCommand())
        {
            cmd.CommandText = "SELECT DATE(started_at) as day, COUNT(*) as count FROM operations WHERE started_at >= @s GROUP BY DATE(started_at) ORDER BY day";
            cmd.Parameters.AddWithValue("@s", since);
            using var reader = cmd.ExecuteReader();
            while (reader.Read()) perDay.Add(new DayCount(reader.GetString(0), reader.GetInt32(1)));
        }

        // Top commands
        var topOps = new List<CommandCount>();
        using (var cmd = _connection.CreateCommand())
        {
            cmd.CommandText = "SELECT command, COUNT(*) as count FROM operations WHERE started_at >= @s GROUP BY command ORDER BY count DESC LIMIT 10";
            cmd.Parameters.AddWithValue("@s", since);
            using var reader = cmd.ExecuteReader();
            while (reader.Read()) topOps.Add(new CommandCount(reader.GetString(0), reader.GetInt32(1)));
        }

        // Per-account breakdown
        var perAccount = new List<AccountStats>();
        using (var cmd = _connection.CreateCommand())
        {
            cmd.CommandText = """
                SELECT account, COUNT(*) as total,
                       SUM(CASE WHEN status = 'failed' THEN 1 ELSE 0 END) as errors,
                       AVG(duration_ms) as avg_latency_ms
                FROM operations WHERE started_at >= @s
                GROUP BY account ORDER BY total DESC
                """;
            cmd.Parameters.AddWithValue("@s", since);
            using var reader = cmd.ExecuteReader();
            while (reader.Read())
            {
                var avgMs = reader.IsDBNull(3) ? (int?)null : (int)Math.Round(reader.GetDouble(3));
                perAccount.Add(new AccountStats(reader.GetString(0), reader.GetInt32(1), reader.GetInt32(2), avgMs));
            }
        }

        var errorRate = total > 0 ? (errors * 100.0 / total).ToString("F1") : "0.0";

        return new OperationsSummary(days, since, total, errors, errorRate,
            avgLatency != null ? (int)avgLatency : null, throttled, perDay, topOps, perAccount);
    }

    private List<OperationRecord> ReadOperations(SqliteCommand cmd)
    {
        var results = new List<OperationRecord>();
        using var reader = cmd.ExecuteReader();
        while (reader.Read())
        {
            results.Add(new OperationRecord(
                Id: reader.GetString(reader.GetOrdinal("id")),
                Account: reader.GetString(reader.GetOrdinal("account")),
                Command: reader.GetString(reader.GetOrdinal("command")),
                Operation: reader.GetString(reader.GetOrdinal("operation")),
                Status: reader.GetString(reader.GetOrdinal("status")),
                StartedAt: reader.IsDBNull(reader.GetOrdinal("started_at")) ? null : reader.GetString(reader.GetOrdinal("started_at")),
                CompletedAt: reader.IsDBNull(reader.GetOrdinal("completed_at")) ? null : reader.GetString(reader.GetOrdinal("completed_at")),
                DurationMs: reader.IsDBNull(reader.GetOrdinal("duration_ms")) ? null : reader.GetInt32(reader.GetOrdinal("duration_ms")),
                CorrelationId: HasColumn(reader, "correlation_id") && !reader.IsDBNull(reader.GetOrdinal("correlation_id"))
                    ? reader.GetString(reader.GetOrdinal("correlation_id")) : null,
                ErrorMessage: reader.IsDBNull(reader.GetOrdinal("error_message")) ? null : reader.GetString(reader.GetOrdinal("error_message"))
            ));
        }
        return results;
    }

    private int ScalarInt(string sql, string since)
    {
        using var cmd = _connection.CreateCommand();
        cmd.CommandText = sql;
        cmd.Parameters.AddWithValue("@s", since);
        return Convert.ToInt32(cmd.ExecuteScalar());
    }

    private int? ScalarNullableInt(string sql, string since)
    {
        using var cmd = _connection.CreateCommand();
        cmd.CommandText = sql;
        cmd.Parameters.AddWithValue("@s", since);
        var result = cmd.ExecuteScalar();
        return result is DBNull || result is null ? null : (int)Math.Round(Convert.ToDouble(result));
    }

    private static bool HasColumn(Microsoft.Data.Sqlite.SqliteDataReader reader, string columnName)
    {
        for (int i = 0; i < reader.FieldCount; i++)
            if (reader.GetName(i) == columnName) return true;
        return false;
    }

    /// <summary>Initialize the SQLite native provider (required for NativeAOT).</summary>
    private static void InitProvider()
    {
        if (_providerInitialized) return;
        lock (Lock)
        {
            if (_providerInitialized) return;
            raw.SetProvider(new SQLite3Provider_e_sqlite3());
            _providerInitialized = true;
        }
    }
}

// ── Record types for log query results ──

internal record OperationRecord(
    string Id,
    string Account,
    string Command,
    string Operation,
    string Status,
    string? StartedAt,
    string? CompletedAt,
    int? DurationMs,
    string? CorrelationId,
    string? ErrorMessage
);

internal record OperationsSummary(
    int Days,
    string Since,
    int Total,
    int Errors,
    string ErrorRate,
    int? AvgLatencyMs,
    int Throttled,
    List<DayCount> PerDay,
    List<CommandCount> TopOperations,
    List<AccountStats> PerAccount
);

internal record DayCount(string Day, int Count);
internal record CommandCount(string Command, int Count);
internal record AccountStats(string Account, int Total, int Errors, int? AvgLatencyMs);
