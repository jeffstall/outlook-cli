using Microsoft.Data.Sqlite;
using SQLitePCL;

namespace OutlookCli.Database;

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
