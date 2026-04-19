using System.Text.Json;
using Microsoft.Data.Sqlite;
using Microsoft.M365Tool.Common.Errors;

namespace Microsoft.M365Tool.Cli.Database;

/// <summary>
/// Operation logger with correlation IDs.
///
/// Every CLI command and Graph API call gets a unique operation ID.
/// Operations can be nested (parent_id) for tracing:
///   "watch" → "delta sync" → "list messages" → "GET /me/messages"
///
/// Mirrors the Node.js db/logger.js API.
/// </summary>
internal static class OperationsLogger
{
    /// <summary>Start a new operation and return its ID.</summary>
    public static string StartOperation(
        string account,
        string command,
        string operation,
        object? requestSummary = null,
        string? parentId = null,
        OperationsDb? db = null)
    {
        var id = Guid.NewGuid().ToString();
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            INSERT INTO operations (id, parent_id, account, command, operation, status, started_at, request_summary)
            VALUES (@id, @parentId, @account, @command, @operation, 'started', datetime('now'), @requestSummary)
            """;
        cmd.Parameters.AddWithValue("@id", id);
        cmd.Parameters.AddWithValue("@parentId", (object?)parentId ?? DBNull.Value);
        cmd.Parameters.AddWithValue("@account", account);
        cmd.Parameters.AddWithValue("@command", command);
        cmd.Parameters.AddWithValue("@operation", operation);
        cmd.Parameters.AddWithValue("@requestSummary",
            requestSummary != null ? JsonSerializer.Serialize(requestSummary, OutlookCliJsonContext.Default.JsonElement) : DBNull.Value);

        cmd.ExecuteNonQuery();
        return id;
    }

    /// <summary>Mark an operation as completed.</summary>
    public static void CompleteOperation(string id, object? responseSummary = null, OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            UPDATE operations
            SET status = 'completed',
                completed_at = datetime('now'),
                duration_ms = CAST((julianday('now') - julianday(started_at)) * 86400000 AS INTEGER),
                response_summary = @responseSummary
            WHERE id = @id
            """;
        cmd.Parameters.AddWithValue("@responseSummary",
            responseSummary != null ? JsonSerializer.Serialize(responseSummary, OutlookCliJsonContext.Default.JsonElement) : DBNull.Value);
        cmd.Parameters.AddWithValue("@id", id);

        cmd.ExecuteNonQuery();
    }

    /// <summary>Mark an operation as failed.</summary>
    public static void FailOperation(string id, Exception error, OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        using var cmd = conn.CreateCommand();
        cmd.CommandText = """
            UPDATE operations
            SET status = 'failed',
                completed_at = datetime('now'),
                duration_ms = CAST((julianday('now') - julianday(started_at)) * 86400000 AS INTEGER),
                error_message = @errMsg,
                error_stack = @errStack
            WHERE id = @id
            """;

        var errMsg = error is OutlookCliException oce ? $"[{oce.Code}] {oce.Message}" : error.Message;
        cmd.Parameters.AddWithValue("@errMsg", errMsg);
        cmd.Parameters.AddWithValue("@errStack", (object?)error.StackTrace ?? DBNull.Value);
        cmd.Parameters.AddWithValue("@id", id);

        cmd.ExecuteNonQuery();
    }

    /// <summary>List recent operations with optional filters.</summary>
    public static List<Dictionary<string, object?>> ListOperations(
        string? account = null,
        string? command = null,
        string? status = null,
        string? since = null,
        int top = 50,
        OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        var sql = "SELECT * FROM operations WHERE 1=1";
        var parameters = new List<SqliteParameter>();

        if (account != null)
        {
            sql += " AND account = @account";
            parameters.Add(new SqliteParameter("@account", account));
        }
        if (command != null)
        {
            sql += " AND command LIKE @command";
            parameters.Add(new SqliteParameter("@command", $"%{command}%"));
        }
        if (status != null)
        {
            sql += " AND status = @status";
            parameters.Add(new SqliteParameter("@status", status));
        }
        if (since != null)
        {
            sql += " AND started_at >= @since";
            parameters.Add(new SqliteParameter("@since", since));
        }

        sql += " ORDER BY started_at DESC LIMIT @top";
        parameters.Add(new SqliteParameter("@top", top));

        return ExecuteQuery(conn, sql, parameters);
    }

    /// <summary>Get child operations for a parent.</summary>
    public static List<Dictionary<string, object?>> GetChildOperations(string parentId, OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        return ExecuteQuery(conn,
            "SELECT * FROM operations WHERE parent_id = @parentId ORDER BY started_at",
            [new SqliteParameter("@parentId", parentId)]);
    }

    /// <summary>Search operations by text across multiple fields.</summary>
    public static List<Dictionary<string, object?>> SearchOperations(string query, int top = 50, OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;
        var pattern = $"%{query}%";

        return ExecuteQuery(conn,
            """
            SELECT * FROM operations
            WHERE command LIKE @q OR operation LIKE @q OR error_message LIKE @q OR request_summary LIKE @q
            ORDER BY started_at DESC LIMIT @top
            """,
            [new SqliteParameter("@q", pattern), new SqliteParameter("@top", top)]);
    }

    /// <summary>Delete operations older than the specified date.</summary>
    public static int CompactOperations(string beforeDate, OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        using var cmd = conn.CreateCommand();
        cmd.CommandText = "DELETE FROM operations WHERE started_at < @before";
        cmd.Parameters.AddWithValue("@before", beforeDate);
        return cmd.ExecuteNonQuery();
    }

    /// <summary>Get operation statistics.</summary>
    public static OperationsStats GetStats(OperationsDb? db = null)
    {
        db ??= OperationsDb.Instance;
        var conn = db.Connection;

        int GetCount(string sql)
        {
            using var cmd = conn.CreateCommand();
            cmd.CommandText = sql;
            var result = cmd.ExecuteScalar();
            return result is DBNull || result is null ? 0 : Convert.ToInt32(result);
        }

        double? GetAvg()
        {
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "SELECT AVG(duration_ms) FROM operations WHERE duration_ms IS NOT NULL";
            var result = cmd.ExecuteScalar();
            return result is DBNull || result is null ? null : Convert.ToDouble(result);
        }

        return new OperationsStats(
            Total: GetCount("SELECT COUNT(*) FROM operations"),
            Completed: GetCount("SELECT COUNT(*) FROM operations WHERE status = 'completed'"),
            Failed: GetCount("SELECT COUNT(*) FROM operations WHERE status = 'failed'"),
            AvgDurationMs: GetAvg()
        );
    }

    private static List<Dictionary<string, object?>> ExecuteQuery(
        SqliteConnection conn, string sql, List<SqliteParameter> parameters)
    {
        using var cmd = conn.CreateCommand();
        cmd.CommandText = sql;
        foreach (var p in parameters)
            cmd.Parameters.Add(p);

        using var reader = cmd.ExecuteReader();
        var results = new List<Dictionary<string, object?>>();
        while (reader.Read())
        {
            var row = new Dictionary<string, object?>();
            for (int i = 0; i < reader.FieldCount; i++)
            {
                row[reader.GetName(i)] = reader.IsDBNull(i) ? null : reader.GetValue(i);
            }
            results.Add(row);
        }
        return results;
    }
}

/// <summary>Operation statistics summary.</summary>
internal record OperationsStats(int Total, int Completed, int Failed, double? AvgDurationMs);
