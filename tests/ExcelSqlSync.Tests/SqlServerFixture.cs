using Microsoft.Data.SqlClient;

namespace ExcelSqlSync.Tests;

/// <summary>
/// Создаёт временную базу на SQL Server для интеграционных тестов.
/// Строка подключения к серверу берётся из переменной EXCELSQLSYNC_TEST_SQL, например:
/// Server=localhost;User Id=sa;Password=...;TrustServerCertificate=true
/// Если переменная не задана, интеграционные тесты пропускаются.
/// </summary>
public sealed class SqlServerFixture : IAsyncLifetime
{
    public const string EnvVar = "EXCELSQLSYNC_TEST_SQL";
    private readonly string? _serverConnection = Environment.GetEnvironmentVariable(EnvVar);
    private readonly string _database = $"ExcelSqlSyncTest_{Guid.NewGuid():N}";

    public bool Available => !string.IsNullOrWhiteSpace(_serverConnection);

    public string ConnectionString => new SqlConnectionStringBuilder(_serverConnection) { InitialCatalog = _database }.ConnectionString;

    public async Task InitializeAsync()
    {
        if (!Available) return;
        await ExecAsync(_serverConnection!, $"CREATE DATABASE [{_database}]");
    }

    public async Task DisposeAsync()
    {
        if (!Available) return;
        SqlConnection.ClearAllPools();
        await ExecAsync(_serverConnection!, $"ALTER DATABASE [{_database}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE [{_database}]");
    }

    public Task ExecAsync(string sql) => ExecAsync(ConnectionString, sql);

    public async Task<object?> ScalarAsync(string sql)
    {
        await using var c = new SqlConnection(ConnectionString);
        await c.OpenAsync();
        await using var cmd = new SqlCommand(sql, c);
        var v = await cmd.ExecuteScalarAsync();
        return v is DBNull ? null : v;
    }

    private static async Task ExecAsync(string connectionString, string sql)
    {
        await using var c = new SqlConnection(connectionString);
        await c.OpenAsync();
        await using var cmd = new SqlCommand(sql, c);
        await cmd.ExecuteNonQueryAsync();
    }
}
