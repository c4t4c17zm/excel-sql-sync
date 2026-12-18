using System.Data;
using Microsoft.Data.SqlClient;

namespace ExcelSqlSync.Core.Sql;

/// <summary>Работа с таблицей SQL Server: схема, чтение строк, вставка и обновление.</summary>
public sealed class SqlTableGateway
{
    private readonly SqlConnection _connection;
    private readonly int _timeout;

    private SqlTableGateway(SqlConnection connection, string schema, string table, int timeout)
    {
        _connection = connection;
        _timeout = timeout;
        Schema = schema;
        Table = table;
    }

    public string Schema { get; }
    public string Table { get; }
    public string QuotedName => $"{Quote(Schema)}.{Quote(Table)}";
    public IReadOnlyDictionary<string, SqlColumnInfo> Columns { get; private set; } =
        new Dictionary<string, SqlColumnInfo>();

    /// <summary>Открывает подключение. Ошибки подключения превращаются в понятный SyncException.</summary>
    public static async Task<SqlConnection> OpenConnectionAsync(string connectionString, CancellationToken ct = default)
    {
        SqlConnection connection;
        try
        {
            connection = new SqlConnection(connectionString);
        }
        catch (ArgumentException ex)
        {
            throw new SyncException($"Неверная строка подключения: {ex.Message}", ex);
        }

        try
        {
            await connection.OpenAsync(ct).ConfigureAwait(false);
            return connection;
        }
        catch (SqlException ex)
        {
            await connection.DisposeAsync().ConfigureAwait(false);
            throw new SyncException(DescribeConnectionError(ex), ex);
        }
        catch (InvalidOperationException ex)
        {
            await connection.DisposeAsync().ConfigureAwait(false);
            throw new SyncException($"Не удалось подключиться к SQL Server: {ex.Message}", ex);
        }
    }

    /// <summary>Проверка подключения для кнопки «Проверить». Возвращает версию сервера.</summary>
    public static async Task<string> TestConnectionAsync(string connectionString, CancellationToken ct = default)
    {
        await using var connection = await OpenConnectionAsync(connectionString, ct).ConfigureAwait(false);
        return $"{connection.DataSource}, база {connection.Database}, SQL Server {connection.ServerVersion}";
    }

    public static async Task<IReadOnlyList<string>> ListTablesAsync(string connectionString, CancellationToken ct = default)
    {
        await using var connection = await OpenConnectionAsync(connectionString, ct).ConfigureAwait(false);
        await using var cmd = new SqlCommand(
            "SELECT s.name + '.' + t.name FROM sys.tables t JOIN sys.schemas s ON s.schema_id = t.schema_id " +
            "WHERE t.is_ms_shipped = 0 ORDER BY s.name, t.name", connection);
        var result = new List<string>();
        await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
        while (await reader.ReadAsync(ct).ConfigureAwait(false)) result.Add(reader.GetString(0));
        return result;
    }

    public static async Task<IReadOnlyList<SqlColumnInfo>> ListColumnsAsync(string connectionString, string tableName, CancellationToken ct = default)
    {
        await using var connection = await OpenConnectionAsync(connectionString, ct).ConfigureAwait(false);
        var gateway = await OpenTableAsync(connection, null, tableName, 30, ct).ConfigureAwait(false);
        return gateway.Columns.Values.ToList();
    }

    /// <summary>Находит таблицу и читает её схему. Имена берутся из каталога, поэтому SQL-инъекция через имя таблицы невозможна.</summary>
    public static async Task<SqlTableGateway> OpenTableAsync(
        SqlConnection connection, SqlTransaction? tx, string tableName, int timeout, CancellationToken ct = default)
    {
        const string sql = """
            DECLARE @id int = OBJECT_ID(@name, 'U');
            SELECT OBJECT_SCHEMA_NAME(@id), OBJECT_NAME(@id);
            SELECT c.name, TYPE_NAME(c.system_type_id), c.max_length, c.precision, c.scale,
                   c.is_nullable, c.is_identity, c.is_computed
            FROM sys.columns c WHERE c.object_id = @id ORDER BY c.column_id;
            """;
        await using var cmd = new SqlCommand(sql, connection, tx) { CommandTimeout = timeout };
        cmd.Parameters.Add("@name", SqlDbType.NVarChar, 512).Value = tableName.Trim();

        await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);
        await reader.ReadAsync(ct).ConfigureAwait(false);
        if (reader.IsDBNull(0))
            throw new SyncException($"Таблица «{tableName}» не найдена в базе {connection.Database}.");

        var gateway = new SqlTableGateway(connection, reader.GetString(0), reader.GetString(1), timeout);

        await reader.NextResultAsync(ct).ConfigureAwait(false);
        var columns = new Dictionary<string, SqlColumnInfo>(StringComparer.OrdinalIgnoreCase);
        while (await reader.ReadAsync(ct).ConfigureAwait(false))
        {
            var col = new SqlColumnInfo(
                reader.GetString(0), reader.GetString(1), reader.GetInt16(2),
                reader.GetByte(3), reader.GetByte(4),
                reader.GetBoolean(5), reader.GetBoolean(6), reader.GetBoolean(7));
            columns[col.Name] = col;
        }
        gateway.Columns = columns;
        return gateway;
    }

    /// <summary>
    /// Читает все строки по выбранным колонкам. Внутри транзакции ставит UPDLOCK/HOLDLOCK,
    /// чтобы до коммита никто не изменил прочитанные строки.
    /// </summary>
    public async Task<List<object?[]>> ReadRowsAsync(
        IReadOnlyList<SqlColumnInfo> columns, SqlTransaction? tx, CancellationToken ct = default)
    {
        var hint = tx is null ? "" : " WITH (UPDLOCK, HOLDLOCK)";
        var sql = $"SELECT {string.Join(", ", columns.Select(c => Quote(c.Name)))} FROM {QuotedName}{hint}";
        await using var cmd = new SqlCommand(sql, _connection, tx) { CommandTimeout = _timeout };
        await using var reader = await cmd.ExecuteReaderAsync(ct).ConfigureAwait(false);

        var rows = new List<object?[]>();
        while (await reader.ReadAsync(ct).ConfigureAwait(false))
        {
            var row = new object?[columns.Count];
            for (var i = 0; i < columns.Count; i++)
                row[i] = ValueConverter.FromSql(reader.IsDBNull(i) ? null : reader.GetValue(i), columns[i]);
            rows.Add(row);
        }
        return rows;
    }

    public async Task InsertAsync(
        IReadOnlyList<SqlColumnInfo> columns, IReadOnlyList<object?> values, SqlTransaction tx, CancellationToken ct = default)
    {
        var names = string.Join(", ", columns.Select(c => Quote(c.Name)));
        var pars = string.Join(", ", columns.Select((_, i) => $"@p{i}"));
        await using var cmd = new SqlCommand($"INSERT INTO {QuotedName} ({names}) VALUES ({pars})", _connection, tx)
        {
            CommandTimeout = _timeout
        };
        for (var i = 0; i < columns.Count; i++) AddParameter(cmd, $"@p{i}", columns[i], values[i]);
        await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
    }

    public async Task<int> UpdateAsync(
        SqlColumnInfo key, object keyValue,
        IReadOnlyList<SqlColumnInfo> columns, IReadOnlyList<object?> values,
        SqlTransaction tx, CancellationToken ct = default)
    {
        var sets = string.Join(", ", columns.Select((c, i) => $"{Quote(c.Name)} = @p{i}"));
        await using var cmd = new SqlCommand($"UPDATE {QuotedName} SET {sets} WHERE {Quote(key.Name)} = @key", _connection, tx)
        {
            CommandTimeout = _timeout
        };
        for (var i = 0; i < columns.Count; i++) AddParameter(cmd, $"@p{i}", columns[i], values[i]);
        AddParameter(cmd, "@key", key, keyValue);
        return await cmd.ExecuteNonQueryAsync(ct).ConfigureAwait(false);
    }

    private static void AddParameter(SqlCommand cmd, string name, SqlColumnInfo column, object? value)
    {
        var p = cmd.Parameters.Add(name, column.DbType);
        if (column.Kind == ValueKind.Text) p.Size = column.CharLength;
        if (column.DbType == SqlDbType.Decimal)
        {
            p.Precision = column.Precision;
            p.Scale = column.Scale;
        }
        p.Value = ValueConverter.ToSqlParameter(value, column) ?? DBNull.Value;
    }

    /// <summary>Экранирует идентификатор так же, как QUOTENAME в T-SQL.</summary>
    public static string Quote(string identifier) => "[" + identifier.Replace("]", "]]") + "]";

    private static string DescribeConnectionError(SqlException ex)
    {
        var hint = ex.Number switch
        {
            18456 => "неверный логин или пароль",
            4060 => "база данных не существует или нет доступа",
            -2 => "истекло время ожидания",
            53 or -1 or 2 or 40 => "сервер не найден или недоступен",
            _ => null
        };
        return hint is null
            ? $"Не удалось подключиться к SQL Server: {ex.Message}"
            : $"Не удалось подключиться к SQL Server ({hint}): {ex.Message}";
    }
}
