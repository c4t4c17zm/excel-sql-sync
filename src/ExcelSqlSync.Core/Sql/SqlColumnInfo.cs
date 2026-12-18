using System.Data;

namespace ExcelSqlSync.Core.Sql;

/// <summary>Описание колонки таблицы SQL Server, прочитанное из sys.columns.</summary>
public sealed record SqlColumnInfo(
    string Name,
    string TypeName,
    int MaxLength,
    byte Precision,
    byte Scale,
    bool IsNullable,
    bool IsIdentity,
    bool IsComputed)
{
    /// <summary>Максимальная длина строки в символах; -1 — без ограничения (MAX).</summary>
    public int CharLength => MaxLength == -1
        ? -1
        : TypeName is "nvarchar" or "nchar" ? MaxLength / 2 : MaxLength;

    public ValueKind Kind => TypeName switch
    {
        "tinyint" or "smallint" or "int" or "bigint" => ValueKind.Integer,
        "decimal" or "numeric" or "money" or "smallmoney" => ValueKind.Decimal,
        "float" or "real" => ValueKind.Float,
        "bit" => ValueKind.Boolean,
        "date" => ValueKind.Date,
        "datetime" or "datetime2" or "smalldatetime" => ValueKind.DateTime,
        "char" or "varchar" or "nchar" or "nvarchar" or "text" or "ntext" => ValueKind.Text,
        "uniqueidentifier" => ValueKind.Guid,
        _ => ValueKind.Unsupported
    };

    public SqlDbType DbType => TypeName switch
    {
        "tinyint" => SqlDbType.TinyInt,
        "smallint" => SqlDbType.SmallInt,
        "int" => SqlDbType.Int,
        "bigint" => SqlDbType.BigInt,
        "decimal" or "numeric" => SqlDbType.Decimal,
        "money" => SqlDbType.Money,
        "smallmoney" => SqlDbType.SmallMoney,
        "float" => SqlDbType.Float,
        "real" => SqlDbType.Real,
        "bit" => SqlDbType.Bit,
        "date" => SqlDbType.Date,
        "datetime" => SqlDbType.DateTime,
        "datetime2" => SqlDbType.DateTime2,
        "smalldatetime" => SqlDbType.SmallDateTime,
        "char" => SqlDbType.Char,
        "varchar" => SqlDbType.VarChar,
        "nchar" => SqlDbType.NChar,
        "nvarchar" => SqlDbType.NVarChar,
        "text" => SqlDbType.Text,
        "ntext" => SqlDbType.NText,
        "uniqueidentifier" => SqlDbType.UniqueIdentifier,
        _ => SqlDbType.Variant
    };

    public override string ToString() => $"{Name} ({TypeName})";
}

/// <summary>Обобщённый вид значения, к которому приводятся данные Excel и SQL перед сравнением.</summary>
public enum ValueKind
{
    Text,
    Integer,
    Decimal,
    Float,
    Boolean,
    Date,
    DateTime,
    Guid,
    Unsupported
}
