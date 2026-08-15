//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

using System.Globalization;
using System.Reflection;
using System.Text;

using TUtility.Json.Extension;

namespace TExcel;

/// <summary>
/// CSV writer for single-sheet tabular exports.
/// </summary>
public sealed class CsvWriter : IExcelWriter
{
    private const int BufferSize = 65536;

    private readonly StreamWriter _writer;
    private bool _completed;
    private bool _disposed;
    private bool _sheetWritten;
    private List<(string Name, PropertyInfo Property, int Order, string? Format)>? _openSheetColumns;

    /// <inheritdoc />
    public TimeSpan? TimeZone { get; set; }

    /// <summary>
    /// Creates a CSV writer over the given stream.
    /// </summary>
    public CsvWriter(Stream stream, bool leaveOpen = false, bool emitBom = true)
    {
        ArgumentNullException.ThrowIfNull(stream);
        _writer = new StreamWriter(stream, new UTF8Encoding(emitBom), BufferSize, leaveOpen);
    }

    /// <summary>
    /// Creates a CSV writer for the given file path.
    /// </summary>
    public CsvWriter(string filePath, bool emitBom = true)
    {
        if (string.IsNullOrEmpty(filePath))
            throw new ArgumentNullException(nameof(filePath));

        var directory = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            Directory.CreateDirectory(directory);

        var stream = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None, BufferSize);
        _writer = new StreamWriter(stream, new UTF8Encoding(emitBom), BufferSize, leaveOpen: false);
    }

    /// <inheritdoc />
    public void WriteSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> data,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
        where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        if (typeof(IDictionary<string, object?>).IsAssignableFrom(typeof(T)))
        {
            WriteSheet(data.Cast<IDictionary<string, object?>>(), sheetName, printHeader, cancellationToken);
            return;
        }

        StartSheet();
        var columns = GetColumns<T>();
        _openSheetColumns = columns;

        if (printHeader)
            WriteRow(columns.Select(static column => column.Name));

        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();
            WriteRow(columns.Select(column => FormatCellValue(column.Property.GetValue(item), column.Format)));
        }
    }

    /// <inheritdoc />
    public async ValueTask WriteSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> data,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
        where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        if (typeof(IDictionary<string, object?>).IsAssignableFrom(typeof(T)))
        {
            await WriteSheetAsync(data.Cast<IDictionary<string, object?>>(), sheetName, printHeader, cancellationToken).ConfigureAwait(false);
            return;
        }

        StartSheet();
        var columns = GetColumns<T>();
        _openSheetColumns = columns;

        if (printHeader)
            await WriteRowAsync(columns.Select(static column => column.Name)).ConfigureAwait(false);

        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await WriteRowAsync(columns.Select(column => FormatCellValue(column.Property.GetValue(item), column.Format))).ConfigureAwait(false);
        }
    }

    /// <inheritdoc />
    public async ValueTask WriteSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IAsyncEnumerable<T> data,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
        where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        StartSheet();
        var columns = GetColumns<T>();
        _openSheetColumns = columns;

        if (printHeader)
            await WriteRowAsync(columns.Select(static column => column.Name)).ConfigureAwait(false);

        await foreach (var item in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            await WriteRowAsync(columns.Select(column => FormatCellValue(column.Property.GetValue(item), column.Format))).ConfigureAwait(false);
        }
    }

    /// <inheritdoc />
    public void AppendSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> data,
        CancellationToken cancellationToken = default)
        where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        if (_openSheetColumns == null)
            throw new InvalidOperationException("No open sheet to append to. Call WriteSheet first.");

        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();
            WriteRow(_openSheetColumns.Select(column => FormatCellValue(column.Property.GetValue(item), column.Format)));
        }
    }

    /// <inheritdoc />
    public async ValueTask AppendSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IEnumerable<T> data,
        CancellationToken cancellationToken = default)
        where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        if (_openSheetColumns == null)
            throw new InvalidOperationException("No open sheet to append to. Call WriteSheet first.");

        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();
            await WriteRowAsync(_openSheetColumns.Select(column => FormatCellValue(column.Property.GetValue(item), column.Format))).ConfigureAwait(false);
        }
    }

    /// <inheritdoc />
    public async ValueTask AppendSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(
        IAsyncEnumerable<T> data,
        CancellationToken cancellationToken = default)
        where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        if (_openSheetColumns == null)
            throw new InvalidOperationException("No open sheet to append to. Call WriteSheet first.");

        await foreach (var item in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            await WriteRowAsync(_openSheetColumns.Select(column => FormatCellValue(column.Property.GetValue(item), column.Format))).ConfigureAwait(false);
        }
    }

    /// <inheritdoc />
    public void WriteSheet(
        IEnumerable<IDictionary<string, object?>> data,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        StartSheet();
        string[]? columnNames = null;

        foreach (var row in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (columnNames == null)
            {
                columnNames = row.Keys.ToArray();
                if (printHeader)
                    WriteRow(columnNames);
            }

            WriteRow(columnNames.Select(name => FormatCellValue(row.TryGetValue(name, out var value) ? value : null)));
        }
    }

    /// <inheritdoc />
    public async ValueTask WriteSheetAsync(
        IEnumerable<IDictionary<string, object?>> data,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        StartSheet();
        string[]? columnNames = null;

        foreach (var row in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (columnNames == null)
            {
                columnNames = row.Keys.ToArray();
                if (printHeader)
                    await WriteRowAsync(columnNames).ConfigureAwait(false);
            }

            await WriteRowAsync(columnNames.Select(name => FormatCellValue(row.TryGetValue(name, out var value) ? value : null))).ConfigureAwait(false);
        }
    }

    /// <inheritdoc />
    public async ValueTask WriteSheetAsync(
        IAsyncEnumerable<IDictionary<string, object?>> data,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);

        StartSheet();
        string[]? columnNames = null;

        await foreach (var row in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            if (columnNames == null)
            {
                columnNames = row.Keys.ToArray();
                if (printHeader)
                    await WriteRowAsync(columnNames).ConfigureAwait(false);
            }

            await WriteRowAsync(columnNames.Select(name => FormatCellValue(row.TryGetValue(name, out var value) ? value : null))).ConfigureAwait(false);
        }
    }

    /// <inheritdoc />
    public void WriteSheet(
        IDictionary<string, IEnumerable<object?>> columns,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(columns);

        StartSheet();
        var columnNames = columns.Keys.ToArray();

        if (printHeader)
            WriteRow(columnNames);

        WriteColumnRows(columns, columnNames, cancellationToken);
    }

    /// <inheritdoc />
    public async ValueTask WriteSheetAsync(
        IDictionary<string, IEnumerable<object?>> columns,
        string sheetName = "Sheet1",
        bool printHeader = true,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(columns);

        StartSheet();
        var columnNames = columns.Keys.ToArray();

        if (printHeader)
            await WriteRowAsync(columnNames).ConfigureAwait(false);

        await WriteColumnRowsAsync(columns, columnNames, cancellationToken).ConfigureAwait(false);
    }

    /// <inheritdoc />
    public void Complete()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();

        _writer.Flush();
        _completed = true;
    }

    /// <inheritdoc />
    public async ValueTask CompleteAsync()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(CsvWriter));
        ThrowIfCompleted();

        await _writer.FlushAsync().ConfigureAwait(false);
        _completed = true;
    }

    /// <inheritdoc />
    public void Dispose()
    {
        if (_disposed)
            return;

        try
        {
            _writer.Flush();
        }
        catch
        {
        }

        _writer.Dispose();
        _disposed = true;
    }

    /// <inheritdoc />
    public ValueTask DisposeAsync()
    {
        Dispose();
        return ValueTask.CompletedTask;
    }

    private void StartSheet()
    {
        if (_sheetWritten)
            throw new InvalidOperationException("CSV writer supports a single sheet only.");

        _sheetWritten = true;
        _openSheetColumns = null;
    }

    private void ThrowIfCompleted()
    {
        if (_completed)
            throw new InvalidOperationException("Writer has been finalized, cannot continue writing");
    }

    private void WriteColumnRows(
        IDictionary<string, IEnumerable<object?>> columns,
        string[] columnNames,
        CancellationToken cancellationToken)
    {
        using var enumerators = new EnumeratorScope(columnNames.Select(name => columns[name].GetEnumerator()).ToArray());
        var hasMore = enumerators.Items.Select(static enumerator => enumerator.MoveNext()).ToArray();

        while (hasMore.Any(static value => value))
        {
            cancellationToken.ThrowIfCancellationRequested();
            WriteRow(columnNames.Select((_, index) => hasMore[index] ? FormatCellValue(enumerators.Items[index].Current) : string.Empty));

            for (var i = 0; i < hasMore.Length; i++)
                hasMore[i] = hasMore[i] && enumerators.Items[i].MoveNext();
        }
    }

    private async ValueTask WriteColumnRowsAsync(
        IDictionary<string, IEnumerable<object?>> columns,
        string[] columnNames,
        CancellationToken cancellationToken)
    {
        using var enumerators = new EnumeratorScope(columnNames.Select(name => columns[name].GetEnumerator()).ToArray());
        var hasMore = enumerators.Items.Select(static enumerator => enumerator.MoveNext()).ToArray();

        while (hasMore.Any(static value => value))
        {
            cancellationToken.ThrowIfCancellationRequested();
            await WriteRowAsync(columnNames.Select((_, index) => hasMore[index] ? FormatCellValue(enumerators.Items[index].Current) : string.Empty)).ConfigureAwait(false);

            for (var i = 0; i < hasMore.Length; i++)
                hasMore[i] = hasMore[i] && enumerators.Items[i].MoveNext();
        }
    }

    private void WriteRow(IEnumerable<string?> fields)
    {
        _writer.WriteLine(BuildCsvLine(fields));
    }

    private Task WriteRowAsync(IEnumerable<string?> fields)
    {
        return _writer.WriteLineAsync(BuildCsvLine(fields));
    }

    private string FormatCellValue(object? value, string? format = null)
    {
        if (value == null || value == DBNull.Value)
            return string.Empty;

        var type = value.GetType();

        if (type == typeof(string))
            return (string)value;

        if (type == typeof(DateTime))
        {
            var dateTime = ApplyTimeZone((DateTime)value);
            return string.IsNullOrEmpty(format)
                ? dateTime.ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture)
                : dateTime.ToString(format, CultureInfo.InvariantCulture);
        }

        if (type == typeof(DateTimeOffset))
        {
            var dateTimeOffset = (DateTimeOffset)value;
            return string.IsNullOrEmpty(format)
                ? dateTimeOffset.ToString("yyyy-MM-dd HH:mm:ss.fff zzz", CultureInfo.InvariantCulture)
                : dateTimeOffset.ToString(format, CultureInfo.InvariantCulture);
        }

        if (type == typeof(TimeSpan))
        {
            var timeSpan = (TimeSpan)value;
            return string.IsNullOrEmpty(format)
                ? timeSpan.ToString()
                : timeSpan.ToString(format, CultureInfo.InvariantCulture);
        }

        if (type == typeof(byte[]))
            return Convert.ToBase64String((byte[])value);

        if (type == typeof(double))
        {
            var doubleValue = (double)value;
            return doubleValue.ToString("G17", CultureInfo.InvariantCulture);
        }

        if (type == typeof(float))
        {
            var floatValue = (float)value;
            return floatValue.ToString("G9", CultureInfo.InvariantCulture);
        }

        if (type == typeof(decimal))
        {
            var decimalValue = (decimal)value;
            return decimalValue.ToString("G29", CultureInfo.InvariantCulture);
        }

        if (type == typeof(bool))
            return ((bool)value).ToString();

        if (type == typeof(char) || type == typeof(Guid) || type.IsEnum)
            return value.ToString() ?? string.Empty;

        if (!Excel.SupportExcel(type))
            return value.ToSystemTextJsonString() ?? string.Empty;

        return value is IFormattable formattable
            ? formattable.ToString(null, CultureInfo.InvariantCulture)
            : value.ToString() ?? string.Empty;
    }

    private DateTime ApplyTimeZone(DateTime dateTime)
    {
        if (TimeZone.HasValue)
        {
            return dateTime.Kind switch
            {
                DateTimeKind.Utc => dateTime + TimeZone.Value,
                DateTimeKind.Local => dateTime.ToUniversalTime() + TimeZone.Value,
                _ => dateTime + TimeZone.Value
            };
        }

        return dateTime.Kind == DateTimeKind.Utc ? dateTime.ToLocalTime() : dateTime;
    }

    private static string BuildCsvLine(IEnumerable<string?> fields)
    {
        var stringBuilder = new StringBuilder();
        var first = true;

        foreach (var field in fields)
        {
            if (!first)
                stringBuilder.Append(',');

            stringBuilder.Append(EscapeCsvField(field));
            first = false;
        }

        return stringBuilder.ToString();
    }

    /// <summary>
    /// 中和电子表格公式前缀后执行标准 CSV 引号转义，避免导出内容被当作公式执行。
    /// </summary>
    private static string EscapeCsvField(string? value)
    {
        if (string.IsNullOrEmpty(value))
            return string.Empty;

        value = NeutralizeSpreadsheetFormula(value);
        if (value.IndexOfAny([',', '"', '\r', '\n']) < 0)
            return value;

        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }

    /// <summary>
    /// 为危险公式前缀、前导空白绕过和控制字符添加文本标记，同时保留能够按不变区域性解析的合法正负数值。
    /// </summary>
    private static string NeutralizeSpreadsheetFormula(string value)
    {
        var prefixIndex = 0;
        while (prefixIndex < value.Length && value[prefixIndex] is ' ' or '\u00a0')
        {
            prefixIndex++;
        }

        var first = value[0];
        var prefix = prefixIndex < value.Length ? value[prefixIndex] : first;
        if (first is not ('\t' or '\r' or '\n') && prefix is not ('=' or '+' or '-' or '@'))
            return value;

        if (prefix is '+' or '-' &&
            decimal.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out _))
        {
            return value;
        }

        return $"'{value}";
    }

    private static List<(string Name, PropertyInfo Property, int Order, string? Format)> GetColumns<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>()
    {
        var type = typeof(T);
        var properties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance);
        var columns = new List<(string Name, PropertyInfo Property, int Order, string? Format)>(properties.Length);

        foreach (var prop in properties)
        {
            if (prop.GetIndexParameters().Length > 0)
                continue;

            var attr = prop.GetCustomAttribute<ExcelColumnAttribute>();
            if (attr?.Ignore == true)
                continue;

            var name = attr?.Name ?? prop.Name;
            var order = attr is not null && attr.Order >= 0 ? attr.Order : int.MaxValue;
            columns.Add((name, prop, order, attr?.Format));
        }

        columns.Sort(static (left, right) =>
        {
            var order = left.Order.CompareTo(right.Order);
            return order != 0 ? order : left.Property.MetadataToken.CompareTo(right.Property.MetadataToken);
        });
        return columns;
    }

    private readonly struct EnumeratorScope(IEnumerator<object?>[] items) : IDisposable
    {
        public IEnumerator<object?>[] Items { get; } = items;

        public void Dispose()
        {
            foreach (var item in Items)
                item.Dispose();
        }
    }
}
