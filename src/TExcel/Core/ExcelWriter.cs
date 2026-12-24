
#pragma warning disable CA1849

using System.Globalization;
using System.Reflection;
using System.Text;

using TExcel.Internal;

using TUtility.Extension;
using TUtility.Json.Extension;

namespace TExcel;

/// <summary>
/// Excel 文件写入器，用于将数据写入 OpenXML 格式的 Excel 文件（.xlsx）
/// </summary>
/// <remarks>
/// 该类实现了 IExcelWriter 接口，支持将强类型数据、字典数据或列集合写入 Excel 工作表。
/// 内部使用 ZipArchive 构建 Excel 文件结构，支持同步和异步写入操作。
/// </remarks>
public sealed class ExcelWriter : IExcelWriter
{
    /// <summary>
    /// 缓冲区大小（64KB）
    /// </summary>
    private const int BufferSize = 65536;

    /// <summary>
    /// 行批处理大小，每处理指定行数后刷新缓冲区
    /// </summary>
    private const int RowBatchSize = 1000;

    /// <summary>
    /// 输出流
    /// </summary>
    private readonly Stream _stream;

    /// <summary>
    /// 是否在释放时保持流打开
    /// </summary>
    private readonly bool _leaveOpen;

    /// <summary>
    /// 共享字符串表，用于存储 Excel 中的字符串值以减少文件大小
    /// </summary>
    private readonly SharedStringsTable _sharedStrings = new();

    /// <summary>
    /// 工作表信息列表
    /// </summary>
    private readonly List<SheetInfo> _sheets = [];

    /// <summary>
    /// 工作表文件名列表
    /// </summary>
    private readonly List<string> _sheetFiles = [];

    /// <summary>
    /// Zip 归档实例
    /// </summary>
    private ZipArchive? _zipArchive;

    /// <summary>
    /// 是否已完成写入
    /// </summary>
    private bool _completed;

    /// <summary>
    /// 是否已释放资源
    /// </summary>
    private bool _disposed;

    /// <summary>
    /// 当前打开的 Sheet 的 StreamWriter（保持打开以支持追加）
    /// </summary>
    private StreamWriter? _openSheetWriter;

    /// <summary>
    /// 当前打开的 Sheet 的底层 Stream
    /// </summary>
    private Stream? _openSheetStream;

    /// <summary>
    /// 当前打开的 Sheet 的行索引
    /// </summary>
    private int _openSheetRowIndex;

    /// <summary>
    /// 当前打开的 Sheet 的列信息
    /// </summary>
    private List<(string Name, PropertyInfo Property, int Order, string? Format)>? _openSheetColumns;

    private static readonly SearchValues<char> s_invalidSheetNameChars = SearchValues.Create(":\\/?*[]");

    /// <summary>
    /// 时区偏移量，用于将 DateTime 字段转换为指定时区的时间。
    /// 设置后，UTC 和 Unspecified 类型的 DateTime 将按此偏移量转换；Local 类型会先转为 UTC 再应用偏移量。
    /// 未设置时保持原有行为（UTC 自动转为服务器本地时间）。
    /// </summary>
    public TimeSpan? TimeZone { get; set; }

    /// <summary>
    /// 在单元格写出时按事件日期应用命名时区，优先于固定偏移且不改写源行。
    /// </summary>
    public TimeZoneInfo? NamedTimeZone { get; set; }

    /// <summary>
    /// 初始化 ExcelWriter 实例
    /// </summary>
    /// <param name="stream">输出流，Excel 内容将写入此流</param>
    /// <param name="leaveOpen">是否在释放时保持流打开，默认为 false</param>
    /// <exception cref="ArgumentNullException">stream 为 null 时抛出</exception>
    public ExcelWriter(Stream stream, bool leaveOpen = false)
    {
        _stream = stream ?? throw new ArgumentNullException(nameof(stream));
        _leaveOpen = leaveOpen;
        _zipArchive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen, Encoding.UTF8);
    }

    /// <summary>
    /// 初始化 ExcelWriter 实例
    /// </summary>
    /// <param name="filePath">Excel 文件路径</param>
    /// <exception cref="ArgumentNullException">filePath 为 null 或空字符串时抛出</exception>
    public ExcelWriter(string filePath)
    {
        if (string.IsNullOrEmpty(filePath))
            throw new ArgumentNullException(nameof(filePath));

        var directory = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            Directory.CreateDirectory(directory);

        _stream = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None, BufferSize);
        _leaveOpen = false;
        _zipArchive = new ZipArchive(_stream, ZipArchiveMode.Create, true, Encoding.UTF8);
    }

    /// <summary>
    /// 将强类型数据集合写入 Excel 工作表
    /// </summary>
    /// <typeparam name="T">数据类型，必须为引用类型</typeparam>
    /// <param name="data">要写入的数据集合</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    /// <exception cref="ArgumentNullException">data 为 null 时抛出</exception>
    /// <remarks>
    /// 如果 T 类型实现了 IDictionary&lt;string, object?&gt; 接口，将自动调用字典写入方法。
    /// 列信息通过反射获取，支持 ExcelColumnAttribute 特性自定义列名和顺序。
    /// </remarks>
    public void WriteSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(data);

        if (typeof(T) == typeof(IDictionary<string, object?>) || typeof(IDictionary<string, object?>).IsAssignableFrom(typeof(T)))
        {
            var dictData = data.Cast<IDictionary<string, object?>>();
            WriteSheet(dictData, sheetName, printHeader, cancellationToken);
            return;
        }

        var columns = Internal.ExcelColumnMetadata.GetColumns<T>();
        var sheetFileName = AddSheet(sheetName);

        WriteSheetInternal(data, columns, sheetFileName, printHeader, cancellationToken);
        SetTypedEnumColumns(columns, printHeader);
    }

    /// <summary>
    /// 异步将强类型数据集合写入 Excel 工作表
    /// </summary>
    /// <typeparam name="T">数据类型，必须为引用类型</typeparam>
    /// <param name="data">要写入的数据集合</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    public async ValueTask WriteSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(data);

        if (typeof(T) == typeof(IDictionary<string, object?>) || typeof(IDictionary<string, object?>).IsAssignableFrom(typeof(T)))
        {
            var dictData = data.Cast<IDictionary<string, object?>>();
            await WriteSheetAsync(dictData, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
            return;
        }

        var columns = Internal.ExcelColumnMetadata.GetColumns<T>();
        var sheetFileName = AddSheet(sheetName);

        await WriteSheetInternalAsync(data, columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
        SetTypedEnumColumns(columns, printHeader);
    }

    /// <summary>
    /// 异步将异步枚举强类型数据集合写入 Excel 工作表
    /// </summary>
    /// <typeparam name="T">数据类型，必须为引用类型</typeparam>
    /// <param name="data">要写入的异步枚举数据集合</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    public async ValueTask WriteSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IAsyncEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(data);

        var columns = Internal.ExcelColumnMetadata.GetColumns<T>();
        var sheetFileName = AddSheet(sheetName);

        await WriteSheetInternalAsync(data, columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
        SetTypedEnumColumns(columns, printHeader);
    }

    /// <summary>按调用方提供的固定列投影流式写入实体，避免为每行创建字典。</summary>
    public async ValueTask WriteProjectedSheetAsync<T>(IEnumerable<T> data,
        IReadOnlyList<(string Name, Func<T, object?> Getter)> columns,
        string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);
        ArgumentNullException.ThrowIfNull(columns);

        var sheetFileName = AddSheet(sheetName);
        await WriteProjectedSheetInternalAsync(data, columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>按调用方提供的固定列投影异步写入实体，保持单行流式占用。</summary>
    public async ValueTask WriteProjectedSheetAsync<T>(IAsyncEnumerable<T> data,
        IReadOnlyList<(string Name, Func<T, object?> Getter)> columns,
        string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(data);
        ArgumentNullException.ThrowIfNull(columns);

        var sheetFileName = AddSheet(sheetName);
        await WriteProjectedSheetInternalAsync(data, columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// 将字典数据集合写入 Excel 工作表
    /// </summary>
    /// <param name="data">要写入的字典数据集合，每个字典代表一行数据</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    /// <remarks>
    /// 列名从第一个字典的键中获取，后续行的键应与第一行保持一致。
    /// </remarks>
    public void WriteSheet(IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(data);

        var sheetFileName = AddSheet(sheetName);

        WriteDictionarySheetInternal(data, sheetFileName, printHeader, cancellationToken);
    }

    /// <summary>
    /// 异步将字典数据集合写入 Excel 工作表
    /// </summary>
    /// <param name="data">要写入的字典数据集合，每个字典代表一行数据</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    public async ValueTask WriteSheetAsync(IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(data);

        var sheetFileName = AddSheet(sheetName);

        await WriteDictionarySheetInternalAsync(data, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将异步枚举字典数据集合写入 Excel 工作表
    /// </summary>
    /// <param name="data">要写入的异步枚举字典数据集合，每个字典代表一行数据</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    public async ValueTask WriteSheetAsync(IAsyncEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(data);

        var sheetFileName = AddSheet(sheetName);

        await WriteDictionarySheetInternalAsync(data, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// 将列集合写入 Excel 工作表
    /// </summary>
    /// <param name="columns">列集合，键为列名，值为该列的数据枚举</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    /// <remarks>
    /// 各列的行数可以不同，较短的列将在对应单元格填充空值。
    /// </remarks>
    public void WriteSheet(IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(columns);

        var sheetFileName = AddSheet(sheetName);

        WriteColumnsSheetInternal(columns, sheetFileName, printHeader, cancellationToken);
    }

    /// <summary>
    /// 异步将列集合写入 Excel 工作表
    /// </summary>
    /// <param name="columns">列集合，键为列名，值为该列的数据枚举</param>
    /// <param name="sheetName">工作表名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列标题行，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    public async ValueTask WriteSheetAsync(IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        ArgumentNullException.ThrowIfNull(columns);

        var sheetFileName = AddSheet(sheetName);

        await WriteColumnsSheetInternalAsync(columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// 完成写入操作，写入 Excel 文件的元数据和结构文件
    /// </summary>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    /// <remarks>
    /// 调用此方法后，将无法再写入新的工作表。必须调用此方法或 Dispose 方法来完成 Excel 文件的构建。
    /// </remarks>
    public void Complete()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        CloseOpenSheet();
        WriteFinalFiles();
        _completed = true;
    }

    /// <summary>
    /// 异步完成写入操作，写入 Excel 文件的元数据和结构文件
    /// </summary>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="ObjectDisposedException">写入器已释放时抛出</exception>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    public async ValueTask CompleteAsync()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        await CloseOpenSheetAsync().ConfigureAwait(false);
        await WriteFinalFilesAsync().ConfigureAwait(false);
        _completed = true;
    }

    /// <summary>
    /// 释放资源
    /// </summary>
    /// <remarks>
    /// 如果尚未调用 Complete 方法，将自动调用以确保文件完整性。
    /// 根据 _leaveOpen 设置决定是否关闭底层流。
    /// </remarks>
    public void Dispose()
    {
        if (_disposed)
            return;

        if (!_completed)
        {
            try
            {
                CloseOpenSheet();
                WriteFinalFiles();
            }
            catch
            {
            }
        }
        else
        {
            CloseOpenSheet();
        }

        _zipArchive?.Dispose();
        _zipArchive = null;

        if (!_leaveOpen)
            _stream?.Dispose();

        _disposed = true;
    }

    /// <summary>
    /// 异步释放资源
    /// </summary>
    public ValueTask DisposeAsync()
    {
        Dispose();
        return ValueTask.CompletedTask;
    }

    private string AddSheet(string sheetName, bool hidden = false)
    {
        ValidateSheetName(sheetName);

        if (_sheets.Any(sheet => sheet.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"Sheet name '{sheetName}' already exists", nameof(sheetName));

        var sheetIndex = _sheets.Count;
        var sheetFileName = $"sheet{sheetIndex + 1}.xml";
        _sheets.Add(new SheetInfo(sheetName, sheetIndex) { IsHidden = hidden });
        _sheetFiles.Add(sheetFileName);
        return sheetFileName;
    }

    private static void ValidateSheetName(string sheetName)
    {
        ArgumentNullException.ThrowIfNull(sheetName);

        if (sheetName.Length == 0)
            throw new ArgumentException("Sheet name cannot be empty", nameof(sheetName));

        if (sheetName.Length > 31)
            throw new ArgumentException("Sheet name cannot exceed 31 characters", nameof(sheetName));

        if (sheetName[0] == '\'' || sheetName[^1] == '\'')
            throw new ArgumentException("Sheet name cannot start or end with apostrophe", nameof(sheetName));

        var invalidIndex = sheetName.AsSpan().IndexOfAny(s_invalidSheetNameChars);
        if (invalidIndex >= 0)
            throw new ArgumentException($"Sheet name contains invalid character '{sheetName[invalidIndex]}'", nameof(sheetName));
    }

    private static void ValidateColumnCount(int columnCount)
    {
        if (columnCount > Internal.CellReferenceHelper.MaxColumnCount)
            throw new ArgumentOutOfRangeException(nameof(columnCount), $"Column count cannot exceed {Internal.CellReferenceHelper.MaxColumnCount}");
    }

    /// <summary>
    /// 追加实体数据到最近写入的 Sheet（不写入列头）
    /// </summary>
    /// <typeparam name="T">数据类型</typeparam>
    /// <param name="data">要追加的数据集合</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <exception cref="InvalidOperationException">没有已打开的 Sheet 时抛出</exception>
    public void AppendSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, CancellationToken cancellationToken = default) where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        if (_openSheetWriter == null || _openSheetColumns == null)
            throw new InvalidOperationException("No open sheet to append to. Call WriteSheet first.");

        var columns = _openSheetColumns;
        var rowIndex = _openSheetRowIndex;
        var columnCount = columns.Count;
        var stringBuilder = new StringBuilder(BufferSize);
        var batchCount = 0;

        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var value = columns[col].Property.GetValueFast(item);
                AppendCellValue(stringBuilder, rowIndex, col, value, columns[col].Format);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                _openSheetWriter.Write(stringBuilder);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        _openSheetWriter.Write(stringBuilder);
        _openSheetRowIndex = rowIndex;
    }

    /// <summary>
    /// 异步追加实体数据到最近写入的 Sheet（不写入列头）
    /// </summary>
    /// <typeparam name="T">数据类型</typeparam>
    /// <param name="data">要追加的数据集合</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="InvalidOperationException">没有已打开的 Sheet 时抛出</exception>
    public async ValueTask AppendSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, CancellationToken cancellationToken = default) where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        if (_openSheetWriter == null || _openSheetColumns == null)
            throw new InvalidOperationException("No open sheet to append to. Call WriteSheet first.");

        var columns = _openSheetColumns;
        var rowIndex = _openSheetRowIndex;
        var columnCount = columns.Count;
        var stringBuilder = new StringBuilder(BufferSize);
        var batchCount = 0;

        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var value = columns[col].Property.GetValueFast(item);
                AppendCellValue(stringBuilder, rowIndex, col, value, columns[col].Format);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
    }

    /// <summary>
    /// 异步追加异步枚举实体数据到最近写入的 Sheet（不写入列头）
    /// </summary>
    /// <typeparam name="T">数据类型</typeparam>
    /// <param name="data">要追加的异步枚举数据集合</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    /// <exception cref="InvalidOperationException">没有已打开的 Sheet 时抛出</exception>
    public async ValueTask AppendSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IAsyncEnumerable<T> data, CancellationToken cancellationToken = default) where T : class
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();

        if (_openSheetWriter == null || _openSheetColumns == null)
            throw new InvalidOperationException("No open sheet to append to. Call WriteSheet first.");

        var columns = _openSheetColumns;
        var rowIndex = _openSheetRowIndex;
        var columnCount = columns.Count;
        var stringBuilder = new StringBuilder(BufferSize);
        var batchCount = 0;

        await foreach (var item in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var value = columns[col].Property.GetValueFast(item);
                AppendCellValue(stringBuilder, rowIndex, col, value, columns[col].Format);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
    }

    /// <summary>
    /// 关闭当前打开的 Sheet（写入 WorksheetEnd 并释放资源）
    /// </summary>
    private void CloseOpenSheet()
    {
        if (_openSheetWriter != null)
        {
            _openSheetWriter.Write(BuildWorksheetEnd());
            _openSheetWriter.Dispose();
            _openSheetWriter = null;
        }

        if (_openSheetStream != null)
        {
            _openSheetStream.Dispose();
            _openSheetStream = null;
        }

        _openSheetRowIndex = 0;
        _openSheetColumns = null;
        _openSheetEnumColumns.Clear();
    }

    /// <summary>
    /// 异步关闭当前打开的 Sheet
    /// </summary>
    private async ValueTask CloseOpenSheetAsync()
    {
        if (_openSheetWriter != null)
        {
            await _openSheetWriter.WriteAsync(BuildWorksheetEnd()).ConfigureAwait(false);
            await _openSheetWriter.DisposeAsync().ConfigureAwait(false);
            _openSheetWriter = null;
        }

        if (_openSheetStream != null)
        {
            await _openSheetStream.DisposeAsync().ConfigureAwait(false);
            _openSheetStream = null;
        }

        _openSheetRowIndex = 0;
        _openSheetColumns = null;
        _openSheetEnumColumns.Clear();
    }

    /// <summary>
    /// 检查写入器是否已完成，如果已完成则抛出异常
    /// </summary>
    /// <exception cref="InvalidOperationException">写入器已完成时抛出</exception>
    private void ThrowIfCompleted()
    {
        if (_completed)
            throw new InvalidOperationException("Writer has been finalized, cannot continue writing");
    }

    /// <summary>每种枚举只保存一份名称列表，避免长列表超过 Excel 内联校验的长度限制。</summary>
    private readonly Dictionary<Type, (string Name, List<string> Values)> _enumLists = [];

    /// <summary>标志枚举按已出现的文本去重，保留实际使用的组合值且避免生成全部组合。</summary>
    private readonly Dictionary<Type, HashSet<string>> _flagEnumValues = [];

    /// <summary>同一标志枚举取值只转换一次文本，避免每个重复单元格重新分配组合字符串。</summary>
    private readonly Dictionary<Enum, string> _flagEnumTexts = [];

    /// <summary>枚举单元格通过哈希查找复用当前列校验，关闭工作表时再按列号统一输出。</summary>
    private readonly Dictionary<int, (Type Type, bool AllowBlank, int FirstRow)> _openSheetEnumColumns = [];

    /// <summary>无表头导出从首行开始校验，包含表头时跳过首行。</summary>
    private int _openSheetFirstDataRow = 2;

    /// <summary>最终生成的选项表名称根据业务表名称避让，供命名区域引用。</summary>
    private string? _enumOptionsSheetName;

    /// <summary>为当前工作表指定枚举列；字典、空模板和本地化表头可显式提供列的真实类型。</summary>
    /// <param name="columnIndex">从零开始的列索引。</param>
    /// <param name="enumType">枚举或可空枚举类型。</param>
    /// <param name="allowBlank">是否允许清空单元格。</param>
    /// <param name="firstDataRow">从一开始的数据行号，校验一直覆盖至工作表末行。</param>
    public void SetEnumColumn(int columnIndex, Type enumType, bool allowBlank = true, int firstDataRow = 2)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelWriter));
        ThrowIfCompleted();
        ArgumentNullException.ThrowIfNull(enumType);
        if (_openSheetWriter == null)
            throw new InvalidOperationException("请先写入工作表，再设置枚举列。");
        if ((uint)columnIndex >= CellReferenceHelper.MaxColumnCount)
            throw new ArgumentOutOfRangeException(nameof(columnIndex));
        if (firstDataRow < 1 || firstDataRow > CellReferenceHelper.MaxRowCount)
            throw new ArgumentOutOfRangeException(nameof(firstDataRow));

        enumType = Nullable.GetUnderlyingType(enumType) ?? enumType;
        if (!enumType.IsEnum)
            throw new ArgumentException("列类型必须为枚举。", nameof(enumType));
        if (_openSheetEnumColumns.TryGetValue(columnIndex, out var existing) && existing.Type != enumType)
            throw new ArgumentException("同一列不能使用不同的枚举类型。", nameof(enumType));
        if (!_enumLists.ContainsKey(enumType))
        {
            var values = Enum.GetNames(enumType);
            if (values.Length == 0)
                return;
            ValidateColumnCount(_enumLists.Count + 1);
            _enumLists.Add(enumType, ($"_TExcelEnum{_enumLists.Count + 1}", new List<string>(values)));
            if (enumType.IsDefined(typeof(FlagsAttribute), inherit: false))
                _flagEnumValues.Add(enumType, new HashSet<string>(values, StringComparer.Ordinal));
        }

        _openSheetEnumColumns[columnIndex] = (enumType, allowBlank, firstDataRow);
    }

    /// <summary>依据声明类型补齐空集合和全部为空的可空枚举列，不依赖首条数据推断。</summary>
    private void SetTypedEnumColumns(List<(string Name, PropertyInfo Property, int Order, string? Format)> columns, bool printHeader)
    {
        for (var i = 0; i < columns.Count; i++)
        {
            var type = columns[i].Property.PropertyType;
            var nullableType = Nullable.GetUnderlyingType(type);
            if ((nullableType ?? type).IsEnum)
                SetEnumColumn(i, type, allowBlank: nullableType != null, firstDataRow: printHeader ? 2 : 1);
        }
    }

    /// <summary>在数据区域之后输出列表校验，使用命名区域跨表引用并保留新增行的下拉选择。</summary>
    private string BuildWorksheetEnd()
    {
        if (_openSheetEnumColumns.Count == 0)
            return OpenXmlConstants.WorksheetEnd;

        var builder = new StringBuilder("</sheetData><dataValidations count=\"");
        builder.Append(_openSheetEnumColumns.Count).Append("\">");
        foreach (var column in _openSheetEnumColumns.OrderBy(static column => column.Key))
        {
            var name = CellReferenceHelper.GetColumnName(column.Key);
            builder.Append("<dataValidation type=\"list\" errorStyle=\"stop\" showDropDown=\"0\" showErrorMessage=\"1\" allowBlank=\"")
                .Append(column.Value.AllowBlank ? '1' : '0')
                .Append("\" errorTitle=\"枚举值无效\" error=\"请选择下拉列表中的值。\" sqref=\"")
                .Append(name).Append(column.Value.FirstRow).Append(':').Append(name).Append(CellReferenceHelper.MaxRowCount)
                .Append("\"><formula1>").Append(_enumLists[column.Value.Type].Name).Append("</formula1></dataValidation>");
        }
        return builder.Append("</dataValidations></worksheet>").ToString();
    }

    /// <summary>创建独立隐藏选项表，并使用共享字符串保持枚举名称与导出文本一致。</summary>
    private (ZipArchiveEntry Entry, StringBuilder Content)? CreateEnumOptionsSheet()
    {
        if (_enumLists.Count == 0)
            return null;

        var name = "_TExcelEnums";
        for (var suffix = 1; _sheets.Any(sheet => sheet.Name.Equals(name, StringComparison.OrdinalIgnoreCase)); suffix++)
            name = $"_TExcelEnums{suffix}";
        _enumOptionsSheetName = name;
        var fileName = AddSheet(name, hidden: true);
        var lists = _enumLists.Values.ToArray();
        var builder = new StringBuilder(OpenXmlConstants.XmlDeclaration);
        builder.Append(OpenXmlConstants.WorksheetStart);
        var rowCount = lists.Max(list => list.Values.Count);
        for (var row = 0; row < rowCount; row++)
        {
            AppendRowStart(builder, row);
            for (var col = 0; col < lists.Length; col++)
            {
                if (row < lists[col].Values.Count)
                    AppendSharedStringCell(builder, row, col, _sharedStrings.GetOrAdd(lists[col].Values[row]));
            }
            AppendRowEnd(builder);
        }
        builder.Append(OpenXmlConstants.WorksheetEnd);
        return (_zipArchive!.CreateEntry("xl/worksheets/" + fileName, OpenXmlConstants.EntryCompression), builder);
    }

    /// <summary>同步完成时先生成选项表，写入缓冲按实际内容缩小，避免小表分配完整业务缓冲。</summary>
    private void WriteEnumOptionsSheet()
    {
        if (CreateEnumOptionsSheet() is not { } sheet)
            return;
        using var stream = sheet.Entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, Math.Min(BufferSize, sheet.Content.Length), true);
        writer.Write(sheet.Content);
    }

    /// <summary>异步保存选项表时按内容大小设置缓冲，同时支持不能同步写入的调用方流。</summary>
    private async ValueTask WriteEnumOptionsSheetAsync()
    {
        if (CreateEnumOptionsSheet() is not { } sheet)
            return;
        var stream = sheet.Entry.Open();
        await using var streamScope = stream.ConfigureAwait(false);
        var writer = new StreamWriter(stream, Encoding.UTF8, Math.Min(BufferSize, sheet.Content.Length), true);
        await using var writerScope = writer.ConfigureAwait(false);
        await writer.WriteAsync(sheet.Content).ConfigureAwait(false);
    }

    /// <summary>用工作簿命名区域连接业务列和隐藏选项，避免内联列表的长度及分隔符限制。</summary>
    private void AppendEnumDefinedNames(StringBuilder builder)
    {
        if (_enumOptionsSheetName == null)
            return;
        builder.Append("<definedNames>");
        var col = 0;
        foreach (var list in _enumLists.Values)
        {
            var column = CellReferenceHelper.GetColumnName(col++);
            builder.Append("<definedName name=\"").Append(list.Name).Append("\">'")
                .Append(_enumOptionsSheetName).Append("'!$").Append(column).Append("$1:$")
                .Append(column).Append('$').Append(list.Values.Count).Append("</definedName>");
        }
        builder.Append("</definedNames>");
    }

    /// <summary>
    /// 内部方法：将强类型数据写入工作表
    /// </summary>
    /// <typeparam name="T">数据类型</typeparam>
    /// <param name="data">数据集合</param>
    /// <param name="columns">列信息</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private void WriteSheetInternal<T>(IEnumerable<T> data, List<(string Name, PropertyInfo Property, int Order, string? Format)> columns, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        var columnCount = columns.Count;
        ValidateColumnCount(columnCount);

        if (printHeader)
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var columnName = columns[col].Name;
                var stringIndex = _sharedStrings.GetOrAdd(columnName);
                AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;
        }

        var batchCount = 0;
        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var value = columns[col].Property.GetValueFast(item);
                AppendCellValue(stringBuilder, rowIndex, col, value, columns[col].Format);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                _openSheetWriter.Write(stringBuilder);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        _openSheetWriter.Write(stringBuilder);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = columns;
    }

    /// <summary>
    /// 内部方法：异步将强类型数据写入工作表
    /// </summary>
    /// <typeparam name="T">数据类型</typeparam>
    /// <param name="data">数据集合</param>
    /// <param name="columns">列信息</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private async ValueTask WriteSheetInternalAsync<T>(IEnumerable<T> data, List<(string Name, PropertyInfo Property, int Order, string? Format)> columns, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        var columnCount = columns.Count;
        ValidateColumnCount(columnCount);

        if (printHeader)
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var columnName = columns[col].Name;
                var stringIndex = _sharedStrings.GetOrAdd(columnName);
                AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;
        }

        var batchCount = 0;
        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var value = columns[col].Property.GetValueFast(item);
                AppendCellValue(stringBuilder, rowIndex, col, value, columns[col].Format);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = columns;
    }

    /// <summary>
    /// 内部方法：异步将异步枚举强类型数据写入工作表
    /// </summary>
    /// <typeparam name="T">数据类型</typeparam>
    /// <param name="data">异步枚举数据集合</param>
    /// <param name="columns">列信息</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private async ValueTask WriteSheetInternalAsync<T>(IAsyncEnumerable<T> data, List<(string Name, PropertyInfo Property, int Order, string? Format)> columns, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        var columnCount = columns.Count;
        ValidateColumnCount(columnCount);

        if (printHeader)
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var columnName = columns[col].Name;
                var stringIndex = _sharedStrings.GetOrAdd(columnName);
                AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;
        }

        var batchCount = 0;
        await foreach (var item in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
            {
                var value = columns[col].Property.GetValueFast(item);
                AppendCellValue(stringBuilder, rowIndex, col, value, columns[col].Format);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = columns;
    }

    private async ValueTask WriteProjectedSheetInternalAsync<T>(IEnumerable<T> data,
        IReadOnlyList<(string Name, Func<T, object?> Getter)> columns,
        string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        var columnCount = columns.Count;
        ValidateColumnCount(columnCount);
        if (printHeader)
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
                AppendSharedStringCell(stringBuilder, rowIndex, col, _sharedStrings.GetOrAdd(columns[col].Name));
            AppendRowEnd(stringBuilder);
            rowIndex++;
        }

        var batchCount = 0;
        foreach (var item in data)
        {
            cancellationToken.ThrowIfCancellationRequested();
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
                AppendCellValue(stringBuilder, rowIndex, col, columns[col].Getter(item));
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    private async ValueTask WriteProjectedSheetInternalAsync<T>(IAsyncEnumerable<T> data,
        IReadOnlyList<(string Name, Func<T, object?> Getter)> columns,
        string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        var columnCount = columns.Count;
        ValidateColumnCount(columnCount);
        if (printHeader)
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
                AppendSharedStringCell(stringBuilder, rowIndex, col, _sharedStrings.GetOrAdd(columns[col].Name));
            AppendRowEnd(stringBuilder);
            rowIndex++;
        }

        var batchCount = 0;
        await foreach (var item in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnCount; col++)
                AppendCellValue(stringBuilder, rowIndex, col, columns[col].Getter(item));
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    /// <summary>
    /// 内部方法：将字典数据写入工作表
    /// </summary>
    /// <param name="data">字典数据集合</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private void WriteDictionarySheetInternal(IEnumerable<IDictionary<string, object?>> data, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        string[]? columnNames = null;
        var batchCount = 0;

        foreach (var row in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (columnNames == null)
            {
                columnNames = row.Keys.ToArray();
                var columnCount = columnNames.Length;
                ValidateColumnCount(columnCount);

                if (printHeader)
                {
                    AppendRowStart(stringBuilder, rowIndex);
                    for (var col = 0; col < columnCount; col++)
                    {
                        var stringIndex = _sharedStrings.GetOrAdd(columnNames[col]);
                        AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
                    }
                    AppendRowEnd(stringBuilder);
                    rowIndex++;
                }
            }

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnNames.Length; col++)
            {
                var value = row.TryGetValue(columnNames[col], out var cellValue) ? cellValue : null;
                AppendCellValue(stringBuilder, rowIndex, col, value);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                _openSheetWriter.Write(stringBuilder);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        _openSheetWriter.Write(stringBuilder);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    /// <summary>
    /// 内部方法：异步将字典数据写入工作表
    /// </summary>
    /// <param name="data">字典数据集合</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private async ValueTask WriteDictionarySheetInternalAsync(IEnumerable<IDictionary<string, object?>> data, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        string[]? columnNames = null;
        var batchCount = 0;

        foreach (var row in data)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (columnNames == null)
            {
                columnNames = row.Keys.ToArray();
                var columnCount = columnNames.Length;
                ValidateColumnCount(columnCount);

                if (printHeader)
                {
                    AppendRowStart(stringBuilder, rowIndex);
                    for (var col = 0; col < columnCount; col++)
                    {
                        var stringIndex = _sharedStrings.GetOrAdd(columnNames[col]);
                        AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
                    }
                    AppendRowEnd(stringBuilder);
                    rowIndex++;
                }
            }

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnNames.Length; col++)
            {
                var value = row.TryGetValue(columnNames[col], out var cellValue) ? cellValue : null;
                AppendCellValue(stringBuilder, rowIndex, col, value);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    /// <summary>
    /// 内部方法：异步将异步枚举字典数据写入工作表
    /// </summary>
    /// <param name="data">异步枚举字典数据集合</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private async ValueTask WriteDictionarySheetInternalAsync(IAsyncEnumerable<IDictionary<string, object?>> data, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var rowIndex = 0;
        string[]? columnNames = null;
        var batchCount = 0;

        await foreach (var row in data.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            if (columnNames == null)
            {
                columnNames = row.Keys.ToArray();
                var columnCount = columnNames.Length;
                ValidateColumnCount(columnCount);

                if (printHeader)
                {
                    AppendRowStart(stringBuilder, rowIndex);
                    for (var col = 0; col < columnCount; col++)
                    {
                        var stringIndex = _sharedStrings.GetOrAdd(columnNames[col]);
                        AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
                    }
                    AppendRowEnd(stringBuilder);
                    rowIndex++;
                }
            }

            AppendRowStart(stringBuilder, rowIndex);
            for (var col = 0; col < columnNames.Length; col++)
            {
                var value = row.TryGetValue(columnNames[col], out var cellValue) ? cellValue : null;
                AppendCellValue(stringBuilder, rowIndex, col, value);
            }
            AppendRowEnd(stringBuilder);
            rowIndex++;

            if (++batchCount >= RowBatchSize)
            {
                await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                stringBuilder.Clear();
                batchCount = 0;
            }
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    /// <summary>
    /// 内部方法：将列集合写入工作表
    /// </summary>
    /// <param name="columns">列集合</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private void WriteColumnsSheetInternal(IDictionary<string, IEnumerable<object?>> columns, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var columnNames = columns.Keys.ToArray();
        var columnCount = columnNames.Length;
        ValidateColumnCount(columnCount);
        var enumerators = new IEnumerator<object?>?[columnCount];
        var hasMore = new bool[columnCount];
        var anyHasMore = false;

        var rowIndex = 0;
        var batchCount = 0;

        try
        {
            for (var i = 0; i < columnCount; i++)
            {
                enumerators[i] = columns[columnNames[i]].GetEnumerator();
                hasMore[i] = enumerators[i]!.MoveNext();
                anyHasMore |= hasMore[i];
            }

            if (printHeader)
            {
                AppendRowStart(stringBuilder, rowIndex);
                for (var col = 0; col < columnCount; col++)
                {
                    var stringIndex = _sharedStrings.GetOrAdd(columnNames[col]);
                    AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
                }
                AppendRowEnd(stringBuilder);
                rowIndex++;
            }

            while (anyHasMore)
            {
                cancellationToken.ThrowIfCancellationRequested();

                AppendRowStart(stringBuilder, rowIndex);
                for (var col = 0; col < columnCount; col++)
                {
                    var value = hasMore[col] ? enumerators[col]!.Current : null;
                    AppendCellValue(stringBuilder, rowIndex, col, value);
                }
                AppendRowEnd(stringBuilder);
                rowIndex++;

                anyHasMore = false;
                for (var i = 0; i < columnCount; i++)
                {
                    if (hasMore[i])
                    {
                        hasMore[i] = enumerators[i]!.MoveNext();
                        anyHasMore |= hasMore[i];
                    }
                }

                if (++batchCount >= RowBatchSize)
                {
                    _openSheetWriter.Write(stringBuilder);
                    stringBuilder.Clear();
                    batchCount = 0;
                }
            }
        }
        finally
        {
            foreach (var enumerator in enumerators)
                enumerator?.Dispose();
        }

        _openSheetWriter.Write(stringBuilder);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    /// <summary>
    /// 内部方法：异步将列集合写入工作表
    /// </summary>
    /// <param name="columns">列集合</param>
    /// <param name="sheetFileName">工作表文件名</param>
    /// <param name="printHeader">是否写入标题行</param>
    /// <param name="cancellationToken">取消令牌</param>
    private async ValueTask WriteColumnsSheetInternalAsync(IDictionary<string, IEnumerable<object?>> columns, string sheetFileName, bool printHeader, CancellationToken cancellationToken)
    {
        CloseOpenSheet();
        _openSheetFirstDataRow = printHeader ? 2 : 1;

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, OpenXmlConstants.EntryCompression);
        _openSheetStream = entry.Open();
        _openSheetWriter = new StreamWriter(_openSheetStream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(BufferSize);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetStart);

        var columnNames = columns.Keys.ToArray();
        var columnCount = columnNames.Length;
        ValidateColumnCount(columnCount);
        var enumerators = new IEnumerator<object?>?[columnCount];
        var hasMore = new bool[columnCount];
        var anyHasMore = false;

        var rowIndex = 0;
        var batchCount = 0;

        try
        {
            for (var i = 0; i < columnCount; i++)
            {
                enumerators[i] = columns[columnNames[i]].GetEnumerator();
                hasMore[i] = enumerators[i]!.MoveNext();
                anyHasMore |= hasMore[i];
            }

            if (printHeader)
            {
                AppendRowStart(stringBuilder, rowIndex);
                for (var col = 0; col < columnCount; col++)
                {
                    var stringIndex = _sharedStrings.GetOrAdd(columnNames[col]);
                    AppendSharedStringCell(stringBuilder, rowIndex, col, stringIndex);
                }
                AppendRowEnd(stringBuilder);
                rowIndex++;
            }

            while (anyHasMore)
            {
                cancellationToken.ThrowIfCancellationRequested();

                AppendRowStart(stringBuilder, rowIndex);
                for (var col = 0; col < columnCount; col++)
                {
                    var value = hasMore[col] ? enumerators[col]!.Current : null;
                    AppendCellValue(stringBuilder, rowIndex, col, value);
                }
                AppendRowEnd(stringBuilder);
                rowIndex++;

                anyHasMore = false;
                for (var i = 0; i < columnCount; i++)
                {
                    if (hasMore[i])
                    {
                        hasMore[i] = enumerators[i]!.MoveNext();
                        anyHasMore |= hasMore[i];
                    }
                }

                if (++batchCount >= RowBatchSize)
                {
                    await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
                    stringBuilder.Clear();
                    batchCount = 0;
                }
            }
        }
        finally
        {
            foreach (var enumerator in enumerators)
                enumerator?.Dispose();
        }

        await _openSheetWriter.WriteAsync(stringBuilder, cancellationToken).ConfigureAwait(false);
        _openSheetRowIndex = rowIndex;
        _openSheetColumns = null;
    }

    /// <summary>
    /// 写入 Excel 文件的最终文件（元数据和结构文件）
    /// </summary>
    /// <remarks>
    /// 包括：[Content_Types].xml、_rels/.rels、xl/_rels/workbook.xml.rels、xl/workbook.xml、xl/sharedStrings.xml
    /// </remarks>
    private void WriteFinalFiles()
    {
        WriteEnumOptionsSheet();
        WriteContentTypes();
        WriteRels();
        WriteWorkbook();
        WriteWorkbookRels();
        WriteStyles();
        WriteSharedStrings();
    }

    /// <summary>
    /// 异步写入 Excel 文件的最终文件（元数据和结构文件）
    /// </summary>
    private async ValueTask WriteFinalFilesAsync()
    {
        await WriteEnumOptionsSheetAsync().ConfigureAwait(false);
        await WriteContentTypesAsync().ConfigureAwait(false);
        await WriteRelsAsync().ConfigureAwait(false);
        await WriteWorkbookAsync().ConfigureAwait(false);
        await WriteWorkbookRelsAsync().ConfigureAwait(false);
        await WriteStylesAsync().ConfigureAwait(false);
        await WriteSharedStringsAsync().ConfigureAwait(false);
    }

    /// <summary>按已登记工作表及字符串表生成同一份部件类型事实，同步和异步只负责写出。</summary>
    private StringBuilder BuildContentTypes()
    {
        var stringBuilder = new StringBuilder(1024);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.TypesStart);
        stringBuilder.Append(Internal.OpenXmlConstants.DefaultContentTypes);
        stringBuilder.Append(Internal.OpenXmlConstants.OverrideWorkbook);

        if (_sharedStrings.Count > 0)
            stringBuilder.Append(Internal.OpenXmlConstants.OverrideSharedStrings);

        stringBuilder.Append(Internal.OpenXmlConstants.OverrideStyles);

        foreach (var sheetFile in _sheetFiles)
        {
            stringBuilder.Append(Internal.OpenXmlConstants.OverrideWorksheetPrefix);
            stringBuilder.Append(sheetFile);
            stringBuilder.Append(Internal.OpenXmlConstants.OverrideWorksheetSuffix);
        }

        stringBuilder.Append(Internal.OpenXmlConstants.TypesEnd);
        return stringBuilder;
    }

    /// <summary>
    /// 写入 [Content_Types].xml 文件
    /// </summary>
    private void WriteContentTypes()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.ContentTypesXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = BuildContentTypes();
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 [Content_Types].xml 文件
    /// </summary>
    private async ValueTask WriteContentTypesAsync()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.ContentTypesXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = BuildContentTypes();
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 _rels/.rels 文件
    /// </summary>
    private void WriteRels()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.RelsXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(256);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsStart);
        stringBuilder.Append(Internal.OpenXmlConstants.RootRelationship);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsEnd);
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 _rels/.rels 文件
    /// </summary>
    private async ValueTask WriteRelsAsync()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.RelsXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(256);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsStart);
        stringBuilder.Append(Internal.OpenXmlConstants.RootRelationship);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsEnd);
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>集中工作表名称、可见性、关系标识和枚举定义名称的 XML 生成规则。</summary>
    private StringBuilder BuildWorkbook()
    {
        var stringBuilder = new StringBuilder(512);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.WorkbookStart);
        stringBuilder.Append(Internal.OpenXmlConstants.SheetsStart);

        for (var i = 0; i < _sheets.Count; i++)
        {
            var sheet = _sheets[i];
            stringBuilder.Append(Internal.OpenXmlConstants.SheetElementPrefix);
            stringBuilder.Append(EscapeXmlAttribute(sheet.Name));
            stringBuilder.Append(Internal.OpenXmlConstants.SheetElementMiddle);
            stringBuilder.Append(i + 1);
            stringBuilder.Append(Internal.OpenXmlConstants.SheetElementSuffix);
            stringBuilder.Append(i + 1);
            if (sheet.IsHidden)
                stringBuilder.Append("\" state=\"veryHidden");
            stringBuilder.Append(Internal.OpenXmlConstants.SheetElementEnd);
        }

        stringBuilder.Append(Internal.OpenXmlConstants.SheetsEnd);
        AppendEnumDefinedNames(stringBuilder);
        stringBuilder.Append(Internal.OpenXmlConstants.WorkbookEnd);
        return stringBuilder;
    }

    /// <summary>
    /// 写入 xl/workbook.xml 文件
    /// </summary>
    private void WriteWorkbook()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.WorkbookXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = BuildWorkbook();
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 xl/workbook.xml 文件
    /// </summary>
    private async ValueTask WriteWorkbookAsync()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.WorkbookXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = BuildWorkbook();
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>工作表、共享字符串和样式的关系编号只在此处分配。</summary>
    private StringBuilder BuildWorkbookRelationships()
    {
        var stringBuilder = new StringBuilder(512);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsStart);

        var relationshipId = 1;

        for (var i = 0; i < _sheetFiles.Count; i++)
        {
            stringBuilder.Append(Internal.OpenXmlConstants.WorksheetRelationshipPrefix);
            stringBuilder.Append(relationshipId);
            stringBuilder.Append(Internal.OpenXmlConstants.WorksheetRelationshipMiddle);
            stringBuilder.Append(_sheetFiles[i]);
            stringBuilder.Append(Internal.OpenXmlConstants.RelationshipEnd);
            relationshipId++;
        }

        if (_sharedStrings.Count > 0)
        {
            stringBuilder.Append(Internal.OpenXmlConstants.WorksheetRelationshipPrefix);
            stringBuilder.Append(relationshipId);
            stringBuilder.Append(Internal.OpenXmlConstants.SharedStringsRelationshipMiddle);
            relationshipId++;
        }

        stringBuilder.Append(Internal.OpenXmlConstants.WorksheetRelationshipPrefix);
        stringBuilder.Append(relationshipId);
        stringBuilder.Append(Internal.OpenXmlConstants.StylesRelationshipMiddle);

        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsEnd);
        return stringBuilder;
    }

    /// <summary>
    /// 写入 xl/_rels/workbook.xml.rels 文件
    /// </summary>
    private void WriteWorkbookRels()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.WorkbookXmlRels, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = BuildWorkbookRelationships();
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 xl/_rels/workbook.xml.rels 文件
    /// </summary>
    private async ValueTask WriteWorkbookRelsAsync()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.WorkbookXmlRels, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = BuildWorkbookRelationships();
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 xl/sharedStrings.xml 文件
    /// </summary>
    private void WriteSharedStrings()
    {
        if (_sharedStrings.Count == 0)
            return;

        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.SharedStringsXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        _sharedStrings.WriteTo(writer);
    }

    /// <summary>
    /// 异步写入 xl/sharedStrings.xml 文件
    /// </summary>
    private async ValueTask WriteSharedStringsAsync()
    {
        if (_sharedStrings.Count == 0)
            return;

        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.SharedStringsXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        await _sharedStrings.WriteToAsync(writer).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 xl/styles.xml 文件
    /// </summary>
    private void WriteStyles()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.StylesXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        var content = Internal.OpenXmlConstants.StylesXmlContent;
        stream.Write(content);
    }

    /// <summary>
    /// 异步写入 xl/styles.xml 文件
    /// </summary>
    private async ValueTask WriteStylesAsync()
    {
        var entry = _zipArchive!.CreateEntry(OpenXmlConstants.StylesXml, OpenXmlConstants.EntryCompression);
        using var stream = entry.Open();
        var content = Internal.OpenXmlConstants.StylesXmlContent;
        await stream.WriteAsync(content).ConfigureAwait(false);
    }

    /// <summary>
    /// 追加行开始标签
    /// </summary>
    /// <param name="sb">字符串构建器</param>
    /// <param name="rowIndex">行索引（从 0 开始）</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void AppendRowStart(StringBuilder sb, int rowIndex)
    {
        Internal.CellReferenceHelper.ValidateRowIndex(rowIndex);
        sb.Append(Internal.OpenXmlConstants.RowStartPrefix).Append(rowIndex + 1).Append(Internal.OpenXmlConstants.RowStartSuffix);
    }

    /// <summary>
    /// 追加行结束标签
    /// </summary>
    /// <param name="sb">字符串构建器</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void AppendRowEnd(StringBuilder sb)
    {
        sb.Append(Internal.OpenXmlConstants.RowEnd);
    }

    /// <summary>
    /// 追加共享字符串单元格
    /// </summary>
    /// <param name="sb">字符串构建器</param>
    /// <param name="rowIndex">行索引</param>
    /// <param name="columnIndex">列索引</param>
    /// <param name="stringIndex">共享字符串表中的索引</param>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void AppendSharedStringCell(StringBuilder sb, int rowIndex, int columnIndex, int stringIndex)
    {
        sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
        Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
        sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
    }

    /// <summary>
    /// 优先输出常规标量；枚举列复用校验，并缓存标志组合文本以减少重复转换。
    /// </summary>
    /// <param name="sb">字符串构建器</param>
    /// <param name="rowIndex">行索引</param>
    /// <param name="columnIndex">列索引</param>
    /// <param name="value">单元格值</param>
    /// <param name="format">格式字符串，用于控制 DateTime/DateTimeOffset/TimeSpan 的输出格式</param>
    private void AppendCellValue(StringBuilder sb, int rowIndex, int columnIndex, object? value, string? format = null)
    {
        if (value == null || value == DBNull.Value)
        {
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellEmptyEnd);
            return;
        }

        var type = value.GetType();

        if (type == typeof(string))
        {
            var stringValue = (string)value;
            if (string.IsNullOrEmpty(stringValue))
            {
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellEmptyEnd);
            }
            else
            {
                var stringIndex = _sharedStrings.GetOrAdd(stringValue);
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
        }
        else if (type == typeof(int) || type == typeof(long) || type == typeof(short) || type == typeof(byte) ||
                 type == typeof(uint) || type == typeof(ulong) || type == typeof(ushort) || type == typeof(sbyte))
        {
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellValueStart).Append(value).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type == typeof(double) || type == typeof(float))
        {
            var doubleValue = Convert.ToDouble(value);
            if (double.IsNaN(doubleValue) || double.IsInfinity(doubleValue))
            {
                var stringIndex = _sharedStrings.GetOrAdd(value.ToString()!);
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
            else
            {
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellValueStart).Append(doubleValue.ToString("G17", CultureInfo.InvariantCulture)).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
        }
        else if (type == typeof(decimal))
        {
            var decValue = (decimal)value;
            if (decValue == decimal.MaxValue || decValue == decimal.MinValue)
            {
                var stringIndex = _sharedStrings.GetOrAdd(decValue.ToString(CultureInfo.InvariantCulture));
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
            else
            {
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellValueStart).Append(decValue.ToString("G29", CultureInfo.InvariantCulture)).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
        }
        else if (type == typeof(bool))
        {
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellBooleanMiddle).Append((bool)value ? 1 : 0).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type == typeof(char))
        {
            var charValue = (char)value;
            var stringIndex = _sharedStrings.GetOrAdd(charValue.ToString());
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type == typeof(DateTime))
        {
            var dateTime = (DateTime)value;
            if (NamedTimeZone != null)
            {
                var utc = dateTime.Kind == DateTimeKind.Local ? dateTime.ToUniversalTime() : DateTime.SpecifyKind(dateTime, DateTimeKind.Utc);
                dateTime = DateTime.SpecifyKind(TimeZoneInfo.ConvertTimeFromUtc(utc, NamedTimeZone), DateTimeKind.Unspecified);
            }
            else if (TimeZone.HasValue)
            {
                dateTime = dateTime.Kind switch
                {
                    DateTimeKind.Utc => dateTime + TimeZone.Value,
                    DateTimeKind.Local => dateTime.ToUniversalTime() + TimeZone.Value,
                    _ => dateTime + TimeZone.Value // Unspecified 视为 UTC
                };
            }
            else
            {
                // 未配置时区时保持原有行为：UTC 自动转为服务器本地时间
                if (dateTime.Kind == DateTimeKind.Utc)
                    dateTime = dateTime.ToLocalTime();
            }
            if (!string.IsNullOrEmpty(format))
            {
                var stringIndex = _sharedStrings.GetOrAdd(dateTime.ToString(format, CultureInfo.InvariantCulture));
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
            else
            {
                var oaDate = dateTime.ToOADate();
                sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
                Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
                sb.Append(Internal.OpenXmlConstants.CellDateTimeMiddle).Append(oaDate.ToString("G17", CultureInfo.InvariantCulture)).Append(Internal.OpenXmlConstants.CellValueEnd);
            }
        }
        else if (type == typeof(DateTimeOffset))
        {
            var dateTimeOffset = (DateTimeOffset)value;
            if (NamedTimeZone != null)
                dateTimeOffset = TimeZoneInfo.ConvertTime(dateTimeOffset, NamedTimeZone);
            var formatted = !string.IsNullOrEmpty(format) ? dateTimeOffset.ToString(format, CultureInfo.InvariantCulture) : dateTimeOffset.ToString("O");
            var stringIndex = _sharedStrings.GetOrAdd(formatted);
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type == typeof(TimeSpan))
        {
            var timeSpan = (TimeSpan)value;
            var formatted = !string.IsNullOrEmpty(format) ? timeSpan.ToString(format, CultureInfo.InvariantCulture) : timeSpan.ToString();
            var stringIndex = _sharedStrings.GetOrAdd(formatted);
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type == typeof(Guid))
        {
            var stringIndex = _sharedStrings.GetOrAdd(value.ToString()!);
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type == typeof(byte[]))
        {
            var bytes = (byte[])value;
            var base64 = Convert.ToBase64String(bytes);
            var stringIndex = _sharedStrings.GetOrAdd(base64);
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else if (type.IsEnum)
        {
            AppendEnumCell(sb, rowIndex, columnIndex, type, (Enum)value);
        }
        else if (!Excel.SupportExcel(type))
        {
            var json = value.ToSystemTextJsonString() ?? string.Empty;
            var stringIndex = _sharedStrings.GetOrAdd(json);
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
        else
        {
            var stringIndex = _sharedStrings.GetOrAdd(value.ToString() ?? string.Empty);
            sb.Append(Internal.OpenXmlConstants.CellStartPrefix);
            Internal.CellReferenceHelper.AppendCellReference(sb, rowIndex, columnIndex);
            sb.Append(Internal.OpenXmlConstants.CellSharedStringMiddle).Append(stringIndex).Append(Internal.OpenXmlConstants.CellValueEnd);
        }
    }

    /// <summary>枚举处理独立于常规标量编码，复用列校验和已转换的组合文本，避免扩大公共单元格热路径。</summary>
    private void AppendEnumCell(StringBuilder builder, int rowIndex, int columnIndex, Type type, Enum value)
    {
        if (!_openSheetEnumColumns.ContainsKey(columnIndex))
            SetEnumColumn(columnIndex, type, firstDataRow: _openSheetFirstDataRow);
        string enumText;
        if (_flagEnumValues.Count > 0 && _flagEnumValues.TryGetValue(type, out var values))
        {
            if (!_flagEnumTexts.TryGetValue(value, out enumText!))
            {
                enumText = value.ToString();
                _flagEnumTexts.Add(value, enumText);
                if (values.Add(enumText))
                    _enumLists[type].Values.Add(enumText);
            }
        }
        else
        {
            enumText = value.ToString();
        }
        AppendSharedStringCell(builder, rowIndex, columnIndex, _sharedStrings.GetOrAdd(enumText));
    }

    private static readonly SearchValues<char> s_xmlAttributeChars = SearchValues.Create("<>&\"'");

    /// <summary>
    /// 转义 XML 属性值中的特殊字符
    /// </summary>
    /// <param name="value">原始字符串</param>
    /// <returns>转义后的字符串</returns>
    private static string EscapeXmlAttribute(string value)
    {
        if (string.IsNullOrEmpty(value))
            return value;

        var span = value.AsSpan();
        var index = span.IndexOfAny(s_xmlAttributeChars);
        if (index < 0)
            return value;

        var stringBuilder = new StringBuilder(value.Length + 16);
        stringBuilder.Append(span.Slice(0, index));

        for (var i = index; i < span.Length; i++)
        {
            var currentChar = span[i];
            switch (currentChar)
            {
                case '<':
                    stringBuilder.Append("&lt;");
                    break;
                case '>':
                    stringBuilder.Append("&gt;");
                    break;
                case '&':
                    stringBuilder.Append("&amp;");
                    break;
                case '"':
                    stringBuilder.Append("&quot;");
                    break;
                case '\'':
                    stringBuilder.Append("&apos;");
                    break;
                default:
                    stringBuilder.Append(currentChar);
                    break;
            }
        }

        return stringBuilder.ToString();
    }
}
