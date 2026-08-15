//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------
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

        var columns = GetColumns<T>();
        var sheetFileName = AddSheet(sheetName);

        WriteSheetInternal(data, columns, sheetFileName, printHeader, cancellationToken);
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

        var columns = GetColumns<T>();
        var sheetFileName = AddSheet(sheetName);

        await WriteSheetInternalAsync(data, columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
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

        var columns = GetColumns<T>();
        var sheetFileName = AddSheet(sheetName);

        await WriteSheetInternalAsync(data, columns, sheetFileName, printHeader, cancellationToken).ConfigureAwait(false);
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

    private string AddSheet(string sheetName)
    {
        ValidateSheetName(sheetName);

        if (_sheets.Any(sheet => sheet.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException($"Sheet name '{sheetName}' already exists", nameof(sheetName));

        var sheetIndex = _sheets.Count;
        var sheetFileName = $"sheet{sheetIndex + 1}.xml";
        _sheets.Add(new SheetInfo(sheetName, sheetIndex));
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
            _openSheetWriter.Write(Internal.OpenXmlConstants.WorksheetEnd);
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
    }

    /// <summary>
    /// 异步关闭当前打开的 Sheet
    /// </summary>
    private async ValueTask CloseOpenSheetAsync()
    {
        if (_openSheetWriter != null)
        {
            await _openSheetWriter.WriteAsync(Internal.OpenXmlConstants.WorksheetEnd).ConfigureAwait(false);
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

    /// <summary>
    /// 获取类型的列信息
    /// </summary>
    /// <typeparam name="T">要分析的类型</typeparam>
    /// <returns>列信息列表，包含列名、属性信息和排序顺序</returns>
    /// <remarks>
    /// 通过反射获取公共实例属性，支持 ExcelColumnAttribute 特性自定义列名、顺序和忽略设置。
    /// </remarks>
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
            var format = attr?.Format;
            columns.Add((name, prop, order, format));
        }

        columns.Sort((left, right) => left.Order.CompareTo(right.Order));
        return columns;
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry("xl/worksheets/" + sheetFileName, CompressionLevel.Fastest);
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
        await WriteContentTypesAsync().ConfigureAwait(false);
        await WriteRelsAsync().ConfigureAwait(false);
        await WriteWorkbookAsync().ConfigureAwait(false);
        await WriteWorkbookRelsAsync().ConfigureAwait(false);
        await WriteStylesAsync().ConfigureAwait(false);
        await WriteSharedStringsAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 [Content_Types].xml 文件
    /// </summary>
    private void WriteContentTypes()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.ContentTypesXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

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
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 [Content_Types].xml 文件
    /// </summary>
    private async ValueTask WriteContentTypesAsync()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.ContentTypesXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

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
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 _rels/.rels 文件
    /// </summary>
    private void WriteRels()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.RelsXml, CompressionLevel.Fastest);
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
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.RelsXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        var stringBuilder = new StringBuilder(256);
        stringBuilder.Append(Internal.OpenXmlConstants.XmlDeclaration);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsStart);
        stringBuilder.Append(Internal.OpenXmlConstants.RootRelationship);
        stringBuilder.Append(Internal.OpenXmlConstants.RelationshipsEnd);
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 xl/workbook.xml 文件
    /// </summary>
    private void WriteWorkbook()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.WorkbookXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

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
            stringBuilder.Append(Internal.OpenXmlConstants.SheetElementEnd);
        }

        stringBuilder.Append(Internal.OpenXmlConstants.SheetsEnd);
        stringBuilder.Append(Internal.OpenXmlConstants.WorkbookEnd);
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 xl/workbook.xml 文件
    /// </summary>
    private async ValueTask WriteWorkbookAsync()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.WorkbookXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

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
            stringBuilder.Append(Internal.OpenXmlConstants.SheetElementEnd);
        }

        stringBuilder.Append(Internal.OpenXmlConstants.SheetsEnd);
        stringBuilder.Append(Internal.OpenXmlConstants.WorkbookEnd);
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 xl/_rels/workbook.xml.rels 文件
    /// </summary>
    private void WriteWorkbookRels()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.WorkbookXmlRels, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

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
        writer.Write(stringBuilder);
    }

    /// <summary>
    /// 异步写入 xl/_rels/workbook.xml.rels 文件
    /// </summary>
    private async ValueTask WriteWorkbookRelsAsync()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.WorkbookXmlRels, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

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
        await writer.WriteAsync(stringBuilder).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 xl/sharedStrings.xml 文件
    /// </summary>
    private void WriteSharedStrings()
    {
        if (_sharedStrings.Count == 0)
            return;

        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.SharedStringsXml, CompressionLevel.Fastest);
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

        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.SharedStringsXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, Encoding.UTF8, BufferSize, true);

        await _sharedStrings.WriteToAsync(writer).ConfigureAwait(false);
    }

    /// <summary>
    /// 写入 xl/styles.xml 文件
    /// </summary>
    private void WriteStyles()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.StylesXml, CompressionLevel.Fastest);
        using var stream = entry.Open();
        var content = Internal.OpenXmlConstants.StylesXmlContent;
        stream.Write(content);
    }

    /// <summary>
    /// 异步写入 xl/styles.xml 文件
    /// </summary>
    private async ValueTask WriteStylesAsync()
    {
        var entry = _zipArchive!.CreateEntry(Internal.OpenXmlConstants.StylesXml, CompressionLevel.Fastest);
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
    /// 追加单元格值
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
            if (TimeZone.HasValue)
            {
                // 配置了时区偏移量时，按指定时区转换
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
