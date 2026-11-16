
#pragma warning disable CA1849 // 当在异步方法中时，调用异步方法

using System.Globalization;
using System.Reflection;
using System.Text;
using System.Xml;

using TUtility.Extension;
using TUtility.Json.Extension;

namespace TExcel;

/// <summary>
/// 高性能 Excel 读取器，支持流式读取、多 Sheet、AOT 编译
/// </summary>
public sealed class ExcelReader : IExcelReader
{
    private static readonly string[] s_boolStrings = ["False", "True"];

    private readonly Stream _stream;
    private readonly bool _leaveOpen;
    private ZipArchive? _zipArchive;
    private Dictionary<string, ZipArchiveEntry>? _entries;
    private List<SheetInfo>? _sheets;
    /// <summary>按 Excel 连续索引顺序保存共享字符串，避免为每个条目分配字典键和哈希槽。</summary>
    private List<string>? _sharedStrings;
    private bool _disposed;
    private readonly Action<string, Exception>? _onConvertError;

    /// <summary>
    /// 初始化 <see cref="ExcelReader"/> 类的新实例
    /// </summary>
    /// <param name="stream">输入流</param>
    /// <param name="leaveOpen">是否保持流打开</param>
    /// <param name="onConvertError">转换错误回调，参数为单元格值和异常</param>
    public ExcelReader(Stream stream, bool leaveOpen = false, Action<string, Exception>? onConvertError = null)
    {
        _stream = stream ?? throw new ArgumentNullException(nameof(stream));
        _leaveOpen = leaveOpen;
        _onConvertError = onConvertError;
        _zipArchive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen, Encoding.UTF8);
    }

    /// <summary>
    /// 使用文件路径初始化 <see cref="ExcelReader"/> 类的新实例
    /// </summary>
    /// <param name="filePath">文件路径</param>
    /// <param name="onConvertError">转换错误回调，参数为单元格值和异常</param>
    public ExcelReader(string filePath, Action<string, Exception>? onConvertError = null)
    {
        if (string.IsNullOrEmpty(filePath))
            throw new ArgumentNullException(nameof(filePath));

        _stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read, 8192);
        _leaveOpen = false;
        _onConvertError = onConvertError;
        _zipArchive = new ZipArchive(_stream, ZipArchiveMode.Read, true, Encoding.UTF8);
    }

    /// <inheritdoc/>
    public IReadOnlyList<SheetInfo> GetSheets()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded();
        return _sheets!;
    }

    /// <inheritdoc/>
    public ValueTask<IReadOnlyList<SheetInfo>> GetSheetsAsync(CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);
        return new ValueTask<IReadOnlyList<SheetInfo>>(_sheets!);
    }

    /// <inheritdoc/>
    public IEnumerable<T> ReadSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default) where T : class, new()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        return ReadSheetInternal<T>(entry, hasHeader, cancellationToken);
    }

    /// <inheritdoc/>
    public async IAsyncEnumerable<T> ReadSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string? sheetName = null, bool hasHeader = true, [EnumeratorCancellation] CancellationToken cancellationToken = default) where T : class, new()
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        await foreach (var item in ReadSheetInternalAsync<T>(entry, hasHeader, cancellationToken).ConfigureAwait(false))
        {
            yield return item;
        }
    }

    /// <inheritdoc/>
    public IEnumerable<IDictionary<string, string?>> ReadSheetAsDictionary(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        return ReadSheetAsDictionaryInternal(entry, hasHeader, cancellationToken);
    }

    /// <inheritdoc/>
    public async IAsyncEnumerable<IDictionary<string, string?>> ReadSheetAsDictionaryAsync(string? sheetName = null, bool hasHeader = true, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        await foreach (var item in ReadSheetAsDictionaryInternalAsync(entry, hasHeader, cancellationToken).ConfigureAwait(false))
        {
            yield return item;
        }
    }

    /// <inheritdoc/>
    public IEnumerable<object?[]> ReadSheetAsArray(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        return ReadSheetAsArrayInternal(entry, hasHeader, cancellationToken);
    }

    /// <summary>读取独立的行快照及工作表行号，调用者可单次解析表头并按列访问。</summary>
    public IEnumerable<ExcelRow> ReadSheetRows(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        return ReadSheetRowsInternal(entry, hasHeader, cancellationToken);
    }

    /// <inheritdoc/>
    public async IAsyncEnumerable<object?[]> ReadSheetAsArrayAsync(string? sheetName = null, bool hasHeader = true, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        await foreach (var item in ReadSheetAsArrayInternalAsync(entry, hasHeader, cancellationToken).ConfigureAwait(false))
        {
            yield return item;
        }
    }

    /// <inheritdoc/>
    public void Dispose()
    {
        if (_disposed)
            return;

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


    /// <summary>
    /// 确保 Sheet 信息已从 workbook.xml 中加载，如果尚未加载则执行加载
    /// </summary>
    private void EnsureSheetsLoaded(CancellationToken cancellationToken = default)
    {
        if (_sheets != null)
            return;

        _entries = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in _zipArchive!.Entries)
        {
            _entries[entry.FullName] = entry;
        }

        _sheets = [];

        if (!_entries.TryGetValue(Internal.OpenXmlConstants.WorkbookXml, out var workbookEntry))
            throw new InvalidDataException("Invalid Excel file: workbook.xml not found");

        using var workbookStream = workbookEntry.Open();
        using var reader = XmlReader.Create(workbookStream, new XmlReaderSettings { IgnoreWhitespace = true });

        var sheetId = 0;
        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheet")
            {
                var name = reader.GetAttribute("name") ?? $"Sheet{sheetId + 1}";
                var relationshipId = reader.GetAttribute("id", Internal.OpenXmlConstants.NamespaceRelationships);
                _sheets.Add(new SheetInfo(name, sheetId)
                {
                    RelationshipId = relationshipId,
                    IsHidden = reader.GetAttribute("state") is "hidden" or "veryHidden"
                });
                sheetId++;
            }
        }
    }

    /// <summary>
    /// 根据名称获取 Sheet 信息，如果名称为空则返回第一个 Sheet
    /// </summary>
    /// <param name="sheetName">Sheet 名称，为 null 或空时返回第一个 Sheet</param>
    /// <returns>匹配的 <see cref="SheetInfo"/> 实例</returns>
    /// <exception cref="ArgumentException">当指定名称的 Sheet 不存在时抛出</exception>
    private SheetInfo GetSheetInfo(string? sheetName)
    {
        if (string.IsNullOrEmpty(sheetName))
            return _sheets![0];

        var sheet = _sheets!.FirstOrDefault(s => s.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase));
        if (sheet == null)
            throw new ArgumentException($"Sheet named '{sheetName}' not found", nameof(sheetName));

        return sheet;
    }

    /// <summary>
    /// 根据 Sheet 信息获取对应的 ZipArchiveEntry，通过关系ID解析 Sheet XML 文件路径
    /// </summary>
    /// <param name="sheet">Sheet 信息</param>
    /// <returns>Sheet XML 文件对应的 ZipArchiveEntry</returns>
    /// <exception cref="InvalidDataException">当关系定义或数据文件不存在时抛出</exception>
    private ZipArchiveEntry GetSheetEntry(SheetInfo sheet)
    {
        var relationshipId = sheet.RelationshipId;
        if (string.IsNullOrEmpty(relationshipId))
        {
            var sheetFileName = $"xl/worksheets/sheet{sheet.Index + 1}.xml";
            if (_entries!.TryGetValue(sheetFileName, out var entry))
                return entry;

            throw new InvalidDataException($"Data file for Sheet '{sheet.Name}' not found");
        }

        if (!_entries!.TryGetValue(Internal.OpenXmlConstants.WorkbookXmlRels, out var relsEntry))
            throw new InvalidDataException("Invalid Excel file: workbook.xml.rels not found");

        string? target = null;
        using (var relsStream = relsEntry.Open())
        using (var relsReader = XmlReader.Create(relsStream, new XmlReaderSettings { IgnoreWhitespace = true }))
        {
            while (relsReader.Read())
            {
                if (relsReader.NodeType == XmlNodeType.Element && relsReader.LocalName == "Relationship")
                {
                    var id = relsReader.GetAttribute("Id");
                    if (id == relationshipId)
                    {
                        target = relsReader.GetAttribute("Target");
                        break;
                    }
                }
            }
        }

        if (string.IsNullOrEmpty(target))
            throw new InvalidDataException($"Relationship definition for Sheet '{sheet.Name}' not found");

        if (target.StartsWith("worksheets/", StringComparison.OrdinalIgnoreCase))
            target = "xl/" + target;
        else if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
            target = "xl/worksheets/" + target;

        if (_entries.TryGetValue(target, out var sheetEntry))
            return sheetEntry;

        throw new InvalidDataException($"Data file for Sheet '{sheet.Name}' not found: {target}");
    }

    /// <summary>按共享字符串连续编号加载文本，并按工作簿声明预留有限容量。</summary>
    private void EnsureSharedStringsLoaded()
    {
        if (_sharedStrings != null)
            return;

        _sharedStrings = [];

        if (!_entries!.TryGetValue(Internal.OpenXmlConstants.SharedStringsXml, out var sharedStringsEntry))
            return;

        using var stream = sharedStringsEntry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = false });
        if (reader.MoveToContent() == XmlNodeType.Element &&
            int.TryParse(reader.GetAttribute("uniqueCount"), NumberStyles.None, CultureInfo.InvariantCulture, out var uniqueCount) && uniqueCount > 0)
            _sharedStrings.EnsureCapacity(Math.Min(uniqueCount, 1_000_000));

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si")
            {
                if (reader.IsEmptyElement)
                {
                    _sharedStrings.Add(string.Empty);
                    continue;
                }

                string? text = null;
                StringBuilder? stringBuilder = null;
                var elementDepth = reader.Depth;

                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "si" && reader.Depth == elementDepth)
                        break;

                    if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "t")
                    {
                        var segment = reader.ReadString();
                        if (text == null)
                            text = segment;
                        else
                            (stringBuilder ??= new StringBuilder(text)).Append(segment);
                    }
                }

                _sharedStrings.Add(DecodeOpenXmlEscape(stringBuilder?.ToString() ?? text ?? string.Empty));
            }
        }
    }

    /// <summary>
    /// 同步读取指定 ZipArchiveEntry 中的 Sheet 数据并转换为实体列表。
    /// 使用流式 XML 读取，逐行解析并映射到实体属性
    /// </summary>
    /// <typeparam name="T">实体类型，必须具有公共无参构造函数</typeparam>
    /// <param name="entry">Sheet XML 文件的 ZipArchiveEntry</param>
    /// <param name="hasHeader">是否包含列头行</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>实体对象的延迟枚举序列</returns>
    [UnconditionalSuppressMessage("Trimming", "IL2072", Justification = "<Pending>")]
    private IEnumerable<T> ReadSheetInternal<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken) where T : class, new()
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true });

        var type = typeof(T);
        var properties = BuildPropertyMap<T>();

        var orderedProperties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(p => p.CanWrite && p.GetIndexParameters().Length == 0)
            .Where(p => p.GetCustomAttributes(typeof(ExcelColumnAttribute), false).FirstOrDefault() is not ExcelColumnAttribute attr || !attr.Ignore)
            .Select(prop => (Property: prop, Format: (prop.GetCustomAttributes(typeof(ExcelColumnAttribute), false).FirstOrDefault() as ExcelColumnAttribute)?.Format))
            .ToArray();

        var columnMapping = new Dictionary<int, (PropertyInfo Property, string? Format)>();
        var currentRowIndex = -1;
        var currentColumnIndex = -1;
        string?[] currentRowValues = [];
        string[]? headers = null;
        string[]? fallbackHeaders = null;
        var headerConsumed = !hasHeader;

        var maxColumnIndex = -1;

        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                var rowNum = TryReadRowNumber(reader);
                currentRowIndex = rowNum.HasValue ? rowNum.Value - 1 : currentRowIndex + 1;

                currentColumnIndex = -1;
                maxColumnIndex = -1;
                if (currentRowValues.Length > 0)
                    Array.Clear(currentRowValues, 0, currentRowValues.Length);
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                if (TryReadCellAttributes(reader, out _, out var cellType, out var col))
                {
                    currentColumnIndex = col;
                    if (col >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length;
                        while (newLength <= col)
                            newLength = newLength == 0 ? 16 : newLength << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                }
                else
                {
                    currentColumnIndex++;
                    cellType = null;
                }

                var stringValue = ReadCellValue(reader, cellType);

                if (currentColumnIndex < currentRowValues.Length)
                    currentRowValues[currentColumnIndex] = stringValue;

                if (currentColumnIndex > maxColumnIndex)
                    maxColumnIndex = currentColumnIndex;
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
            {
                if (maxColumnIndex < 0)
                    continue;

                if (!headerConsumed)
                {
                    headers = new string[maxColumnIndex + 1];
                    for (var i = 0; i <= maxColumnIndex; i++)
                    {
                        headers[i] = currentRowValues[i] ?? $"Column{i + 1}";
                        if (properties.TryGetValue(headers[i], out var propEntry))
                            columnMapping[i] = propEntry;
                    }
                    headerConsumed = true;
                    continue;
                }

                var entity = new T();

                if (hasHeader)
                {
                    if (headers != null)
                    {
                        for (var i = 0; i <= maxColumnIndex && i < headers.Length && i < currentRowValues.Length; i++)
                        {
                            if (!columnMapping.TryGetValue(i, out var propEntry) && !properties.TryGetValue(headers[i], out propEntry))
                                continue;

                            if (propEntry.Property == null)
                                continue;

                            var value = currentRowValues[i];
                            if (value == null)
                                continue;

                            if (!TryConvertValue(value, propEntry.Property.PropertyType, propEntry.Format, out var convertedValue))
                                _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {propEntry.Property.PropertyType.Name}"));
                            propEntry.Property.SetValueFast(entity, convertedValue);
                        }
                    }
                    else
                    {
                        if (fallbackHeaders == null || fallbackHeaders.Length <= maxColumnIndex)
                        {
                            fallbackHeaders = new string[maxColumnIndex + 1];
                            for (var i = 0; i <= maxColumnIndex; i++)
                                fallbackHeaders[i] = $"Column{i + 1}";
                        }

                        for (var i = 0; i <= maxColumnIndex && i < currentRowValues.Length; i++)
                        {
                            if (!columnMapping.TryGetValue(i, out var propEntry) && !properties.TryGetValue(fallbackHeaders[i], out propEntry))
                                continue;

                            if (propEntry.Property == null)
                                continue;

                            var value = currentRowValues[i];
                            if (value == null)
                                continue;

                            if (!TryConvertValue(value, propEntry.Property.PropertyType, propEntry.Format, out var convertedValue))
                                _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {propEntry.Property.PropertyType.Name}"));
                            propEntry.Property.SetValueFast(entity, convertedValue);
                        }
                    }
                }
                else
                {
                    for (var i = 0; i <= maxColumnIndex && i < currentRowValues.Length && i < orderedProperties.Length; i++)
                    {
                        var propEntry = orderedProperties[i];
                        var value = currentRowValues[i];
                        if (value == null)
                            continue;

                        if (!TryConvertValue(value, propEntry.Property.PropertyType, propEntry.Format, out var convertedValue))
                            _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {propEntry.Property.PropertyType.Name}"));
                        propEntry.Property.SetValueFast(entity, convertedValue);
                    }
                }

                yield return entity;
            }
        }
    }

    /// <summary>
    /// 异步读取指定 ZipArchiveEntry 中的 Sheet 数据并转换为实体列表。
    /// 使用异步 XML 读取器，逐行解析并映射到实体属性
    /// </summary>
    /// <typeparam name="T">实体类型，必须具有公共无参构造函数</typeparam>
    /// <param name="entry">Sheet XML 文件的 ZipArchiveEntry</param>
    /// <param name="hasHeader">是否包含列头行</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>实体对象的异步延迟枚举序列</returns>
    [UnconditionalSuppressMessage("Trimming", "IL2072", Justification = "<Pending>")]
    private async IAsyncEnumerable<T> ReadSheetInternalAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(ZipArchiveEntry entry, bool hasHeader, [EnumeratorCancellation] CancellationToken cancellationToken) where T : class, new()
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, Async = true });

        var type = typeof(T);
        var properties = BuildPropertyMap<T>();
        var orderedProperties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(p => p.CanWrite && p.GetIndexParameters().Length == 0)
            .Where(p => p.GetCustomAttributes(typeof(ExcelColumnAttribute), false).FirstOrDefault() is not ExcelColumnAttribute attr || !attr.Ignore)
            .Select(prop => (Property: prop, Format: (prop.GetCustomAttributes(typeof(ExcelColumnAttribute), false).FirstOrDefault() as ExcelColumnAttribute)?.Format))
            .ToArray();

        var columnMapping = new Dictionary<int, (PropertyInfo Property, string? Format)>();
        var currentRowIndex = -1;
        var currentColumnIndex = -1;
        string?[] currentRowValues = [];
        string[]? headers = null;
        string[]? fallbackHeaders = null;
        var headerConsumed = !hasHeader;
        var maxColumnIndex = -1;

        while (await reader.ReadAsync().ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                var rowNum = TryReadRowNumber(reader);
                currentRowIndex = rowNum.HasValue ? rowNum.Value - 1 : currentRowIndex + 1;

                currentColumnIndex = -1;
                maxColumnIndex = -1;
                if (currentRowValues.Length > 0)
                    Array.Clear(currentRowValues, 0, currentRowValues.Length);
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                if (TryReadCellAttributes(reader, out _, out var cellType, out var col))
                {
                    currentColumnIndex = col;
                    if (col >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length;
                        while (newLength <= col)
                            newLength = newLength == 0 ? 16 : newLength << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                }
                else
                {
                    currentColumnIndex++;
                    cellType = null;
                }

                var stringValue = await ReadCellValueAsync(reader, cellType).ConfigureAwait(false);

                if (currentColumnIndex < currentRowValues.Length)
                    currentRowValues[currentColumnIndex] = stringValue;

                if (currentColumnIndex > maxColumnIndex)
                    maxColumnIndex = currentColumnIndex;
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
            {
                if (maxColumnIndex < 0)
                    continue;

                if (!headerConsumed)
                {
                    headers = new string[maxColumnIndex + 1];
                    for (var i = 0; i <= maxColumnIndex; i++)
                    {
                        headers[i] = currentRowValues[i] ?? $"Column{i + 1}";
                        if (properties.TryGetValue(headers[i], out var propEntry))
                            columnMapping[i] = propEntry;
                    }
                    headerConsumed = true;
                    continue;
                }

                var entity = new T();

                if (hasHeader)
                {
                    if (headers != null)
                    {
                        for (var i = 0; i <= maxColumnIndex && i < headers.Length && i < currentRowValues.Length; i++)
                        {
                            if (!columnMapping.TryGetValue(i, out var propEntry) && !properties.TryGetValue(headers[i], out propEntry))
                                continue;

                            if (propEntry.Property == null)
                                continue;

                            var value = currentRowValues[i];
                            if (value == null)
                                continue;

                            if (!TryConvertValue(value, propEntry.Property.PropertyType, propEntry.Format, out var convertedValue))
                                _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {propEntry.Property.PropertyType.Name}"));
                            propEntry.Property.SetValueFast(entity, convertedValue);
                        }
                    }
                    else
                    {
                        if (fallbackHeaders == null || fallbackHeaders.Length <= maxColumnIndex)
                        {
                            fallbackHeaders = new string[maxColumnIndex + 1];
                            for (var i = 0; i <= maxColumnIndex; i++)
                                fallbackHeaders[i] = $"Column{i + 1}";
                        }

                        for (var i = 0; i <= maxColumnIndex && i < currentRowValues.Length; i++)
                        {
                            if (!columnMapping.TryGetValue(i, out var propEntry) && !properties.TryGetValue(fallbackHeaders[i], out propEntry))
                                continue;

                            if (propEntry.Property == null)
                                continue;

                            var value = currentRowValues[i];
                            if (value == null)
                                continue;

                            if (!TryConvertValue(value, propEntry.Property.PropertyType, propEntry.Format, out var convertedValue))
                                _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {propEntry.Property.PropertyType.Name}"));
                            propEntry.Property.SetValueFast(entity, convertedValue);
                        }
                    }
                }
                else
                {
                    for (var i = 0; i <= maxColumnIndex && i < currentRowValues.Length && i < orderedProperties.Length; i++)
                    {
                        var propEntry = orderedProperties[i];
                        var value = currentRowValues[i];
                        if (value == null)
                            continue;

                        if (!TryConvertValue(value, propEntry.Property.PropertyType, propEntry.Format, out var convertedValue))
                            _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {propEntry.Property.PropertyType.Name}"));
                        propEntry.Property.SetValueFast(entity, convertedValue);
                    }
                }

                yield return entity;
            }
        }
    }

    /// <summary>
    /// 同步读取指定 ZipArchiveEntry 中的 Sheet 数据并转换为字典列表。
    /// 每行数据映射为一个字典，键为列名（有列头时）或自动生成的列索引名
    /// </summary>
    /// <param name="entry">Sheet XML 文件的 ZipArchiveEntry</param>
    /// <param name="hasHeader">是否包含列头行</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>字典对象的延迟枚举序列</returns>
    private IEnumerable<IDictionary<string, string?>> ReadSheetAsDictionaryInternal(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true });

        var currentRowIndex = -1;
        var currentColumnIndex = -1;
        string?[] currentRowValues = [];
        string[]? headers = null;
        string[]? fallbackHeaders = null;
        var headerConsumed = !hasHeader;
        var maxColumnIndex = -1;

        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                var rowNum = TryReadRowNumber(reader);
                currentRowIndex = rowNum.HasValue ? rowNum.Value - 1 : currentRowIndex + 1;

                currentColumnIndex = -1;
                maxColumnIndex = -1;
                if (currentRowValues.Length > 0)
                    Array.Clear(currentRowValues, 0, currentRowValues.Length);
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                if (TryReadCellAttributes(reader, out _, out var cellType, out var col))
                {
                    currentColumnIndex = col;
                    if (col >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length;
                        while (newLength <= col)
                            newLength = newLength == 0 ? 16 : newLength << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                }
                else
                {
                    currentColumnIndex++;
                    cellType = null;
                }

                var stringValue = ReadCellValue(reader, cellType);

                if (currentColumnIndex < currentRowValues.Length)
                    currentRowValues[currentColumnIndex] = stringValue;

                if (currentColumnIndex > maxColumnIndex)
                    maxColumnIndex = currentColumnIndex;
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
            {
                if (maxColumnIndex < 0)
                    continue;

                if (!headerConsumed)
                {
                    headers = new string[maxColumnIndex + 1];
                    for (var i = 0; i <= maxColumnIndex; i++)
                        headers[i] = currentRowValues[i] ?? $"Column{i + 1}";
                    headerConsumed = true;
                    continue;
                }

                var columnCount = maxColumnIndex + 1;

                if (headers == null)
                {
                    if (fallbackHeaders == null || fallbackHeaders.Length < columnCount)
                    {
                        fallbackHeaders = new string[columnCount];
                        for (var i = 0; i < columnCount; i++)
                            fallbackHeaders[i] = $"Column{i + 1}";
                    }
                }

                var targetHeaders = headers ?? fallbackHeaders!;
                var result = new Dictionary<string, string?>(columnCount);

                for (var i = 0; i < columnCount; i++)
                    result[targetHeaders[i]] = i < currentRowValues.Length ? currentRowValues[i] : null;

                yield return result;
            }
        }
    }

    /// <summary>
    /// 异步读取指定 ZipArchiveEntry 中的 Sheet 数据并转换为字典列表。
    /// 每行数据映射为一个字典，键为列名（有列头时）或自动生成的列索引名
    /// </summary>
    /// <param name="entry">Sheet XML 文件的 ZipArchiveEntry</param>
    /// <param name="hasHeader">是否包含列头行</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>字典对象的异步延迟枚举序列</returns>
    private async IAsyncEnumerable<IDictionary<string, string?>> ReadSheetAsDictionaryInternalAsync(
        ZipArchiveEntry entry,
        bool hasHeader,
        [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings
        {
            IgnoreWhitespace = true,
            IgnoreComments = true,
            Async = true
        });

        var currentRowIndex = -1;
        var currentColumnIndex = -1;
        string?[] currentRowValues = [];
        string[]? headers = null;
        string[]? fallbackHeaders = null;
        var headerConsumed = !hasHeader;
        var maxColumnIndex = -1;

        while (await reader.ReadAsync().ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                var rowNum = TryReadRowNumber(reader);
                currentRowIndex = rowNum.HasValue ? rowNum.Value - 1 : currentRowIndex + 1;

                currentColumnIndex = -1;
                maxColumnIndex = -1;
                if (currentRowValues.Length > 0)
                    Array.Clear(currentRowValues, 0, currentRowValues.Length);
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                if (TryReadCellAttributes(reader, out _, out var cellType, out var col))
                {
                    currentColumnIndex = col;
                    if (col >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length;
                        while (newLength <= col)
                            newLength = newLength == 0 ? 16 : newLength << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                }
                else
                {
                    currentColumnIndex++;
                    if (currentColumnIndex >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length == 0 ? 16 : currentRowValues.Length << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                    cellType = null;
                }

                var value = await ReadCellValueAsync(reader, cellType).ConfigureAwait(false);

                currentRowValues[currentColumnIndex] = value;

                if (currentColumnIndex > maxColumnIndex)
                    maxColumnIndex = currentColumnIndex;
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
            {
                if (maxColumnIndex < 0)
                    continue;

                var columnCount = maxColumnIndex + 1;

                if (!headerConsumed)
                {
                    headers = new string[columnCount];
                    for (var i = 0; i < columnCount; i++)
                        headers[i] = currentRowValues[i] ?? $"Column{i + 1}";
                    headerConsumed = true;
                    continue;
                }

                if (headers == null)
                {
                    if (fallbackHeaders == null || fallbackHeaders.Length < columnCount)
                    {
                        fallbackHeaders = new string[columnCount];
                        for (var i = 0; i < columnCount; i++)
                            fallbackHeaders[i] = $"Column{i + 1}";
                    }
                }

                var targetHeaders = headers ?? fallbackHeaders!;
                var dict = new Dictionary<string, string?>(columnCount);

                for (var i = 0; i < columnCount; i++)
                    dict[targetHeaders[i]] = i < currentRowValues.Length ? currentRowValues[i] : null;

                yield return dict;
            }
        }
    }

    /// <summary>
    /// 同步读取指定 ZipArchiveEntry 中的 Sheet 数据并转换为二维数组列表。
    /// 每行数据映射为一个 object?[] 数组，跳过列头行（如果有）
    /// </summary>
    /// <param name="entry">Sheet XML 文件的 ZipArchiveEntry</param>
    /// <param name="hasHeader">是否包含列头行</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>对象数组的延迟枚举序列</returns>
    private IEnumerable<object?[]> ReadSheetAsArrayInternal(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken)
    {
        foreach (var row in ReadSheetRowsInternal(entry, hasHeader, cancellationToken)) yield return row.Values;
    }

    /// <summary>数组读取共用流式单元格解析，输出真实行号且不跨行复用返回的数组。</summary>
    private IEnumerable<ExcelRow> ReadSheetRowsInternal(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true });

        var currentRowIndex = -1;
        var currentColumnIndex = -1;
        string?[] currentRowValues = [];
        var headerConsumed = !hasHeader;
        var maxColumnIndex = -1;

        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                var rowNum = TryReadRowNumber(reader);
                currentRowIndex = rowNum.HasValue ? rowNum.Value - 1 : currentRowIndex + 1;

                currentColumnIndex = -1;
                maxColumnIndex = -1;
                if (currentRowValues.Length > 0)
                    Array.Clear(currentRowValues, 0, currentRowValues.Length);
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                if (TryReadCellAttributes(reader, out _, out var cellType, out var col))
                {
                    currentColumnIndex = col;
                    if (col >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length;
                        while (newLength <= col)
                            newLength = newLength == 0 ? 16 : newLength << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                }
                else
                {
                    currentColumnIndex++;
                    cellType = null;
                }

                var stringValue = ReadCellValue(reader, cellType);

                if (currentColumnIndex < currentRowValues.Length)
                    currentRowValues[currentColumnIndex] = stringValue;

                if (currentColumnIndex > maxColumnIndex)
                    maxColumnIndex = currentColumnIndex;
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
            {
                if (maxColumnIndex < 0)
                    continue;

                if (!headerConsumed)
                {
                    headerConsumed = true;
                    continue;
                }

                var result = new object?[maxColumnIndex + 1];
                for (var i = 0; i <= maxColumnIndex && i < currentRowValues.Length; i++)
                    result[i] = currentRowValues[i];

                yield return new ExcelRow(currentRowIndex + 1, result);
            }
        }
    }

    /// <summary>
    /// 异步读取指定 ZipArchiveEntry 中的 Sheet 数据并转换为二维数组列表。
    /// 每行数据映射为一个 object?[] 数组，跳过列头行（如果有）
    /// </summary>
    /// <param name="entry">Sheet XML 文件的 ZipArchiveEntry</param>
    /// <param name="hasHeader">是否包含列头行</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>对象数组的异步延迟枚举序列</returns>
    private async IAsyncEnumerable<object?[]> ReadSheetAsArrayInternalAsync(ZipArchiveEntry entry, bool hasHeader, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, Async = true });

        var currentRowIndex = -1;
        var currentColumnIndex = -1;
        string?[] currentRowValues = [];
        var headerConsumed = !hasHeader;
        var maxColumnIndex = -1;

        while (await reader.ReadAsync().ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
            {
                var rowNum = TryReadRowNumber(reader);
                currentRowIndex = rowNum.HasValue ? rowNum.Value - 1 : currentRowIndex + 1;

                currentColumnIndex = -1;
                maxColumnIndex = -1;
                if (currentRowValues.Length > 0)
                    Array.Clear(currentRowValues, 0, currentRowValues.Length);
            }
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                if (TryReadCellAttributes(reader, out _, out var cellType, out var col))
                {
                    currentColumnIndex = col;
                    if (col >= currentRowValues.Length)
                    {
                        var newLength = currentRowValues.Length;
                        while (newLength <= col)
                            newLength = newLength == 0 ? 16 : newLength << 1;
                        var newArray = new string?[newLength];
                        Array.Copy(currentRowValues, newArray, currentRowValues.Length);
                        currentRowValues = newArray;
                    }
                }
                else
                {
                    currentColumnIndex++;
                    cellType = null;
                }

                var stringValue = await ReadCellValueAsync(reader, cellType).ConfigureAwait(false);

                if (currentColumnIndex < currentRowValues.Length)
                    currentRowValues[currentColumnIndex] = stringValue;

                if (currentColumnIndex > maxColumnIndex)
                    maxColumnIndex = currentColumnIndex;
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row")
            {
                if (maxColumnIndex < 0)
                    continue;

                if (!headerConsumed)
                {
                    headerConsumed = true;
                    continue;
                }

                var result = new object?[maxColumnIndex + 1];
                for (var i = 0; i <= maxColumnIndex && i < currentRowValues.Length; i++)
                    result[i] = currentRowValues[i];

                yield return result;
            }
        }
    }

    /// <summary>
    /// 高效读取单元格属性，避免不必要的字符串分配。
    /// 使用属性遍历而非多次 GetAttribute 调用
    /// </summary>
    /// <param name="reader">XML 读取器，当前位置在 &lt;c&gt; 元素</param>
    /// <param name="cellRef">输出单元格引用（如 "A1"）</param>
    /// <param name="cellType">输出单元格类型（如 "s"、"b"）</param>
    /// <param name="columnIndex">输出列索引（从0开始）</param>
    /// <returns>是否成功读取到单元格引用</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool TryReadCellAttributes(XmlReader reader, out string? cellRef, out string? cellType, out int columnIndex)
    {
        cellRef = null;
        cellType = null;
        columnIndex = -1;

        if (reader.AttributeCount == 0)
            return false;

        var hasCellRef = false;

        if (reader.MoveToFirstAttribute())
        {
            do
            {
                var name = reader.Name;
                if (name == "r")
                {
                    cellRef = reader.Value;
                    hasCellRef = Internal.CellReferenceHelper.TryParseColumnIndex(cellRef, out columnIndex);
                }
                else if (name == "t")
                {
                    cellType = reader.Value;
                }
            } while (reader.MoveToNextAttribute());

            reader.MoveToElement();
        }

        return hasCellRef;
    }

    /// <summary>
    /// 高效读取行号属性
    /// </summary>
    /// <param name="reader">XML 读取器，当前位置在 &lt;row&gt; 元素</param>
    /// <returns>行号（从1开始），如果没有则返回 null</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static int? TryReadRowNumber(XmlReader reader)
    {
        if (reader.AttributeCount == 0)
            return null;

        if (reader.MoveToFirstAttribute())
        {
            do
            {
                if (reader.Name == "r")
                {
                    var value = reader.Value;
                    reader.MoveToElement();
                    return int.TryParse(value, out var row) ? row : null;
                }
            } while (reader.MoveToNextAttribute());

            reader.MoveToElement();
        }

        return null;
    }


    /// <summary>
    /// 同步读取单元格的值。根据单元格类型（cellType）处理不同类型的数据：
    /// <list type="bullet">
    ///   <item>"s" - 共享字符串类型，从共享字符串表中查找</item>
    ///   <item>"b" - 布尔类型，1 为 True，0 为 False</item>
    ///   <item>其他 - 直接返回文本值</item>
    /// </list>
    /// </summary>
    /// <param name="reader">XML 读取器，当前位置在 &lt;c&gt; 元素</param>
    /// <param name="cellType">单元格类型属性值，如 "s"、"b" 等</param>
    /// <returns>单元格的字符串值，空单元格返回 null</returns>
    private string? ReadCellValue(XmlReader reader, string? cellType)
    {
        if (reader.IsEmptyElement)
            return null;

        string? value = null;
        StringBuilder? inlineStringBuilder = null;
        var startDepth = reader.Depth;

        while (reader.Read())
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == startDepth)
                break;

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "v")
            {
                value = reader.ReadElementContentAsString();
                if (cellType != "inlineStr")
                    break;
            }
            else if (cellType == "inlineStr" && reader.NodeType == XmlNodeType.Element && reader.LocalName == "t")
            {
                var segment = reader.ReadElementContentAsString();
                if (value == null)
                    value = segment;
                else
                    (inlineStringBuilder ??= new StringBuilder(value)).Append(segment);
            }
        }

        if (cellType == "inlineStr" && inlineStringBuilder != null)
            value = inlineStringBuilder.ToString();

        if (value == null)
            return null;

        if (cellType == "s" && int.TryParse(value, out var sharedStringIndex))
        {
            EnsureSharedStringsLoaded();
            if ((uint)sharedStringIndex < (uint)_sharedStrings!.Count)
                return _sharedStrings[sharedStringIndex];
        }

        if (cellType == "b")
            return s_boolStrings[value == "1" ? 1 : 0];

        return DecodeOpenXmlEscape(value);
    }

    /// <summary>
    /// 异步读取单元格的值。根据单元格类型（cellType）处理不同类型的数据：
    /// <list type="bullet">
    ///   <item>"s" - 共享字符串类型，从共享字符串表中查找</item>
    ///   <item>"b" - 布尔类型，1 为 True，0 为 False</item>
    ///   <item>其他 - 直接返回文本值</item>
    /// </list>
    /// </summary>
    /// <param name="reader">XML 读取器，当前位置在 &lt;c&gt; 元素</param>
    /// <param name="cellType">单元格类型属性值，如 "s"、"b" 等</param>
    /// <returns>单元格的字符串值，空单元格返回 null</returns>
    private async ValueTask<string?> ReadCellValueAsync(XmlReader reader, string? cellType)
    {
        if (reader.IsEmptyElement)
            return null;

        string? value = null;
        StringBuilder? inlineStringBuilder = null;
        var startDepth = reader.Depth;

        while (await reader.ReadAsync().ConfigureAwait(false))
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == startDepth)
                break;

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "v")
            {
                value = await reader.ReadElementContentAsStringAsync().ConfigureAwait(false);
                if (cellType != "inlineStr")
                    break;
            }
            else if (cellType == "inlineStr" && reader.NodeType == XmlNodeType.Element && reader.LocalName == "t")
            {
                var segment = await reader.ReadElementContentAsStringAsync().ConfigureAwait(false);
                if (value == null)
                    value = segment;
                else
                    (inlineStringBuilder ??= new StringBuilder(value)).Append(segment);
            }
        }

        if (cellType == "inlineStr" && inlineStringBuilder != null)
            value = inlineStringBuilder.ToString();

        if (value == null)
            return null;

        if (cellType == "s" && int.TryParse(value, out var sharedStringIndex))
        {
            EnsureSharedStringsLoaded();
            if ((uint)sharedStringIndex < (uint)_sharedStrings!.Count)
                return _sharedStrings[sharedStringIndex];
        }

        if (cellType == "b")
            return s_boolStrings[value == "1" ? 1 : 0];

        return DecodeOpenXmlEscape(value);
    }

    /// <summary>
    /// 仅在找到合法转义后创建结果；普通下划线文本保留原实例，解码后的文本不再递归解释。
    /// </summary>
    /// <param name="value">需要解码的字符串</param>
    /// <returns>解码后的字符串</returns>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static string DecodeOpenXmlEscape(string value)
    {
        var firstEscape = -1;
        for (var index = value.IndexOf('_'); index >= 0 && index + 7 <= value.Length; index = value.IndexOf('_', index + 1))
        {
            if (value[index + 1] == 'x' && value[index + 6] == '_'
                && ushort.TryParse(value.AsSpan(index + 2, 4), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _))
            {
                firstEscape = index;
                break;
            }
        }
        if (firstEscape < 0)
            return value;

        var result = new StringBuilder(value.Length);
        result.Append(value.AsSpan(0, firstEscape));
        var length = value.Length;
        var i = firstEscape;

        while (i < length)
        {
            if (i + 7 <= length && value[i] == '_' && value[i + 1] == 'x' && value[i + 6] == '_')
            {
                var hexStr = value.AsSpan(i + 2, 4);
                if (ushort.TryParse(hexStr, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var codePoint))
                {
                    result.Append((char)codePoint);
                    i += 7;
                    continue;
                }
            }
            result.Append(value[i]);
            i++;
        }

        return result.ToString();
    }

    /// <summary>
    /// 将字符串值转换为目标类型。支持所有基本数据类型、可空类型、枚举、DateTime、DateTimeOffset、Guid、TimeSpan 等。
    /// 转换失败时返回目标类型的默认值而非抛出异常
    /// </summary>
    /// <param name="value">要转换的字符串值</param>
    /// <param name="targetType">目标类型，支持可空类型的底层类型解析</param>
    /// <returns>转换后的值，如果转换失败则返回目标类型的默认值</returns>
    public static object? ConvertValue(string value, [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicParameterlessConstructor)] Type targetType)
    {
        if (string.IsNullOrEmpty(value))
            return targetType.IsValueType ? Activator.CreateInstance(targetType) : null;

        var underlyingType = Nullable.GetUnderlyingType(targetType) ?? targetType;

        if (underlyingType == typeof(string))
            return value;

        if (underlyingType == typeof(int))
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var intValue) ? intValue : 0;

        if (underlyingType == typeof(long))
            return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var longValue) ? longValue : 0L;

        if (underlyingType == typeof(short))
            return short.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var shortValue) ? shortValue : (short)0;

        if (underlyingType == typeof(byte))
            return byte.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var byteValue) ? byteValue : (byte)0;

        if (underlyingType == typeof(char))
            return value.Length > 0 ? value[0] : '\0';

        if (underlyingType == typeof(byte[]))
        {
            try
            {
                return Convert.FromBase64String(value);
            }
            catch (FormatException)
            {
                return null;
            }
        }

        if (underlyingType == typeof(double))
            return double.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var doubleValue) ? doubleValue : 0.0;

        if (underlyingType == typeof(float))
            return float.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var floatValue) ? floatValue : 0f;

        if (underlyingType == typeof(decimal))
            return decimal.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var decimalValue) ? decimalValue : 0m;

        if (underlyingType == typeof(bool))
            return bool.TryParse(value, out var boolValue) ? boolValue : value == "1" || value.Equals("true", StringComparison.OrdinalIgnoreCase);

        if (underlyingType == typeof(DateTime))
        {
            if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var oleAutomationDate) && oleAutomationDate > 0 && oleAutomationDate < 2958466)
                return DateTime.FromOADate(oleAutomationDate);
            if (DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dateTime))
                return dateTime;
            return DateTime.MinValue;
        }

        if (underlyingType == typeof(DateTimeOffset))
        {
            if (DateTimeOffset.TryParseExact(value, "O", CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var dateTimeOffset))
                return dateTimeOffset;
            if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var oleAutomationDate) && oleAutomationDate > 0 && oleAutomationDate < 2958466)
                return new DateTimeOffset(DateTime.FromOADate(oleAutomationDate));
            if (DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out dateTimeOffset))
                return dateTimeOffset;
            return DateTimeOffset.MinValue;
        }

        if (underlyingType == typeof(Guid))
            return Guid.TryParse(value, out var guidValue) ? guidValue : Guid.Empty;

        if (underlyingType == typeof(TimeSpan))
            return TimeSpan.TryParse(value, CultureInfo.InvariantCulture, out var timeSpan) ? timeSpan : TimeSpan.Zero;

        if (underlyingType.IsEnum)
        {
            if (Enum.TryParse(underlyingType, value, true, out var enumValue))
                return enumValue;
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var enumInt))
                return Enum.ToObject(underlyingType, enumInt);
            return Activator.CreateInstance(underlyingType);
        }

        // 自定义复杂类型 → JSON 反序列化
        if (!Excel.SupportExcel(underlyingType))
        {
            return value.FromSystemTextJsonString(underlyingType);
        }

        return Convert.ChangeType(value, underlyingType, CultureInfo.InvariantCulture);
    }

    /// <summary>
    /// 将字符串值转换为目标类型，支持使用格式字符串进行精确解析
    /// </summary>
    /// <param name="value">要转换的字符串</param>
    /// <param name="targetType">目标类型</param>
    /// <param name="format">格式字符串，用于 DateTime/DateTimeOffset/TimeSpan 的精确解析</param>
    /// <returns>转换后的值</returns>
    public static object? ConvertValue(string value, [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicParameterlessConstructor)] Type targetType, string? format)
    {
        if (!string.IsNullOrEmpty(format))
        {
            var underlyingType = Nullable.GetUnderlyingType(targetType) ?? targetType;

            if (underlyingType == typeof(DateTime))
            {
                if (DateTime.TryParseExact(value, format, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dateTime))
                    return dateTime;
            }
            else if (underlyingType == typeof(DateTimeOffset))
            {
                if (DateTimeOffset.TryParseExact(value, format, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dateTimeOffset))
                    return dateTimeOffset;
            }
            else if (underlyingType == typeof(TimeSpan))
            {
                if (TimeSpan.TryParseExact(value, format, CultureInfo.InvariantCulture, out var timeSpan))
                    return timeSpan;
            }
        }

        return ConvertValue(value, targetType);
    }

    /// <summary>
    /// 尝试将字符串值转换为目标类型，返回是否转换成功。
    /// 与 <see cref="ConvertValue(string, Type)"/> 不同，此方法会明确指示解析是否成功，
    /// 而非在失败时静默返回默认值
    /// </summary>
    /// <param name="value">要转换的字符串值</param>
    /// <param name="targetType">目标类型</param>
    /// <param name="format">格式字符串</param>
    /// <param name="result">转换后的值，失败时为目标类型的默认值</param>
    /// <returns>如果转换成功返回 true，否则返回 false</returns>
    private static bool TryConvertValue(string value, [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicParameterlessConstructor)] Type targetType, string? format, out object? result)
    {
        if (string.IsNullOrEmpty(value))
        {
            result = targetType.IsValueType ? Activator.CreateInstance(targetType) : null;
            return true;
        }

        var underlyingType = Nullable.GetUnderlyingType(targetType) ?? targetType;

        if (underlyingType == typeof(string))
        {
            result = value;
            return true;
        }

        if (underlyingType == typeof(int))
        {
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var intValue))
            {
                result = intValue;
                return true;
            }
            result = 0;
            return false;
        }

        if (underlyingType == typeof(long))
        {
            if (long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var longValue))
            {
                result = longValue;
                return true;
            }
            result = 0L;
            return false;
        }

        if (underlyingType == typeof(short))
        {
            if (short.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var shortValue))
            {
                result = shortValue;
                return true;
            }
            result = (short)0;
            return false;
        }

        if (underlyingType == typeof(byte))
        {
            if (byte.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var byteValue))
            {
                result = byteValue;
                return true;
            }
            result = (byte)0;
            return false;
        }

        if (underlyingType == typeof(char))
        {
            if (value.Length > 0)
            {
                result = value[0];
                return true;
            }
            result = '\0';
            return false;
        }

        if (underlyingType == typeof(byte[]))
        {
            try
            {
                result = Convert.FromBase64String(value);
                return true;
            }
            catch (FormatException)
            {
                result = null;
                return false;
            }
        }

        if (underlyingType == typeof(double))
        {
            if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var doubleValue))
            {
                result = doubleValue;
                return true;
            }
            result = 0.0;
            return false;
        }

        if (underlyingType == typeof(float))
        {
            if (float.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var floatValue))
            {
                result = floatValue;
                return true;
            }
            result = 0f;
            return false;
        }

        if (underlyingType == typeof(decimal))
        {
            if (decimal.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var decimalValue))
            {
                result = decimalValue;
                return true;
            }
            result = 0m;
            return false;
        }

        if (underlyingType == typeof(bool))
        {
            if (bool.TryParse(value, out var boolValue))
            {
                result = boolValue;
                return true;
            }
            if (value == "1" || value.Equals("true", StringComparison.OrdinalIgnoreCase))
            {
                result = true;
                return true;
            }
            result = false;
            return false;
        }

        if (underlyingType == typeof(DateTime))
        {
            if (!string.IsNullOrEmpty(format) && DateTime.TryParseExact(value, format, CultureInfo.InvariantCulture, DateTimeStyles.None, out var formattedDateTime))
            {
                result = formattedDateTime;
                return true;
            }
            if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var oleAutomationDate) && oleAutomationDate > 0 && oleAutomationDate < 2958466)
            {
                result = DateTime.FromOADate(oleAutomationDate);
                return true;
            }
            if (DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out var dateTime))
            {
                result = dateTime;
                return true;
            }
            result = DateTime.MinValue;
            return false;
        }

        if (underlyingType == typeof(DateTimeOffset))
        {
            if (!string.IsNullOrEmpty(format) && DateTimeOffset.TryParseExact(value, format, CultureInfo.InvariantCulture, DateTimeStyles.None, out var formattedDateTimeOffset))
            {
                result = formattedDateTimeOffset;
                return true;
            }
            if (DateTimeOffset.TryParseExact(value, "O", CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out var dateTimeOffset))
            {
                result = dateTimeOffset;
                return true;
            }
            if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var oleAutomationDate) && oleAutomationDate > 0 && oleAutomationDate < 2958466)
            {
                result = new DateTimeOffset(DateTime.FromOADate(oleAutomationDate));
                return true;
            }
            if (DateTimeOffset.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.None, out dateTimeOffset))
            {
                result = dateTimeOffset;
                return true;
            }
            result = DateTimeOffset.MinValue;
            return false;
        }

        if (underlyingType == typeof(Guid))
        {
            if (Guid.TryParse(value, out var guidValue))
            {
                result = guidValue;
                return true;
            }
            result = Guid.Empty;
            return false;
        }

        if (underlyingType == typeof(TimeSpan))
        {
            if (!string.IsNullOrEmpty(format))
            {
                if (TimeSpan.TryParseExact(value, format, CultureInfo.InvariantCulture, out var formattedTimeSpan))
                {
                    result = formattedTimeSpan;
                    return true;
                }
            }
            if (TimeSpan.TryParse(value, CultureInfo.InvariantCulture, out var timeSpan))
            {
                result = timeSpan;
                return true;
            }
            result = TimeSpan.Zero;
            return false;
        }

        if (underlyingType.IsEnum)
        {
            if (Enum.TryParse(underlyingType, value, true, out var enumValue))
            {
                result = enumValue;
                return true;
            }
            if (int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var enumInt))
            {
                result = Enum.ToObject(underlyingType, enumInt);
                return true;
            }
            result = Activator.CreateInstance(underlyingType);
            return false;
        }

        // 自定义复杂类型 → JSON 反序列化
        if (!Excel.SupportExcel(underlyingType))
        {
            try
            {
                result = value.FromSystemTextJsonString(underlyingType);
                if (result != null)
                    return true;
            }
            catch { }
        }

        try
        {
            result = Convert.ChangeType(value, underlyingType, CultureInfo.InvariantCulture);
            return true;
        }
        catch
        {
            result = underlyingType.IsValueType ? Activator.CreateInstance(underlyingType) : null;
            return false;
        }
    }

    /// <summary>
    /// 构建属性名到 PropertyInfo 的映射字典，同时支持属性名和 <see cref="ExcelColumnAttribute"/> 自定义列名作为键
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <returns>属性名字典（不区分大小写），键包括属性名和 ExcelColumn.Name</returns>
    private static Dictionary<string, (PropertyInfo Property, string? Format)> BuildPropertyMap<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>() where T : class
    {
        var type = typeof(T);
        var properties = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(p => p.CanWrite && p.GetIndexParameters().Length == 0)
            .Where(p => p.GetCustomAttributes(typeof(ExcelColumnAttribute), false).FirstOrDefault() is not ExcelColumnAttribute attr || !attr.Ignore);

        var propertyMap = new Dictionary<string, (PropertyInfo Property, string? Format)>(StringComparer.OrdinalIgnoreCase);
        foreach (var prop in properties)
        {
            var attr = prop.GetCustomAttributes(typeof(ExcelColumnAttribute), false).FirstOrDefault() as ExcelColumnAttribute;
            propertyMap[prop.Name] = (prop, attr?.Format);
            if (attr?.Name != null && !propertyMap.ContainsKey(attr.Name))
                propertyMap[attr.Name] = (prop, attr?.Format);
        }

        return propertyMap;
    }
}
