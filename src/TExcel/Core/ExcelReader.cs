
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
    public IEnumerable<ExcelRow> ReadSheetRows(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default, bool includeCellFacts = false)
    {
        ObjectDisposedException.ThrowIf(_disposed, typeof(ExcelReader));
        EnsureSheetsLoaded(cancellationToken);

        var sheet = GetSheetInfo(sheetName);
        var entry = GetSheetEntry(sheet);

        return ReadSheetRowsInternal(entry, hasHeader, cancellationToken, includeCellFacts);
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

    /// <summary>类型化同步读取仅投影借用行，不额外物化中间行数组。</summary>
    private IEnumerable<T> ReadSheetInternal<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken) where T : class, new()
    {
        var bindings = hasHeader ? null : BuildPositionalBindings<T>();
        foreach (var row in ReadRowBuffers(entry, cancellationToken))
        {
            if (bindings == null) { bindings = BuildHeaderBindings<T>(row); continue; }
            yield return ProjectEntity<T>(row, bindings);
        }
    }

    /// <summary>异步类型化读取通过异步 XML 内核推进，绑定和转换与同步入口共用。</summary>
    private async IAsyncEnumerable<T> ReadSheetInternalAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(ZipArchiveEntry entry, bool hasHeader, [EnumeratorCancellation] CancellationToken cancellationToken) where T : class, new()
    {
        var bindings = hasHeader ? null : BuildPositionalBindings<T>();
        await foreach (var row in ReadRowBuffersAsync(entry, cancellationToken).ConfigureAwait(false))
        {
            if (bindings == null) { bindings = BuildHeaderBindings<T>(row); continue; }
            yield return ProjectEntity<T>(row, bindings);
        }
    }

    /// <summary>字典投影只保存当前行的自有字典，表头之外的列使用位置名称。</summary>
    private IEnumerable<IDictionary<string, string?>> ReadSheetAsDictionaryInternal(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken)
    {
        string[]? headers = null;
        foreach (var row in ReadRowBuffers(entry, cancellationToken))
        {
            if (hasHeader && headers == null) { headers = BuildHeaders(row); continue; }
            yield return ProjectDictionary(row, ref headers);
        }
    }

    /// <summary>异步字典入口只负责异步推进，列名及宽行处理复用同步投影。</summary>
    private async IAsyncEnumerable<IDictionary<string, string?>> ReadSheetAsDictionaryInternalAsync(ZipArchiveEntry entry, bool hasHeader, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        string[]? headers = null;
        await foreach (var row in ReadRowBuffersAsync(entry, cancellationToken).ConfigureAwait(false))
        {
            if (hasHeader && headers == null) { headers = BuildHeaders(row); continue; }
            yield return ProjectDictionary(row, ref headers);
        }
    }

    /// <summary>数组入口沿用带真实行号的流式读取，只返回独立的值数组。</summary>
    private IEnumerable<object?[]> ReadSheetAsArrayInternal(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken)
    {
        foreach (var row in ReadSheetRowsInternal(entry, hasHeader, cancellationToken))
            yield return row.Values;
    }

    /// <summary>仅在公开行输出边界复制有效列，内部缓冲不会逃逸给调用者。</summary>
    private IEnumerable<ExcelRow> ReadSheetRowsInternal(ZipArchiveEntry entry, bool hasHeader, CancellationToken cancellationToken, bool includeCellFacts = false)
    {
        foreach (var row in ReadRowBuffers(entry, cancellationToken, includeCellFacts))
        {
            if (hasHeader) { hasHeader = false; continue; }
            yield return new ExcelRow(row.Number, CopyRowValues(row)) { Cells = includeCellFacts ? row.Cells.ToArray() : [] };
        }
    }

    /// <summary>异步数组与同步数组采用相同的表头消费和有效列复制规则。</summary>
    private async IAsyncEnumerable<object?[]> ReadSheetAsArrayInternalAsync(ZipArchiveEntry entry, bool hasHeader, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        await foreach (var row in ReadRowBuffersAsync(entry, cancellationToken).ConfigureAwait(false))
        {
            if (hasHeader) { hasHeader = false; continue; }
            yield return CopyRowValues(row);
        }
    }

    /// <summary>同步 XML 推进；借用行只在下一次推进之前有效，所有投影须在此期间完成。</summary>
    private IEnumerable<SheetRowBuffer> ReadRowBuffers(ZipArchiveEntry entry, CancellationToken cancellationToken, bool includeCellFacts = false)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true });
        var row = new SheetRowBuffer { CaptureFacts = includeCellFacts };
        while (reader.Read())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row") row.Begin(reader);
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                var cellType = row.PrepareCell(reader);
                var value = ReadCellValue(reader, cellType);
                row.SetValue(value.Value, cellType, value.Raw, value.HasFormula);
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row" && row.Count > 0)
                yield return row;
        }
    }

    /// <summary>异步 XML 推进与同步内核共用全部行状态变更，不通过线程池模拟异步读取。</summary>
    private async IAsyncEnumerable<SheetRowBuffer> ReadRowBuffersAsync(ZipArchiveEntry entry, [EnumeratorCancellation] CancellationToken cancellationToken)
    {
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, Async = true });
        var row = new SheetRowBuffer();
        while (await reader.ReadAsync().ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row") row.Begin(reader);
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "c")
            {
                var cellType = row.PrepareCell(reader);
                var value = await ReadCellValueAsync(reader, cellType).ConfigureAwait(false);
                row.SetValue(value.Value, cellType, value.Raw, value.HasFormula);
            }
            else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row" && row.Count > 0)
                yield return row;
        }
    }

    /// <summary>按表头一次绑定可写属性，未知列保留空绑定而不在逐行路径重新查找。</summary>
    private static (PropertyInfo? Property, string? Format)[] BuildHeaderBindings<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(SheetRowBuffer row) where T : class
    {
        var properties = BuildPropertyMap<T>();
        var bindings = new (PropertyInfo? Property, string? Format)[row.Count];
        for (var index = 0; index < bindings.Length; index++)
            if (properties.TryGetValue(row.Values[index] ?? $"Column{index + 1}", out var property)) bindings[index] = property;
        return bindings;
    }

    /// <summary>无表头输入按声明属性位置绑定，保留其与写入排序规则不同的当前读取契约。</summary>
    private static (PropertyInfo? Property, string? Format)[] BuildPositionalBindings<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>() where T : class
    {
        var bindings = new List<(PropertyInfo? Property, string? Format)>();
        foreach (var property in typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance))
        {
            if (!property.CanWrite || property.GetIndexParameters().Length != 0) continue;
            var attribute = property.GetCustomAttribute<ExcelColumnAttribute>(false);
            if (attribute?.Ignore == true) continue;
            bindings.Add((property, attribute?.Format));
        }
        return bindings.ToArray();
    }

    /// <summary>类型化转换保留失败通知及默认值，当前行之外不持有可复用缓冲。</summary>
    [UnconditionalSuppressMessage("Trimming", "IL2072", Justification = "属性转换仅对值类型创建默认值，引用类型由既有 JSON 转换规则处理，不反射调用其无参构造函数。")]
    private T ProjectEntity<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(SheetRowBuffer row, (PropertyInfo? Property, string? Format)[] bindings) where T : class, new()
    {
        var entity = new T();
        for (var index = 0; index < row.Count && index < bindings.Length; index++)
        {
            var (property, format) = bindings[index];
            var value = row.Values[index];
            if (property == null || value == null) continue;
            if (!TryConvertValue(value, property.PropertyType, format, out var converted))
                _onConvertError?.Invoke(value, new FormatException($"Cannot convert '{value}' to {property.PropertyType.Name}"));
            property.SetValueFast(entity, converted);
        }
        return entity;
    }

    /// <summary>表头物化一次，缺省标题按列位置生成。</summary>
    private static string[] BuildHeaders(SheetRowBuffer row)
    {
        var headers = new string[row.Count];
        for (var index = 0; index < headers.Length; index++) headers[index] = row.Values[index] ?? $"Column{index + 1}";
        return headers;
    }

    /// <summary>扩展列名只发生在首次遇到宽行时，每行字典独立拥有其内容。</summary>
    private static IDictionary<string, string?> ProjectDictionary(SheetRowBuffer row, ref string[]? headers)
    {
        var previousLength = headers?.Length ?? 0;
        if (previousLength < row.Count)
        {
            Array.Resize(ref headers, row.Count);
            for (var index = previousLength; index < row.Count; index++) headers[index] = $"Column{index + 1}";
        }
        var result = new Dictionary<string, string?>(row.Count);
        for (var index = 0; index < row.Count; index++) result[headers![index]] = row.Values[index];
        return result;
    }

    /// <summary>公开数组仅复制有效范围，读取后续行不会覆盖已返回的数据。</summary>
    private static object?[] CopyRowValues(SheetRowBuffer row)
    {
        var values = new object?[row.Count];
        Array.Copy(row.Values, values, row.Count);
        return values;
    }

    /// <summary>单个工作表的可复用行状态，值数组只供当前投影借用。</summary>
    private struct SheetRowBuffer
    {
        /// <summary>按需增长的单元格缓冲，不因每行开始而重新分配。</summary>
        internal string?[] Values = [];
        /// <summary>工作簿实际行号，缺省时从上一行递增。</summary>
        internal int Number;
        /// <summary>有效列范围包含稀疏单元格之间的空列。</summary>
        internal int Count;
        /// <summary>格式事实仅由显式请求它的行消费者收集。</summary>
        internal bool CaptureFacts;
        /// <summary>单行事实缓冲在推进时清空，独立快照由公开输出边界复制。</summary>
        internal List<ExcelCell> Cells = [];
        /// <summary>缺省单元格引用时依据上一单元格位置递增。</summary>
        private int _column = -1;
        /// <summary>物理单元格数量独立计数，重复引用也不能使单行缓冲无限增长。</summary>
        private int _cellCount;

        /// <summary>为当前工作表建立空缓冲，首次单元格到达时再扩容。</summary>
        public SheetRowBuffer() { }

        /// <summary>新行重置有效范围及引用，避免窄行保留上一行的值。</summary>
        internal void Begin(XmlReader reader)
        {
            Number = TryReadRowNumber(reader) ?? Number + 1;
            _column = -1;
            _cellCount = 0;
            Count = 0;
            Array.Clear(Values);
            Cells.Clear();
        }

        /// <summary>缺省引用按序推进，显式无效列及超出 XLSX 单行容量的内容在扩容前拒绝。</summary>
        internal string? PrepareCell(XmlReader reader)
        {
            var hasReference = TryReadCellAttributes(reader, out var cellReference, out var cellType, out var column);
            if (cellReference != null && !hasReference) throw new InvalidDataException("The worksheet contains an invalid cell column reference.");
            _column = hasReference ? column : _column + 1;
            if (++_cellCount > Internal.CellReferenceHelper.MaxColumnCount || (uint)_column >= Internal.CellReferenceHelper.MaxColumnCount)
                throw new InvalidDataException("The worksheet row exceeds the XLSX column limit.");
            if (_column >= Values.Length)
            {
                var length = Values.Length == 0 ? 16 : Values.Length;
                while (length <= _column) length <<= 1;
                Array.Resize(ref Values, length);
            }
            Count = Math.Max(Count, _column + 1);
            return cellType;
        }

        /// <summary>保存已解码的不可变文本，供本行所有投影复用。</summary>
        internal void SetValue(string? value, string? type, string? raw, bool hasFormula)
        {
            Values[_column] = value;
            if (CaptureFacts) Cells.Add(new(_column + 1, type, raw, hasFormula));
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
    /// <returns>解码文本、原始值词法和公式存在标记，空值为 null。</returns>
    private (string? Value, string? Raw, bool HasFormula) ReadCellValue(XmlReader reader, string? cellType)
    {
        if (reader.IsEmptyElement)
            return default;

        string? value = null;
        StringBuilder? inlineStringBuilder = null;
        var startDepth = reader.Depth;
        var hasFormula = false;
        var advance = true;

        while (!reader.EOF)
        {
            if (advance && !reader.Read()) break;
            advance = true;
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == startDepth)
                break;

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "f")
                hasFormula = true;
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "v")
            {
                value = reader.ReadElementContentAsString();
                advance = false;
            }
            else if (cellType == "inlineStr" && reader.NodeType == XmlNodeType.Element && reader.LocalName == "t")
            {
                var segment = reader.ReadElementContentAsString();
                if (value == null)
                    value = segment;
                else
                    (inlineStringBuilder ??= new StringBuilder(value)).Append(segment);
                advance = false;
            }
        }

        if (cellType == "inlineStr" && inlineStringBuilder != null)
            value = inlineStringBuilder.ToString();

        return (DecodeCellValue(value, cellType), value, hasFormula);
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
    /// <returns>解码文本、原始值词法和公式存在标记，空值为 null。</returns>
    private async ValueTask<(string? Value, string? Raw, bool HasFormula)> ReadCellValueAsync(XmlReader reader, string? cellType)
    {
        if (reader.IsEmptyElement)
            return default;

        string? value = null;
        StringBuilder? inlineStringBuilder = null;
        var startDepth = reader.Depth;
        var hasFormula = false;
        var advance = true;

        while (!reader.EOF)
        {
            if (advance && !await reader.ReadAsync().ConfigureAwait(false)) break;
            advance = true;
            if (reader.NodeType == XmlNodeType.EndElement && reader.Depth == startDepth)
                break;

            if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "f")
                hasFormula = true;
            else if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "v")
            {
                value = await reader.ReadElementContentAsStringAsync().ConfigureAwait(false);
                advance = false;
            }
            else if (cellType == "inlineStr" && reader.NodeType == XmlNodeType.Element && reader.LocalName == "t")
            {
                var segment = await reader.ReadElementContentAsStringAsync().ConfigureAwait(false);
                if (value == null)
                    value = segment;
                else
                    (inlineStringBuilder ??= new StringBuilder(value)).Append(segment);
                advance = false;
            }
        }

        if (cellType == "inlineStr" && inlineStringBuilder != null)
            value = inlineStringBuilder.ToString();

        return (DecodeCellValue(value, cellType), value, hasFormula);
    }

    /// <summary>同步与异步读取共用类型解码，原始词法独立保留给格式检查。</summary>
    private string? DecodeCellValue(string? value, string? cellType)
    {
        if (value == null) return null;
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
        if (!Excel.SupportExcel(underlyingType))
            return value.FromSystemTextJsonString(underlyingType);
        if (underlyingType.IsPrimitive && underlyingType != typeof(bool) && underlyingType != typeof(char)
            && underlyingType != typeof(byte) && underlyingType != typeof(short) && underlyingType != typeof(int)
            && underlyingType != typeof(long) && underlyingType != typeof(float) && underlyingType != typeof(double))
            return Convert.ChangeType(value, underlyingType, CultureInfo.InvariantCulture);
        TryConvertValue(value, targetType, null, out var result);
        return result;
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
