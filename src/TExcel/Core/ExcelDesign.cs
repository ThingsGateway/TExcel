using System.Xml.Linq;

namespace TExcel;

/// <summary>
/// 定义单个工作表的列布局、冻结窗格和单元格填充样式。
/// </summary>
public sealed class ExcelWorksheetDesign
{
    /// <summary>
    /// 工作表序号，从一开始计数。
    /// </summary>
    public int WorksheetIndex { get; init; } = 1;

    /// <summary>
    /// 按工作表顺序应用的列布局。
    /// </summary>
    public IReadOnlyList<ExcelColumnDesign> Columns { get; init; } = [];

    /// <summary>
    /// 从左侧开始冻结的连续列数。
    /// </summary>
    public int FrozenColumnCount { get; init; }
    /// <summary>从顶部冻结的连续行数，可与冻结列同时使用。</summary>
    public int FrozenRowCount { get; init; }
    /// <summary>对实际数据矩形启用筛选，首行作为列头；空表不产生虚构数据行。</summary>
    public bool AutoFilter { get; init; }
    /// <summary>打印时在每页重复首行列头。</summary>
    public bool RepeatHeaderRow { get; init; }
    /// <summary>按一页宽度打印，纵向页数由实际数据决定。</summary>
    public bool FitToPageWidth { get; init; }
    /// <summary>打印使用横向纸张，默认纵向。</summary>
    public bool Landscape { get; init; }

    /// <summary>
    /// 按工作表绝对行列位置应用的单元格填充。
    /// </summary>
    public IReadOnlyList<ExcelCellFillDesign> CellFills { get; init; } = [];
}

/// <summary>
/// 定义工作表列的显示宽度。
/// </summary>
public sealed class ExcelColumnDesign
{
    /// <summary>
    /// 列宽像素值，由 TExcel 转换为 OpenXML 列宽单位。
    /// </summary>
    public double WidthPixels { get; init; }
    /// <summary>仅应用于数字单元格的显示格式，不修改原数值、不把文本身份转换成数字。</summary>
    public string? NumberFormat { get; init; }
    /// <summary>按本列宽度换行，并扩展实际行高以完整显示文本。</summary>
    public bool WrapText { get; init; }
}

/// <summary>
/// 定义单元格的纯色填充。
/// </summary>
public sealed class ExcelCellFillDesign
{
    /// <summary>
    /// 工作表行号，从一开始计数。
    /// </summary>
    public int RowNumber { get; init; }

    /// <summary>
    /// 工作表列号，从一开始计数。
    /// </summary>
    public int ColumnNumber { get; init; }

    /// <summary>
    /// 标准十六进制颜色，格式为井号加六位 RGB。
    /// </summary>
    public string Color { get; init; } = string.Empty;
}

/// <summary>
/// 提供已生成工作簿的布局与样式应用能力。
/// </summary>
public static partial class Excel
{
    /// <summary>
    /// 复用颜色校验字符集合，避免每次应用设计时重复构造搜索表。
    /// </summary>
    private static readonly SearchValues<char> s_hexColorDigits = SearchValues.Create("0123456789abcdefABCDEF");

    /// <summary>
    /// 对指定工作簿文件应用工作表设计。
    /// </summary>
    /// <param name="filePath">已生成的 XLSX 文件路径。</param>
    /// <param name="design">工作表设计。</param>
    public static void ApplyWorksheetDesign(string filePath, ExcelWorksheetDesign design)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        ArgumentNullException.ThrowIfNull(design);
        using var stream = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        ApplyWorksheetDesign(stream, design);
    }

    /// <summary>
    /// 对可读写且可定位的 XLSX 流应用工作表设计，并保持调用方流处于打开状态。
    /// </summary>
    /// <param name="stream">已生成的 XLSX 流。</param>
    /// <param name="design">工作表设计。</param>
    public static void ApplyWorksheetDesign(Stream stream, ExcelWorksheetDesign design)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(design);
        ValidateDesign(stream, design);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update, true);
        ApplyWorksheetDesign(archive, design);
    }

    /// <summary>
    /// 校验工作表设计和更新流满足 OpenXML 修改要求。
    /// </summary>
    /// <param name="stream">待更新流。</param>
    /// <param name="design">工作表设计。</param>
    private static void ValidateDesign(Stream stream, ExcelWorksheetDesign design)
    {
        if (!stream.CanRead || !stream.CanWrite || !stream.CanSeek)
            throw new ArgumentException("Excel 设计要求流同时支持读取、写入和定位。", nameof(stream));
        if (design.WorksheetIndex < 1)
            throw new ArgumentOutOfRangeException(nameof(design), "工作表序号必须从一开始计数。");
        if (design.FrozenColumnCount is < 0 or > 16383 || design.FrozenRowCount is < 0 or > 1048575)
            throw new ArgumentOutOfRangeException(nameof(design), "冻结行列数超出工作表范围。");
        if (design.Columns.Any(column => column.NumberFormat is not null && string.IsNullOrWhiteSpace(column.NumberFormat)))
            throw new ArgumentException("数字格式不能为空白。", nameof(design));
        if (design.Columns.Any(column => !double.IsFinite(column.WidthPixels) || column.WidthPixels <= 0))
            throw new ArgumentOutOfRangeException(nameof(design), "列宽必须是大于零的有限像素值。");
        if (design.CellFills.Any(fill => fill.RowNumber < 1 || fill.ColumnNumber < 1 || !IsHexColor(fill.Color)))
            throw new ArgumentException("单元格填充必须提供大于零的行列号和有效十六进制颜色。", nameof(design));
    }

    /// <summary>
    /// 在工作簿归档中更新目标工作表及共享样式表。
    /// </summary>
    /// <param name="archive">工作簿归档。</param>
    /// <param name="design">工作表设计。</param>
    private static void ApplyWorksheetDesign(ZipArchive archive, ExcelWorksheetDesign design)
    {
        var worksheetEntry = archive.GetEntry($"xl/worksheets/sheet{design.WorksheetIndex}.xml")
            ?? throw new InvalidDataException("Excel 工作表条目不存在。");
        var worksheet = LoadDesignXml(worksheetEntry);
        var worksheetNamespace = worksheet.Root?.Name.Namespace
            ?? throw new InvalidDataException("Excel 工作表命名空间不存在。");
        var sheetData = worksheet.Root?.Element(worksheetNamespace + "sheetData")
            ?? throw new InvalidDataException("Excel 工作表数据不存在。");

        ApplyColumnLayout(worksheet, worksheetNamespace, sheetData, design);
        ApplyReportLayout(archive, worksheet, worksheetNamespace, sheetData, design);
        if (design.Columns.Any(column => column.NumberFormat is not null))
            ApplyNumberFormats(archive, worksheetNamespace, sheetData, design.Columns);
        if (design.CellFills.Count > 0)
            ApplyCellFills(archive, worksheetNamespace, sheetData, design.CellFills);
        if (design.Columns.Any(column => column.WrapText))
            ApplyWrappedColumns(archive, worksheetNamespace, sheetData, design.Columns);
        ReplaceDesignXml(worksheetEntry, worksheet);
    }

    /// <summary>
    /// 更新列宽和横向冻结窗格，同时保留工作表其他视图设置。
    /// </summary>
    /// <param name="worksheet">工作表文档。</param>
    /// <param name="spreadsheetNamespace">工作表命名空间。</param>
    /// <param name="sheetData">工作表数据节点。</param>
    /// <param name="design">工作表设计。</param>
    private static void ApplyColumnLayout(
        XDocument worksheet,
        XNamespace spreadsheetNamespace,
        XElement sheetData,
        ExcelWorksheetDesign design)
    {
        var existingColumns = worksheet.Root?.Element(spreadsheetNamespace + "cols");
        if (design.Columns.Count > 0)
        {
            var columns = new XElement(spreadsheetNamespace + "cols",
                design.Columns.Select((column, index) =>
                    new XElement(spreadsheetNamespace + "col",
                        new XAttribute("min", index + 1),
                        new XAttribute("max", index + 1),
                        new XAttribute("width", ConvertPixelWidth(column.WidthPixels)),
                        new XAttribute("customWidth", 1))));
            if (existingColumns is null)
                sheetData.AddBeforeSelf(columns);
            else
                existingColumns.ReplaceWith(columns);
        }

        var sheetViews = worksheet.Root?.Element(spreadsheetNamespace + "sheetViews");
        var sheetView = sheetViews?.Element(spreadsheetNamespace + "sheetView");
        sheetView?.Element(spreadsheetNamespace + "pane")?.Remove();
        if (design.FrozenColumnCount == 0 && design.FrozenRowCount == 0)
            return;

        if (sheetViews is null)
        {
            sheetViews = new XElement(spreadsheetNamespace + "sheetViews");
            (worksheet.Root?.Element(spreadsheetNamespace + "cols") ?? sheetData).AddBeforeSelf(sheetViews);
        }
        if (sheetView is null)
        {
            sheetView = new XElement(spreadsheetNamespace + "sheetView", new XAttribute("workbookViewId", 0));
            sheetViews.Add(sheetView);
        }
        sheetView.Elements(spreadsheetNamespace + "selection").Remove();
        var activePane = design.FrozenRowCount > 0 ? design.FrozenColumnCount > 0 ? "bottomRight" : "bottomLeft" : "topRight";
        var firstCell = $"{GetExcelColumnName(design.FrozenColumnCount + 1)}{design.FrozenRowCount + 1}";
        sheetView.AddFirst(new XElement(spreadsheetNamespace + "pane",
            design.FrozenColumnCount > 0 ? new XAttribute("xSplit", design.FrozenColumnCount) : null,
            design.FrozenRowCount > 0 ? new XAttribute("ySplit", design.FrozenRowCount) : null,
            new XAttribute("topLeftCell", firstCell), new XAttribute("activePane", activePane), new XAttribute("state", "frozen")));
        sheetView.Add(new XElement(spreadsheetNamespace + "selection", new XAttribute("pane", activePane),
            new XAttribute("activeCell", firstCell), new XAttribute("sqref", firstCell)));
    }

    /// <summary>按实际单元格范围设置筛选及打印参数，打印标题中的工作表名称使用公式转义。</summary>
    private static void ApplyReportLayout(ZipArchive archive, XDocument worksheet, XNamespace ns, XElement sheetData, ExcelWorksheetDesign design)
    {
        var root = worksheet.Root!;
        var rows = sheetData.Elements(ns + "row");
        var lastRow = rows.Select(row => (int?)row.Attribute("r") ?? 0).DefaultIfEmpty().Max();
        var lastColumn = sheetData.Descendants(ns + "c").Select(cell => ColumnIndex((string?)cell.Attribute("r"))).DefaultIfEmpty().Max();
        root.Element(ns + "autoFilter")?.Remove();
        if (design.AutoFilter && lastRow > 0 && lastColumn > 0)
            sheetData.AddAfterSelf(new XElement(ns + "autoFilter", new XAttribute("ref", $"A1:{GetExcelColumnName(lastColumn)}{lastRow}")));
        if (design.FitToPageWidth)
        {
            var properties = root.Element(ns + "sheetPr");
            if (properties is null) { properties = new XElement(ns + "sheetPr"); root.AddFirst(properties); }
            var setupProperties = properties.Element(ns + "pageSetUpPr");
            if (setupProperties is null) { setupProperties = new XElement(ns + "pageSetUpPr"); properties.Add(setupProperties); }
            setupProperties.SetAttributeValue("fitToPage", 1);
        }
        if (design.FitToPageWidth || design.Landscape || design.RepeatHeaderRow)
        {
            root.Element(ns + "pageMargins")?.Remove();
            root.Element(ns + "pageSetup")?.Remove();
            var anchor = root.Elements().Last(element => element.Name == ns + "sheetData" || element.Name == ns + "autoFilter"
                || element.Name == ns + "mergeCells" || element.Name == ns + "printOptions");
            var margins = new XElement(ns + "pageMargins", new XAttribute("left", 0.3), new XAttribute("right", 0.3),
                new XAttribute("top", 0.5), new XAttribute("bottom", 0.5), new XAttribute("header", 0.2), new XAttribute("footer", 0.2));
            anchor.AddAfterSelf(margins);
            margins.AddAfterSelf(new XElement(ns + "pageSetup", new XAttribute("paperSize", 9),
                new XAttribute("orientation", design.Landscape ? "landscape" : "portrait"),
                design.FitToPageWidth ? new XAttribute("fitToWidth", 1) : null, design.FitToPageWidth ? new XAttribute("fitToHeight", 0) : null));
        }
        if (!design.RepeatHeaderRow) return;
        var entry = archive.GetEntry("xl/workbook.xml") ?? throw new InvalidDataException("Excel 工作簿条目不存在。");
        var workbook = LoadDesignXml(entry);
        var sheets = workbook.Root!.Element(ns + "sheets")!;
        var sheet = sheets.Elements(ns + "sheet").ElementAt(design.WorksheetIndex - 1);
        var names = workbook.Root.Element(ns + "definedNames");
        if (names is null) { names = new XElement(ns + "definedNames"); sheets.AddAfterSelf(names); }
        names.Elements(ns + "definedName").Where(item => (string?)item.Attribute("name") == "_xlnm.Print_Titles"
            && (int?)item.Attribute("localSheetId") == design.WorksheetIndex - 1).Remove();
        names.Add(new XElement(ns + "definedName", new XAttribute("name", "_xlnm.Print_Titles"),
            new XAttribute("localSheetId", design.WorksheetIndex - 1), $"'{((string)sheet.Attribute("name")!).Replace("'", "''", StringComparison.Ordinal)}'!$1:$1"));
        ReplaceDesignXml(entry, workbook);
    }

    /// <summary>以列格式克隆数字单元格样式，保留已有日期、填充及边框，且不舍入存储数值。</summary>
    private static void ApplyNumberFormats(ZipArchive archive, XNamespace ns, XElement sheetData, IReadOnlyList<ExcelColumnDesign> columns)
    {
        var entry = archive.GetEntry("xl/styles.xml") ?? throw new InvalidDataException("Excel 样式条目不存在。");
        var styles = LoadDesignXml(entry);
        var formats = styles.Root!.Element(ns + "numFmts");
        if (formats is null) { formats = new XElement(ns + "numFmts"); styles.Root.AddFirst(formats); }
        var xfs = styles.Root.Element(ns + "cellXfs") ?? throw new InvalidDataException("Excel 单元格格式不存在。");
        var existing = xfs.Elements(ns + "xf").ToList();
        var numbers = formats.Elements(ns + "numFmt").ToDictionary(item => (string)item.Attribute("formatCode")!, item => (int)item.Attribute("numFmtId")!, StringComparer.Ordinal);
        var nextId = Math.Max(164, numbers.Values.DefaultIfEmpty(163).Max() + 1);
        var cache = new Dictionary<(int Style, string Format), int>();
        foreach (var cell in sheetData.Descendants(ns + "c"))
        {
            var column = ColumnIndex((string?)cell.Attribute("r"));
            if (column < 1 || column > columns.Count || columns[column - 1].NumberFormat is not { } format
                || cell.Element(ns + "v") is null || (string?)cell.Attribute("t") is not (null or "n")) continue;
            var baseId = (int?)cell.Attribute("s") ?? 0;
            if (!cache.TryGetValue((baseId, format), out var styleId))
            {
                if (!numbers.TryGetValue(format, out var numberId))
                {
                    numberId = nextId++; numbers[format] = numberId;
                    formats.Add(new XElement(ns + "numFmt", new XAttribute("numFmtId", numberId), new XAttribute("formatCode", format)));
                }
                if ((int?)existing[baseId].Attribute("numFmtId") == numberId)
                {
                    cache[(baseId, format)] = baseId;
                    continue;
                }
                var style = new XElement(existing[baseId]);
                style.SetAttributeValue("numFmtId", numberId); style.SetAttributeValue("applyNumberFormat", 1);
                styleId = existing.Count; existing.Add(style); xfs.Add(style); cache[(baseId, format)] = styleId;
            }
            cell.SetAttributeValue("s", styleId);
        }
        formats.SetAttributeValue("count", formats.Elements().Count());
        xfs.SetAttributeValue("count", existing.Count);
        ReplaceDesignXml(entry, styles);
    }

    /// <summary>解析单元格引用的列号，不将行号或空引用误计为列。</summary>
    private static int ColumnIndex(string? reference)
    {
        var value = 0;
        foreach (var character in reference ?? string.Empty)
        {
            if (character is < 'A' or > 'Z') break;
            value = checked(value * 26 + character - 'A' + 1);
        }
        return value;
    }

    /// <summary>
    /// 把像素列宽转换为 Excel 字符宽度并限制在 OpenXML 合法范围内。
    /// </summary>
    /// <param name="widthPixels">像素列宽。</param>
    /// <returns>Excel 字符宽度。</returns>
    private static double ConvertPixelWidth(double widthPixels) =>
        Math.Round(Math.Clamp((widthPixels - 5d) / 7d, 1d, 255d), 2);

    /// <summary>
    /// 为目标单元格创建或复用填充样式，并保留单元格原有数字格式。
    /// </summary>
    /// <param name="archive">工作簿归档。</param>
    /// <param name="spreadsheetNamespace">工作表命名空间。</param>
    /// <param name="sheetData">工作表数据节点。</param>
    /// <param name="cellFills">单元格填充定义。</param>
    private static void ApplyCellFills(
        ZipArchive archive,
        XNamespace spreadsheetNamespace,
        XElement sheetData,
        IReadOnlyList<ExcelCellFillDesign> cellFills)
    {
        var stylesEntry = archive.GetEntry("xl/styles.xml")
            ?? throw new InvalidDataException("Excel 样式条目不存在。");
        var styles = LoadDesignXml(stylesEntry);
        var stylesNamespace = styles.Root?.Name.Namespace
            ?? throw new InvalidDataException("Excel 样式命名空间不存在。");
        var fills = styles.Root?.Element(stylesNamespace + "fills")
            ?? throw new InvalidDataException("Excel 填充集合不存在。");
        var cellFormats = styles.Root?.Element(stylesNamespace + "cellXfs")
            ?? throw new InvalidDataException("Excel 单元格格式集合不存在。");
        var rowByNumber = sheetData.Elements(spreadsheetNamespace + "row")
            .Where(row => (int?)row.Attribute("r") is > 0)
            .ToDictionary(row => (int)row.Attribute("r")!);
        var fillIds = ReadExistingFillIds(fills, stylesNamespace);
        var styleIds = new Dictionary<(int BaseStyleId, string Color), int>();

        foreach (var fill in cellFills)
        {
            if (!rowByNumber.TryGetValue(fill.RowNumber, out var row))
                continue;
            var reference = $"{GetExcelColumnName(fill.ColumnNumber)}{fill.RowNumber}";
            var cell = row.Elements(spreadsheetNamespace + "c")
                .FirstOrDefault(item => string.Equals((string?)item.Attribute("r"), reference, StringComparison.OrdinalIgnoreCase));
            if (cell is null)
                continue;
            var baseStyleId = (int?)cell.Attribute("s") ?? 0;
            var normalizedColor = fill.Color.Trim().ToUpperInvariant();
            var styleKey = (baseStyleId, normalizedColor);
            if (!styleIds.TryGetValue(styleKey, out var styleId))
            {
                var fillId = GetOrCreateDesignFillId(fills, stylesNamespace, normalizedColor, fillIds);
                styleId = CreateDesignFillStyle(cellFormats, baseStyleId, fillId);
                styleIds[styleKey] = styleId;
            }
            cell.SetAttributeValue("s", styleId);
        }

        fills.SetAttributeValue("count", fills.Elements(stylesNamespace + "fill").Count());
        cellFormats.SetAttributeValue("count", cellFormats.Elements(stylesNamespace + "xf").Count());
        ReplaceDesignXml(stylesEntry, styles);
    }

    /// <summary>
    /// 读取工作簿已有纯色填充，避免为相同颜色重复创建填充记录。
    /// </summary>
    /// <param name="fills">填充集合。</param>
    /// <param name="spreadsheetNamespace">样式命名空间。</param>
    /// <returns>颜色到填充编号的映射。</returns>
    private static Dictionary<string, int> ReadExistingFillIds(XElement fills, XNamespace spreadsheetNamespace)
    {
        var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var items = fills.Elements(spreadsheetNamespace + "fill").ToList();
        for (var index = 0; index < items.Count; index++)
        {
            var rgb = (string?)items[index]
                .Element(spreadsheetNamespace + "patternFill")?
                .Element(spreadsheetNamespace + "fgColor")?
                .Attribute("rgb");
            if (rgb?.Length == 8)
                result[$"#{rgb[2..]}"] = index;
        }
        return result;
    }

    /// <summary>
    /// 创建或复用指定十六进制颜色的纯色填充。
    /// </summary>
    /// <param name="fills">填充集合。</param>
    /// <param name="spreadsheetNamespace">样式命名空间。</param>
    /// <param name="color">规范化十六进制颜色。</param>
    /// <param name="fillIds">颜色到填充编号的映射。</param>
    /// <returns>填充编号。</returns>
    private static int GetOrCreateDesignFillId(
        XElement fills,
        XNamespace spreadsheetNamespace,
        string color,
        IDictionary<string, int> fillIds)
    {
        if (fillIds.TryGetValue(color, out var fillId))
            return fillId;
        fillId = fills.Elements(spreadsheetNamespace + "fill").Count();
        fills.Add(
            new XElement(spreadsheetNamespace + "fill",
                new XElement(spreadsheetNamespace + "patternFill",
                    new XAttribute("patternType", "solid"),
                    new XElement(spreadsheetNamespace + "fgColor", new XAttribute("rgb", $"FF{color[1..]}")),
                    new XElement(spreadsheetNamespace + "bgColor", new XAttribute("indexed", "64")))));
        fillIds[color] = fillId;
        return fillId;
    }

    /// <summary>
    /// 复制基础单元格格式并仅覆盖填充编号。
    /// </summary>
    /// <param name="cellFormats">单元格格式集合。</param>
    /// <param name="baseStyleId">基础格式编号。</param>
    /// <param name="fillId">填充编号。</param>
    /// <returns>新格式编号。</returns>
    private static int CreateDesignFillStyle(XElement cellFormats, int baseStyleId, int fillId)
    {
        var formats = cellFormats.Elements().ToList();
        if (formats.Count == 0)
            throw new InvalidDataException("Excel 单元格格式集合为空。");
        if (baseStyleId < 0 || baseStyleId >= formats.Count)
            baseStyleId = 0;
        var format = new XElement(formats[baseStyleId]);
        format.SetAttributeValue("fillId", fillId);
        format.SetAttributeValue("applyFill", 1);
        var styleId = formats.Count;
        cellFormats.Add(format);
        return styleId;
    }

    /// <summary>
    /// 把从一开始的列序号转换为 Excel A1 列名。
    /// </summary>
    /// <param name="oneBasedIndex">从一开始的列序号。</param>
    /// <returns>Excel 列名。</returns>
    private static string GetExcelColumnName(int oneBasedIndex)
    {
        var result = string.Empty;
        while (oneBasedIndex > 0)
        {
            oneBasedIndex--;
            result = (char)('A' + oneBasedIndex % 26) + result;
            oneBasedIndex /= 26;
        }
        return result;
    }

    /// <summary>
    /// 判断颜色是否为井号加六位十六进制字符。
    /// </summary>
    /// <param name="color">颜色文本。</param>
    /// <returns>格式有效时返回真。</returns>
    private static bool IsHexColor(string? color) =>
        color?.Length == 7 && color[0] == '#' && color.AsSpan(1).IndexOfAnyExcept(s_hexColorDigits) < 0;

    /// <summary>
    /// 从 ZIP 条目读取 XML 文档。
    /// </summary>
    /// <param name="entry">ZIP 条目。</param>
    /// <returns>XML 文档。</returns>
    private static XDocument LoadDesignXml(ZipArchiveEntry entry)
    {
        using var stream = entry.Open();
        return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
    }

    /// <summary>
    /// 替换 ZIP 中的 XML 条目，避免更新模式留下重复文件名。
    /// </summary>
    /// <param name="entry">原 ZIP 条目。</param>
    /// <param name="document">新 XML 文档。</param>
    private static void ReplaceDesignXml(ZipArchiveEntry entry, XDocument document)
    {
        var archive = entry.Archive;
        var fullName = entry.FullName;
        entry.Delete();
        var replacement = archive.CreateEntry(fullName, Internal.OpenXmlConstants.EntryCompression);
        using var stream = replacement.Open();
        document.Save(stream, SaveOptions.DisableFormatting);
    }
}
