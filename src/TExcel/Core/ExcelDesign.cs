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
        if (design.FrozenColumnCount < 0)
            throw new ArgumentOutOfRangeException(nameof(design), "冻结列数不能小于零。");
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
        if (design.CellFills.Count > 0)
            ApplyCellFills(archive, worksheetNamespace, sheetData, design.CellFills);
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
        if (design.FrozenColumnCount == 0)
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
        sheetView.AddFirst(
            new XElement(spreadsheetNamespace + "pane",
                new XAttribute("xSplit", design.FrozenColumnCount),
                new XAttribute("topLeftCell", $"{GetExcelColumnName(design.FrozenColumnCount + 1)}1"),
                new XAttribute("activePane", "topRight"),
                new XAttribute("state", "frozen")));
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
        var replacement = archive.CreateEntry(fullName, CompressionLevel.Fastest);
        using var stream = replacement.Open();
        document.Save(stream, SaveOptions.DisableFormatting);
    }
}
