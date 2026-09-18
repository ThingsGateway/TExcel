using System.IO.Compression;
using System.Xml.Linq;

namespace TExcel.Test;

/// <summary>
/// 验证 TExcel 对已生成工作簿应用通用布局和单元格样式。
/// </summary>
public sealed class ExcelDesignTests
{
    /// <summary>长中文状态换行后打印行高必须扩展，重复应用不重复样式，并保留金额精度与文本身份。</summary>
    [Fact]
    public async Task WrappedColumnsKeepValuesAndExpandPrintedRows()
    {
        using var stream = new MemoryStream();
        var description = "全量账本电量平衡，实际读数未覆盖账期精确边界，请核实采样覆盖与未分配电量。";
        await using (var writer = new ExcelWriter(stream, leaveOpen: true))
            await writer.WriteSheetAsync(new[] { new Dictionary<string, object?> { ["核对说明"] = description, ["金额"] = 1.23456789m, ["标识"] = "123456789012345678" } });
        var design = new ExcelWorksheetDesign
        {
            Columns = [new() { WidthPixels = 120, WrapText = true },
            new() { WidthPixels = 100, NumberFormat = "0.0000" }, new() { WidthPixels = 170 }]
        };
        Excel.ApplyWorksheetDesign(stream, design);
        int count;
        using (var first = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true))
            count = LoadEntryXml(first, "xl/styles.xml").Descendants().Count(item => item.Name.LocalName == "xf");
        Excel.ApplyWorksheetDesign(stream, design);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var sheet = LoadEntryXml(archive, "xl/worksheets/sheet1.xml");
        var styles = LoadEntryXml(archive, "xl/styles.xml");
        var ns = sheet.Root!.Name.Namespace;
        Assert.True((double?)sheet.Descendants(ns + "row").Single(row => (int?)row.Attribute("r") == 2).Attribute("ht") > 60);
        Assert.Equal(count, styles.Descendants(ns + "xf").Count());
        var text = sheet.Descendants(ns + "c").Single(cell => (string?)cell.Attribute("r") == "A2");
        var strings = LoadEntryXml(archive, "xl/sharedStrings.xml").Root!.Elements(ns + "si").ToArray();
        Assert.Equal(description, strings[(int)text.Element(ns + "v")!].Value);
        var style = styles.Root!.Element(ns + "cellXfs")!.Elements().ElementAt((int)text.Attribute("s")!);
        Assert.Equal("1", (string?)style.Element(ns + "alignment")!.Attribute("wrapText"));
        Assert.Equal("1.23456789", sheet.Descendants(ns + "c").Single(cell => (string?)cell.Attribute("r") == "B2").Element(ns + "v")!.Value);
        var identity = sheet.Descendants(ns + "c").Single(cell => (string?)cell.Attribute("r") == "C2");
        Assert.Equal("s", (string?)identity.Attribute("t"));
        Assert.Equal("123456789012345678", strings[(int)identity.Element(ns + "v")!].Value);
    }

    /// <summary>费用报表设置必须保留高精度数值和空值，筛选范围不含伪行，重复应用不重复定义打印标题。</summary>
    [Fact]
    public async Task ReportDesignPreservesValuesAndWritesFilterFreezeAndPrintSettings()
    {
        using var stream = new MemoryStream();
        await using (var writer = new ExcelWriter(stream, leaveOpen: true))
            await writer.WriteSheetAsync(new[]
            {
                new Dictionary<string, object?> { ["户"] = "=1+1", ["电量"] = 0.123456789m, ["金额"] = 9.87654m },
                new Dictionary<string, object?> { ["户"] = "无数据", ["电量"] = null, ["金额"] = null }
            }, "Owner's bill");
        var design = new ExcelWorksheetDesign
        {
            FrozenRowCount = 1,
            FrozenColumnCount = 1,
            AutoFilter = true,
            RepeatHeaderRow = true,
            FitToPageWidth = true,
            Landscape = true,
            Columns = [new() { WidthPixels = 240 }, new() { WidthPixels = 130, NumberFormat = "0.000" }, new() { WidthPixels = 130, NumberFormat = "0.0000" }]
        };
        Excel.ApplyWorksheetDesign(stream, design);
        Excel.ApplyWorksheetDesign(stream, design);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var sheet = LoadEntryXml(archive, "xl/worksheets/sheet1.xml");
        var styles = LoadEntryXml(archive, "xl/styles.xml");
        var workbook = LoadEntryXml(archive, "xl/workbook.xml");
        var ns = sheet.Root!.Name.Namespace;
        Assert.Equal("B2", (string?)sheet.Descendants(ns + "pane").Single().Attribute("topLeftCell"));
        Assert.Equal("bottomRight", (string?)sheet.Descendants(ns + "selection").Single().Attribute("pane"));
        Assert.Equal("A1:C3", (string?)sheet.Root.Element(ns + "autoFilter")!.Attribute("ref"));
        Assert.Equal("0", (string?)sheet.Root.Element(ns + "pageSetup")!.Attribute("fitToHeight"));
        Assert.Equal("1", (string?)sheet.Root.Element(ns + "sheetPr")!.Element(ns + "pageSetUpPr")!.Attribute("fitToPage"));
        Assert.Equal("'Owner''s bill'!$1:$1", workbook.Descendants(ns + "definedName").Single().Value);
        var energy = sheet.Descendants(ns + "c").Single(cell => (string?)cell.Attribute("r") == "B2");
        Assert.Equal("0.123456789", energy.Element(ns + "v")!.Value);
        var style = styles.Root!.Element(ns + "cellXfs")!.Elements().ElementAt((int)energy.Attribute("s")!);
        Assert.Equal("0.000", styles.Descendants(ns + "numFmt").Single(item => (string?)item.Attribute("numFmtId") == (string?)style.Attribute("numFmtId")).Attribute("formatCode")!.Value);
        Assert.DoesNotContain(sheet.Descendants(ns + "c"), cell => (string?)cell.Attribute("r") is "B3" or "C3" && cell.Element(ns + "v") is not null);
        Assert.Empty(sheet.Descendants(ns + "f"));
    }

    /// <summary>没有数据的表头仍可筛选和打印，数字格式不能误施加到文字列头。</summary>
    [Fact]
    public async Task HeaderOnlyReportRemainsAHeaderOnlySheet()
    {
        using var stream = new MemoryStream();
        await using (var writer = new ExcelWriter(stream, leaveOpen: true))
            await writer.WriteSheetAsync(new[] { new Dictionary<string, object?> { ["金额"] = "金额" } }, printHeader: false);
        Excel.ApplyWorksheetDesign(stream, new() { FrozenRowCount = 1, AutoFilter = true, Columns = [new() { WidthPixels = 120, NumberFormat = "0.00" }] });
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        var sheet = LoadEntryXml(archive, "xl/worksheets/sheet1.xml");
        var ns = sheet.Root!.Name.Namespace;
        Assert.Single(sheet.Descendants(ns + "row"));
        Assert.Equal("A1:A1", (string?)sheet.Root.Element(ns + "autoFilter")!.Attribute("ref"));
        Assert.Null(sheet.Descendants(ns + "c").Single().Attribute("s"));
    }

    /// <summary>
    /// 列宽、冻结列和填充色应写入 OpenXML，日期单元格的原数字格式必须保留。
    /// </summary>
    [Fact]
    public async Task ApplyWorksheetDesignWritesLayoutAndPreservesBaseStyle()
    {
        var path = Path.Combine(Path.GetTempPath(), $"texcel-design-{Guid.NewGuid():N}.xlsx");
        try
        {
            var rows = new List<IDictionary<string, object?>>
            {
                new Dictionary<string, object?>
                {
                    ["时间"] = new DateTime(2026, 7, 21, 12, 30, 0, DateTimeKind.Utc),
                    ["压力"] = 12.5m
                }
            };
            using (var writer = new ExcelWriter(path))
            {
                await writer.WriteSheetAsync(rows, "Report");
                await writer.CompleteAsync();
            }

            Excel.ApplyWorksheetDesign(path, new ExcelWorksheetDesign
            {
                Columns =
                [
                    new() { WidthPixels = 220 },
                    new() { WidthPixels = 180 }
                ],
                FrozenColumnCount = 1,
                CellFills =
                [
                    new() { RowNumber = 2, ColumnNumber = 1, Color = "#f56c6c" }
                ]
            });

            using var archive = ZipFile.OpenRead(path);
            var styles = LoadEntryXml(archive, "xl/styles.xml");
            var worksheet = LoadEntryXml(archive, "xl/worksheets/sheet1.xml");
            var spreadsheetNamespace = styles.Root!.Name.Namespace;
            var fillColors = styles.Descendants(spreadsheetNamespace + "fgColor")
                .Select(item => (string?)item.Attribute("rgb"))
                .ToList();
            var columns = worksheet.Descendants(spreadsheetNamespace + "col").ToList();
            var pane = worksheet.Descendants(spreadsheetNamespace + "pane").Single();
            var firstDataCell = worksheet.Descendants(spreadsheetNamespace + "c")
                .Single(cell => string.Equals((string?)cell.Attribute("r"), "A2", StringComparison.Ordinal));
            var cellFormats = styles.Descendants(spreadsheetNamespace + "cellXfs")
                .Elements(spreadsheetNamespace + "xf")
                .ToList();
            var styledFormat = cellFormats[(int)firstDataCell.Attribute("s")!];

            Assert.Contains("FFF56C6C", fillColors);
            Assert.Equal("30.71", (string?)columns[0].Attribute("width"));
            Assert.Equal("1", (string?)pane.Attribute("xSplit"));
            Assert.Equal("B1", (string?)pane.Attribute("topLeftCell"));
            Assert.Equal("164", (string?)styledFormat.Attribute("numFmtId"));
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
        }
    }

    /// <summary>
    /// 非法工作表序号、列宽、单元格位置和颜色必须在修改工作簿前被拒绝。
    /// </summary>
    [Fact]
    public void ApplyWorksheetDesignRejectsInvalidDesign()
    {
        using var stream = new MemoryStream();

        Assert.Throws<ArgumentOutOfRangeException>(() => Excel.ApplyWorksheetDesign(stream, new() { WorksheetIndex = 0 }));
        Assert.Throws<ArgumentOutOfRangeException>(() => Excel.ApplyWorksheetDesign(stream, new()
        {
            Columns = [new() { WidthPixels = 0 }]
        }));
        Assert.Throws<ArgumentException>(() => Excel.ApplyWorksheetDesign(stream, new()
        {
            CellFills = [new() { RowNumber = 0, ColumnNumber = 1, Color = "red" }]
        }));
    }

    /// <summary>
    /// 从工作簿 ZIP 中读取指定 XML 条目。
    /// </summary>
    /// <param name="archive">工作簿归档。</param>
    /// <param name="entryName">XML 条目名称。</param>
    /// <returns>解析后的 XML 文档。</returns>
    private static XDocument LoadEntryXml(ZipArchive archive, string entryName)
    {
        using var stream = archive.GetEntry(entryName)!.Open();
        return XDocument.Load(stream);
    }
}
