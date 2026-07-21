using System.IO.Compression;
using System.Xml.Linq;

namespace TExcel.Test;

/// <summary>
/// 验证 TExcel 对已生成工作簿应用通用布局和单元格样式。
/// </summary>
public sealed class ExcelDesignTests
{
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
