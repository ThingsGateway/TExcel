using System.IO.Compression;
using System.Text;

namespace TExcel.Test;

/// <summary>验证原始类型和公式缓存分离，防止配置导入把有损数值或公式当作手工文本。</summary>
public sealed class ExcelCellFactsTests
{
    /// <summary>稀疏行、共享公式、错误及内联文本均从同一读取过程取得，后续行不覆盖已交付事实。</summary>
    [Fact]
    public async Task RowsPreserveRawFactsAndCachedValuesAcrossSparseCells()
    {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/workbook.xml", "<workbook><sheets><sheet name=\"Facts\" sheetId=\"1\"/></sheets></workbook>");
            WriteEntry(archive, "xl/worksheets/sheet1.xml", """
                <worksheet><sheetData>
                <row r="17"><c r="B17"><f t="shared" si="0"/><v>1.234567890123456E+16</v></c><c r="D17" t="e"><v>#REF!</v></c><c r="F17" t="inlineStr"><is><t xml:space="preserve"> =hello </t></is></c><c r="G17" t="b"><v>1</v></c></row>
                <row r="21"><c r="A21"><v>0.01</v><f>1/100</f></c><c r="C21" t="inlineStr"><is><r><t>first</t></r><r><t>second</t></r></is></c></row>
                </sheetData></worksheet>
                """);
        }
        stream.Position = 0;
        using IExcelReader reader = new ExcelReader(stream, leaveOpen: true);
        var rows = reader.ReadSheetRows(hasHeader: false, includeCellFacts: true).ToArray();
        Assert.Equal(17, rows[0].Number);
        Assert.Equal(new ExcelCell(2, null, "1.234567890123456E+16", true), rows[0].Cells[0]);
        Assert.Equal(new ExcelCell(4, "e", "#REF!", false), rows[0].Cells[1]);
        Assert.Equal(" =hello ", rows[0].Values[5]);
        Assert.False(rows[0].Cells[2].HasFormula);
        Assert.Equal("1", rows[0].Cells[3].RawValue);
        Assert.Equal("True", rows[0].Values[6]);
        Assert.Equal(21, rows[1].Number);
        Assert.True(rows[1].Cells[0].HasFormula);
        Assert.Equal("firstsecond", rows[1].Values[2]);
        Assert.All(reader.ReadSheetRows(hasHeader: false), row => Assert.Empty(row.Cells));
        var asyncRows = await reader.ReadSheetAsArrayAsync(hasHeader: false).ToListAsync();
        Assert.Equal(rows[0].Values, asyncRows[0]);
        Assert.Equal(rows[1].Values, asyncRows[1]);
    }

    /// <summary>单行缺省引用或重复引用不能在交付行之前无限扩张值与原始事实缓冲。</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task OversizedPhysicalRowIsRejectedBeforeMaterialization(bool repeatedReference)
    {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/workbook.xml", "<workbook><sheets><sheet name=\"Facts\" sheetId=\"1\"/></sheets></workbook>");
            var cells = string.Concat(Enumerable.Repeat(repeatedReference ? "<c r=\"A1\"><v>1</v></c>" : "<c><v>1</v></c>", 16_385));
            WriteEntry(archive, "xl/worksheets/sheet1.xml", "<worksheet><sheetData><row r=\"1\">" + cells + "</row></sheetData></worksheet>");
        }
        stream.Position = 0;
        using var reader = new ExcelReader(stream, leaveOpen: true);
        Assert.Throws<InvalidDataException>(() => reader.ReadSheetRows(hasHeader: false, includeCellFacts: true).ToArray());
        Assert.Throws<InvalidDataException>(() => reader.ReadSheetAsArray(hasHeader: false).ToArray());
        await Assert.ThrowsAsync<InvalidDataException>(() => reader.ReadSheetAsArrayAsync(hasHeader: false).ToListAsync().AsTask());
    }

    /// <summary>显式无效列不能被当作缺省引用写到前列，合法最右列仍可正常读取。</summary>
    [Theory]
    [InlineData("XFD1", true)]
    [InlineData("XFE1", false)]
    [InlineData("ZZZZZZZZ1", false)]
    [InlineData("", false)]
    public void ExplicitColumnReferencesCannotFallbackToImplicitPositions(string reference, bool valid)
    {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/workbook.xml", "<workbook><sheets><sheet name=\"Facts\" sheetId=\"1\"/></sheets></workbook>");
            WriteEntry(archive, "xl/worksheets/sheet1.xml", $"<worksheet><sheetData><row r=\"1\"><c r=\"{reference}\"><v>1</v></c></row></sheetData></worksheet>");
        }
        stream.Position = 0;
        using var reader = new ExcelReader(stream, leaveOpen: true);
        if (!valid) Assert.Throws<InvalidDataException>(() => reader.ReadSheetRows(hasHeader: false, includeCellFacts: true).ToArray());
        else
        {
            var row = Assert.Single(reader.ReadSheetRows(hasHeader: false, includeCellFacts: true));
            Assert.Equal(16_384, row.Values.Length);
            Assert.Equal(new ExcelCell(16_384, null, "1", false), Assert.Single(row.Cells));
        }
    }

    /// <summary>测试仅生成必要工作簿部件，所有数据驻留于本例拥有的内存流。</summary>
    private static void WriteEntry(ZipArchive archive, string name, string text)
    {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(text);
    }
}
