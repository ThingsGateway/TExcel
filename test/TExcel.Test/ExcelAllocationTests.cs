using System.IO.Compression;
using System.Text;

namespace TExcel.Test;

/// <summary>通过真实工作簿验证字符串所有权、转义语义及固定行数的分配成本。</summary>
public sealed class ExcelAllocationTests(ITestOutputHelper output)
{
    /// <summary>共享字符串只解码一次，并在不同数据行间共享同一不可变字符串。</summary>
    [Fact]
    public void SharedEscapesAreDecodedOnceAndReused()
    {
        using var stream = CreateWorkbook(3, "_x005F_x0041_");
        using var reader = new ExcelReader(stream);
        var rows = reader.ReadSheetAsArray(hasHeader: false).ToArray();
        Assert.Equal(3, rows.Length);
        Assert.All(rows, row => Assert.Equal("_x0041_", row[0]));
        Assert.Same(rows[0][0], rows[1][0]);
        Assert.Same(rows[1][0], rows[2][0]);
    }

    /// <summary>共享文本与行内富文本的多段拼接、合法转义和非法转义，在同步及异步读取时必须一致。</summary>
    [Theory]
    [InlineData("<t>_x0041__x000D_</t>", "A\r")]
    [InlineData("<t>_x005F_x0041_</t>", "_x0041_")]
    [InlineData("<t>_x 041_|_xGGGG_|tail_</t>", "_x 041_|_xGGGG_|tail_")]
    [InlineData("<r><t>首</t></r><r><t>_x00</t></r><r><t>41_末</t></r>", "首A末")]
    [InlineData("<r><t></t></r><r><t>中</t></r><r><t></t></r><r><t>文😀</t></r>", "中文😀")]
    public async Task SharedAndInlineTextPreserveSegmentsAndEscapes(string fragments, string expected)
    {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/workbook.xml", "<workbook><sheets><sheet name=\"Sheet1\" sheetId=\"1\"/></sheets></workbook>");
            WriteEntry(archive, "xl/sharedStrings.xml", $"<sst><si>{fragments}</si></sst>");
            WriteEntry(archive, "xl/worksheets/sheet1.xml",
                $"<worksheet><sheetData><row><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"inlineStr\"><is>{fragments}</is></c></row></sheetData></worksheet>");
        }
        stream.Position = 0;
        using (var reader = new ExcelReader(stream, leaveOpen: true))
            Assert.Equal(new object?[] { expected, expected }, Assert.Single(reader.ReadSheetAsArray(hasHeader: false)));

        stream.Position = 0;
        using var asyncReader = new ExcelReader(stream, leaveOpen: true);
        var rows = await asyncReader.ReadSheetAsArrayAsync(hasHeader: false).ToListAsync();
        Assert.Equal(new object?[] { expected, expected }, Assert.Single(rows));
    }

    /// <summary>固定两万行负载排除文件生成和首次调用，记录同步读取的累计托管分配。</summary>
    [Fact]
    public void RepeatedSharedStringsAllocation()
    {
        using var stream = CreateWorkbook(20_000, "Motor_Speed_Channel_A");
        using (var warmup = new ExcelReader(stream, leaveOpen: true))
            Assert.Equal(20_000, warmup.ReadSheetAsDictionary(hasHeader: false).Count());
        stream.Position = 0;
        var before = GC.GetAllocatedBytesForCurrentThread();
        var count = 0;
        using (var reader = new ExcelReader(stream, leaveOpen: true))
        {
            foreach (var row in reader.ReadSheetAsDictionary(hasHeader: false))
            {
                if (row["Column1"] == "Motor_Speed_Channel_A")
                    count++;
            }
        }
        var allocated = GC.GetAllocatedBytesForCurrentThread() - before;
        output.WriteLine($"rows={count}, allocatedBytes={allocated}, bytesPerRow={allocated / (double)count:F1}");
        Assert.Equal(20_000, count);
        Assert.True(allocated < 8_000_000, $"共享字符串读取分配 {allocated} 字节，超过预热后的八百万字节回归门限。");
    }

    /// <summary>内存工作簿显式写入共享字符串，避免写入器策略影响读取基线。</summary>
    private static MemoryStream CreateWorkbook(int rows, string sharedText)
    {
        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/workbook.xml", "<workbook><sheets><sheet name=\"Sheet1\" sheetId=\"1\"/></sheets></workbook>");
            WriteEntry(archive, "xl/sharedStrings.xml", $"<sst><si><t>{sharedText}</t></si></sst>");
            var sheet = new StringBuilder("<worksheet><sheetData>");
            for (var i = 1; i <= rows; i++)
                sheet.Append($"<row r=\"{i}\"><c r=\"A{i}\" t=\"s\"><v>0</v></c></row>");
            sheet.Append("</sheetData></worksheet>");
            WriteEntry(archive, "xl/worksheets/sheet1.xml", sheet.ToString());
        }
        stream.Position = 0;
        return stream;
    }

    /// <summary>写入最小 XML 部件，关闭写入流后仍保留整个工作簿。</summary>
    private static void WriteEntry(ZipArchive archive, string name, string content)
    {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), Encoding.UTF8);
        writer.Write(content);
    }
}
