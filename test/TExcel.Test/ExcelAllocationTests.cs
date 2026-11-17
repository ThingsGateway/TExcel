using System.IO.Compression;
using System.Text;

namespace TExcel.Test;

/// <summary>通过真实工作簿验证字符串所有权、转义语义及固定行数的分配成本。</summary>
public sealed class ExcelAllocationTests(ITestOutputHelper output)
{
    /// <summary>同一稀疏工作表经过全部公开投影时，缺省引用保留类型，宽行不越界且旧行不被复用缓冲覆盖。</summary>
    [Fact]
    public async Task SparseRowsPreserveTypesAndOwnedValuesAcrossProjections()
    {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteEntry(archive, "xl/workbook.xml", "<workbook><sheets><sheet name=\"Sheet1\" sheetId=\"1\"/></sheets></workbook>");
            WriteEntry(archive, "xl/sharedStrings.xml", "<sst><si><t>shared</t></si></sst>");
            WriteEntry(archive, "xl/worksheets/sheet1.xml", """
                <worksheet><sheetData>
                <row><c t="inlineStr"><is><t>Id</t></is></c><c t="inlineStr"><is><t>Name</t></is></c><c t="inlineStr"><is><t>Age</t></is></c></row>
                <row r="4"><c><v>7</v></c><c t="s"><v>0</v></c><c r="D4" t="b"><v>1</v></c></row>
                <row><c r="C5"><v>22</v></c></row>
                </sheetData></worksheet>
                """);
        }
        stream.Position = 0;
        using var reader = new ExcelReader(stream, leaveOpen: true);
        var arrays = reader.ReadSheetAsArray().ToArray();
        Assert.Equal(new object?[] { "7", "shared", null, "True" }, arrays[0]);
        Assert.Equal(new object?[] { null, null, "22" }, arrays[1]);
        var dictionaries = reader.ReadSheetAsDictionary().ToArray();
        Assert.Equal("True", dictionaries[0]["Column4"]);
        Assert.Equal("22", dictionaries[1]["Age"]);
        var entities = reader.ReadSheet<TestModels.SimpleModel>().ToArray();
        Assert.Equal(7, entities[0].Id);
        Assert.Equal("shared", entities[0].Name);
        Assert.Equal(22, entities[1].Age);
        var asyncArrays = await reader.ReadSheetAsArrayAsync().ToListAsync();
        var asyncDictionaries = await reader.ReadSheetAsDictionaryAsync().ToListAsync();
        var asyncEntities = await reader.ReadSheetAsync<TestModels.SimpleModel>().ToListAsync();
        Assert.Equal(arrays[0], asyncArrays[0]);
        Assert.Equal(arrays[1], asyncArrays[1]);
        Assert.Equal(dictionaries[0], asyncDictionaries[0]);
        Assert.Equal(entities[0].Name, asyncEntities[0].Name);
        Assert.Equal(22, asyncEntities[1].Age);
    }

    /// <summary>公共列合同覆盖同序、默认序和忽略，同步及异步写出共用包事实与共享字符串计数。</summary>
    [Fact]
    public async Task WritersShareColumnOrderAndPackageFacts()
    {
        var data = new[] { new ColumnOrderModel(), new ColumnOrderModel() };
        using var csv = new MemoryStream();
        using (var writer = new CsvWriter(csv, leaveOpen: true)) { writer.WriteSheet(data); writer.Complete(); }
        Assert.StartsWith("First,Second,Last", Encoding.UTF8.GetString(csv.ToArray()).TrimStart('\uFEFF'));
        using var sync = new MemoryStream();
        using (var writer = new ExcelWriter(sync, leaveOpen: true)) { writer.WriteSheet(data); writer.Complete(); }
        using var asyncStream = new MemoryStream();
        await using (var writer = new ExcelWriter(asyncStream, leaveOpen: true)) { await writer.WriteSheetAsync(data); await writer.CompleteAsync(); }
        sync.Position = 0;
        asyncStream.Position = 0;
        using var syncArchive = new ZipArchive(sync, ZipArchiveMode.Read, leaveOpen: true);
        using var asyncArchive = new ZipArchive(asyncStream, ZipArchiveMode.Read, leaveOpen: true);
        foreach (var name in new[] { "[Content_Types].xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/sharedStrings.xml" })
        {
            using var left = new StreamReader(syncArchive.GetEntry(name)!.Open());
            using var right = new StreamReader(asyncArchive.GetEntry(name)!.Open());
            Assert.Equal(left.ReadToEnd(), await right.ReadToEndAsync(TestContext.Current.CancellationToken));
        }
        using var reader = new ExcelReader(sync, leaveOpen: true);
        Assert.Equal(new object?[] { "First", "Second", "Last" }, reader.ReadSheetAsArray(hasHeader: false).First());
    }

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

/// <summary>同序与默认序列混合，忽略列不应进入任一格式。</summary>
public sealed class ColumnOrderModel
{
    /// <summary>显式同序的第一列按声明顺序保留。</summary>
    [ExcelColumn(Order = 1)]
    public string First { get; set; } = "same";
    /// <summary>显式同序的第二列不得被不稳定排序交换。</summary>
    [ExcelColumn(Order = 1)]
    public string Second { get; set; } = "same";
    /// <summary>缺省顺序置于显式顺序之后。</summary>
    public string Last { get; set; } = "same";
    /// <summary>忽略列不参与共享字符串计数。</summary>
    [ExcelColumn(Ignore = true)]
    public string Hidden { get; set; } = "hidden";
}
