//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

using System.Text;

namespace TExcel.Test;

public sealed class CsvWriterTests : IDisposable
{
    private readonly string _testDirectory;

    public CsvWriterTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"CsvWriterTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    [Fact]
    public void WriteSheet_Dictionary_ShouldEscapeCsvFields()
    {
        var filePath = Path.Combine(_testDirectory, "dictionary.csv");
        var data = new List<Dictionary<string, object?>>
        {
            new()
            {
                ["Name"] = "alpha,beta",
                ["Message"] = "line1\nline2",
                ["Quote"] = "He said \"ok\""
            }
        };

        Excel.SaveAsCsv(filePath, data);

        var content = File.ReadAllText(filePath, Encoding.UTF8);
        Assert.Contains("Name,Message,Quote", content);
        Assert.Contains("\"alpha,beta\",\"line1\nline2\",\"He said \"\"ok\"\"\"", content);
    }

    [Fact]
    public void WriteSheet_Model_ShouldUseExcelColumnMetadata()
    {
        var filePath = Path.Combine(_testDirectory, "model.csv");
        var data = new List<CsvModel>
        {
            new()
            {
                Id = 1,
                Name = "demo",
                Hidden = "secret"
            }
        };

        using (var writer = new CsvWriter(filePath))
        {
            writer.WriteSheet(data);
            writer.Complete();
        }

        var content = File.ReadAllText(filePath, Encoding.UTF8);
        Assert.StartsWith("Identifier,DisplayName", content.TrimStart('\uFEFF'));
        Assert.DoesNotContain("Hidden", content);
        Assert.DoesNotContain("secret", content);
    }

    [Fact]
    public void WriteSheet_WithTimeZone_ShouldConvertUtcDateTime()
    {
        var filePath = Path.Combine(_testDirectory, "timezone.csv");
        var data = new List<CsvTimeModel>
        {
            new() { CreatedAt = new DateTime(2026, 7, 2, 0, 30, 0, DateTimeKind.Utc) }
        };

        using (var writer = new CsvWriter(filePath))
        {
            writer.TimeZone = TimeSpan.FromHours(8);
            writer.WriteSheet(data);
            writer.Complete();
        }

        var content = File.ReadAllText(filePath, Encoding.UTF8);
        Assert.Contains("2026-07-02 08:30:00.000", content);
    }

    /// <summary>
    /// CSV 字符串字段应中和公式前缀，同时保留合法的有符号数值文本。
    /// </summary>
    [Fact]
    public void WriteSheet_DangerousFormulaPrefixes_ShouldBeNeutralized()
    {
        var filePath = Path.Combine(_testDirectory, "formula.csv");
        var data = new List<Dictionary<string, object?>>
        {
            new()
            {
                ["Formula"] = "=SUM(A1:A2)",
                ["Command"] = "@cmd",
                ["SpacedFormula"] = "  =1+1",
                ["LineFeedFormula"] = "\n=1+1",
                ["Number"] = "-12.5"
            }
        };

        Excel.SaveAsCsv(filePath, data);

        var content = File.ReadAllText(filePath, Encoding.UTF8);
        Assert.Contains("'=SUM(A1:A2)", content);
        Assert.Contains("'@cmd", content);
        Assert.Contains("'  =1+1", content);
        Assert.Contains("'\n=1+1", content);
        Assert.Contains("-12.5", content);
    }

    private sealed class CsvModel
    {
        [ExcelColumn("Identifier", Order = 0)]
        public int Id { get; set; }

        [ExcelColumn("DisplayName", Order = 1)]
        public string Name { get; set; } = string.Empty;

        [ExcelColumn(Ignore = true)]
        public string Hidden { get; set; } = string.Empty;
    }

    private sealed class CsvTimeModel
    {
        public DateTime CreatedAt { get; set; }
    }
}
