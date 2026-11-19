using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace TExcel.Test;

/// <summary>
/// 核对两种正式文件输出的历史时区规则和输入只读边界。
/// </summary>
public sealed class NamedTimeZoneWriterTests
{
    /// <summary>
    /// 冬夏及回拨边界必须逐值转换，且实体来源的字典时间不被改写。
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WritesHistoricalOffsetsWithoutMutatingRows(bool xlsx)
    {
        var times = new[]
        {
            new DateTime(2026, 1, 15, 12, 0, 0, DateTimeKind.Utc),
            new DateTime(2026, 7, 15, 12, 0, 0, DateTimeKind.Unspecified),
            new DateTime(2026, 11, 1, 5, 30, 0, DateTimeKind.Utc),
            new DateTime(2026, 11, 1, 6, 30, 0, DateTimeKind.Utc)
        };
        var expected = new[] { "2026-01-15 07:00", "2026-07-15 08:00", "2026-11-01 01:30", "2026-11-01 01:30" };
        var rows = times.Select(time => new Dictionary<string, object?>
        {
            ["Time"] = time,
            ["OffsetTime"] = new DateTimeOffset(DateTime.SpecifyKind(time, DateTimeKind.Utc)).ToOffset(TimeSpan.FromHours(9))
        }).ToArray();
        using var stream = new MemoryStream();
        using (IExcelWriter writer = xlsx ? new ExcelWriter(stream, leaveOpen: true) : new CsvWriter(stream, leaveOpen: true))
        {
            writer.TimeZone = TimeSpan.FromHours(8);
            writer.NamedTimeZone = TimeZoneInfo.FindSystemTimeZoneById("America/New_York");
            writer.WriteSheet(rows);
            writer.Complete();
        }
        string content;
        if (xlsx)
        {
            stream.Position = 0;
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            using var strings = archive.GetEntry("xl/sharedStrings.xml")!.Open();
            content = XDocument.Load(strings).ToString();
            using var sheet = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            var document = XDocument.Load(sheet);
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var values = document.Descendants(ns + "c").Where(cell => (string?)cell.Attribute("s") != null)
                .Select(cell => double.Parse(cell.Element(ns + "v")!.Value, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
            Assert.Equal(expected, values.Select(value => DateTime.FromOADate(value).ToString("yyyy-MM-dd HH:mm")));
        }
        else content = Encoding.UTF8.GetString(stream.ToArray());
        if (!xlsx) foreach (var value in expected) Assert.Contains(value, content);
        Assert.Contains("2026-01-15", content);
        Assert.Contains(xlsx ? "07:00:00.0000000-05:00" : "07:00:00.000 -05:00", content);
        Assert.Contains(xlsx ? "08:00:00.0000000-04:00" : "08:00:00.000 -04:00", content);
        for (var index = 0; index < times.Length; index++) Assert.Equal(times[index], rows[index]["Time"]);
    }
}
