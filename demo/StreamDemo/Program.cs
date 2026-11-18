using System.Diagnostics;

using TExcel;

const int RowCount = 200_000;
var outputDir = Path.Combine(Path.GetTempPath(), "TExcelDemo");
Directory.CreateDirectory(outputDir);

Console.WriteLine("========================================");
Console.WriteLine($"  TExcel Stream Export/Import Demo - {RowCount:N0} rows");
Console.WriteLine("========================================\n");

var entityFile = Path.Combine(outputDir, "entities.xlsx");
var dictFile = Path.Combine(outputDir, "dictionaries.xlsx");

try
{
    Console.ReadLine();
    await DemoEntityExportImportAsync(entityFile).ConfigureAwait(false);
    Console.ReadLine();
    await DemoDictionaryExportImportAsync(dictFile).ConfigureAwait(false);
    Console.ReadLine();
    await DemoMultiSheetExportAsync(Path.Combine(outputDir, "multisheet.xlsx")).ConfigureAwait(false);
}
finally
{
    if (Directory.Exists(outputDir))
    {
        Directory.Delete(outputDir, true);
    }
}

Console.WriteLine("\n========================================");
Console.WriteLine("  Demo completed");
Console.WriteLine("========================================");

static async Task DemoEntityExportImportAsync(string filePath)
{
    Console.WriteLine("[Entity Export/Import Test]");
    Console.WriteLine("----------------------------------------");

    var sw = TUtility.ValueStopwatch.StartNew();
    var memBefore = GC.GetTotalMemory(true);

    Console.WriteLine($"Exporting... ({RowCount:N0} rows)");
    using (var fs = File.Create(filePath))
    {
        await Excel.SaveAsAsync(fs, GenerateEntities(), "数据", true).ConfigureAwait(false);
    }

    var memAfterExport = GC.GetTotalMemory(false);
    var swElapsed = sw.GetElapsedTime();
    var fileSize = new FileInfo(filePath).Length;
    Console.WriteLine($"Export completed: {(long)swElapsed.TotalMilliseconds}ms, file size: {fileSize / 1024.0 / 1024.0:F2}MB");
    Console.WriteLine($"Export memory delta: {(memAfterExport - memBefore) / 1024.0:F2}KB");

    sw = TUtility.ValueStopwatch.StartNew();
    var memBeforeImport = GC.GetTotalMemory(true);

    Console.WriteLine("Importing...");
    var count = 0;
    using (var fs = File.OpenRead(filePath))
    {
        await foreach (var entity in Excel.QueryAsync<TestEntity>(fs).ConfigureAwait(false))
        {
            count++;
            if (count <= 3)
            {
                Console.WriteLine($"  [{count}] Id={entity.Id}, Name={entity.Name}, Score={entity.Score:F2}");
            }
        }
    }

    var memAfterImport = GC.GetTotalMemory(false);
    swElapsed = sw.GetElapsedTime();
    Console.WriteLine($"Import completed: {(long)swElapsed.TotalMilliseconds}ms, {count:N0} rows total");
    Console.WriteLine($"Import memory delta: {(memAfterImport - memBeforeImport) / 1024.0:F2}KB");
}

static async Task DemoDictionaryExportImportAsync(string filePath)
{
    Console.WriteLine("[Dictionary Export/Import Test]");
    Console.WriteLine("----------------------------------------");

    var sw = TUtility.ValueStopwatch.StartNew();
    var memBefore = GC.GetTotalMemory(true);

    Console.WriteLine($"Exporting... ({RowCount:N0} rows)");
    using (var fs = File.Create(filePath))
    {
        await Excel.SaveAsAsync(fs, GenerateDictionaries(), "数据", true).ConfigureAwait(false);
    }

    var memAfterExport = GC.GetTotalMemory(false);
    var swElapsed = sw.GetElapsedTime();
    var fileSize = new FileInfo(filePath).Length;
    Console.WriteLine($"Export completed: {(long)swElapsed.TotalMilliseconds}ms, file size: {fileSize / 1024.0 / 1024.0:F2}MB");
    Console.WriteLine($"Export memory delta: {(memAfterExport - memBefore) / 1024.0:F2}KB");

    sw = TUtility.ValueStopwatch.StartNew();
    var memBeforeImport = GC.GetTotalMemory(true);

    Console.WriteLine("Importing...");
    var count = 0;
    using (var fs = File.OpenRead(filePath))
    {
        await foreach (var dict in Excel.QueryAsDictionaryAsync(fs).ConfigureAwait(false))
        {
            count++;
            if (count <= 3)
            {
                Console.WriteLine($"  [{count}] Id={dict["Id"]}, Name={dict["Name"]}, Price={dict["Price"]}");
            }
        }
    }

    var memAfterImport = GC.GetTotalMemory(false);
    swElapsed = sw.GetElapsedTime();
    Console.WriteLine($"Import completed: {(long)swElapsed.TotalMilliseconds}ms, {count:N0} rows total");
    Console.WriteLine($"Import memory delta: {(memAfterImport - memBeforeImport) / 1024.0:F2}KB");
}

static async Task DemoMultiSheetExportAsync(string filePath)
{
    Console.WriteLine("[Multi-Sheet Export Test]");
    Console.WriteLine("----------------------------------------");

    var sw = TUtility.ValueStopwatch.StartNew();
    var memBefore = GC.GetTotalMemory(true);

    Console.WriteLine($"Exporting... ({RowCount / 2:N0} rows per sheet)");

    using (var writer = new ExcelWriter(filePath))
    {
        await writer.WriteSheetAsync(GenerateEntities(RowCount / 2), "实体数据", true).ConfigureAwait(false);
        await writer.WriteSheetAsync(GenerateDictionaries(RowCount / 2), "字典数据", true).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    var memAfter = GC.GetTotalMemory(false);
    var swElapsed = sw.GetElapsedTime();
    var fileSize = new FileInfo(filePath).Length;
    Console.WriteLine($"Export completed: {(long)swElapsed.TotalMilliseconds}ms, file size: {fileSize / 1024.0 / 1024.0:F2}MB");
    Console.WriteLine($"Memory delta: {(memAfter - memBefore) / 1024.0:F2}KB");
}

static IEnumerable<TestEntity> GenerateEntities(int count = RowCount)
{
    var random = new Random(42);
    for (var i = 1; i <= count; i++)
    {
        yield return new TestEntity
        {
            Id = i,
            Name = $"用户_{i:D6}",
            Age = random.Next(18, 70),
            Score = random.NextDouble() * 100,
            CreatedAt = DateTime.Today.AddDays(-random.Next(0, 365)),
            IsActive = random.Next(2) == 0
        };
    }
}

static IEnumerable<Dictionary<string, object?>> GenerateDictionaries(int count = RowCount)
{
    var random = new Random(42);
    for (var i = 1; i <= count; i++)
    {
        yield return new Dictionary<string, object?>
        {
            ["Id"] = i,
            ["Name"] = $"商品_{i:D6}",
            ["Price"] = Math.Round(random.NextDouble() * 1000, 2),
            ["Category"] = $"分类_{random.Next(1, 10)}",
            ["Stock"] = random.Next(0, 10000),
            ["UpdatedAt"] = DateTime.Today.AddDays(-random.Next(0, 30))
        };
    }
}

public class TestEntity
{
    public int Id { get; set; }
    public string Name { get; set; } = string.Empty;
    public int Age { get; set; }
    public double Score { get; set; }
    public DateTime CreatedAt { get; set; }
    public bool IsActive { get; set; }
}
