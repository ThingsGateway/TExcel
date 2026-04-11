using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Columns;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Diagnosers;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Running;
using MiniExcelLibs;

namespace TUtility.Excel.Benchmark;

public class Program
{
    public static void Main(string[] args)
    {
        var config = ManualConfig.Create(DefaultConfig.Instance)
            .AddJob(Job.ShortRun)
            .AddDiagnoser(MemoryDiagnoser.Default)
            .AddColumn(StatisticColumn.Mean)
            .AddColumn(StatisticColumn.StdDev)
            .AddColumn(StatisticColumn.Min)
            .AddColumn(StatisticColumn.Max);

        BenchmarkRunner.Run<ExcelBenchmark>(config, args);
    }
}

[MemoryDiagnoser]
[SimpleJob(warmupCount: 3, iterationCount: 10)]
public class ExcelBenchmark
{
    private string _tempDir = null!;
    private List<TestModel> _smallData = null!;
    private List<TestModel> _mediumData = null!;
    private List<TestModel> _largeData = null!;
    private List<Dictionary<string, object?>> _dictData = null!;
    private string _tutilitySmallFile = null!;
    private string _miniExcelSmallFile = null!;
    private string _tutilityMediumFile = null!;
    private string _miniExcelMediumFile = null!;
    private string _tutilityLargeFile = null!;
    private string _miniExcelLargeFile = null!;

    [GlobalSetup]
    public void GlobalSetup()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "ExcelBenchmark_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_tempDir);

        _smallData = GenerateData(100);
        _mediumData = GenerateData(10_000);
        _largeData = GenerateData(100_000);
        _dictData = _mediumData.Select(x => new Dictionary<string, object?>
        {
            ["Id"] = x.Id,
            ["Name"] = x.Name,
            ["Age"] = x.Age,
            ["Score"] = x.Score,
            ["CreatedAt"] = x.CreatedAt,
            ["IsActive"] = x.IsActive
        }).ToList();

        _tutilitySmallFile = Path.Combine(_tempDir, "tutility_small.xlsx");
        _miniExcelSmallFile = Path.Combine(_tempDir, "miniexcel_small.xlsx");
        _tutilityMediumFile = Path.Combine(_tempDir, "tutility_medium.xlsx");
        _miniExcelMediumFile = Path.Combine(_tempDir, "miniexcel_medium.xlsx");
        _tutilityLargeFile = Path.Combine(_tempDir, "tutility_large.xlsx");
        _miniExcelLargeFile = Path.Combine(_tempDir, "miniexcel_large.xlsx");

        Excel.SaveAs(_tutilitySmallFile, _smallData);
        MiniExcel.SaveAs(_miniExcelSmallFile, _smallData, overwriteFile: true);
        Excel.SaveAs(_tutilityMediumFile, _mediumData);
        MiniExcel.SaveAs(_miniExcelMediumFile, _mediumData, overwriteFile: true);
        Excel.SaveAs(_tutilityLargeFile, _largeData);
        MiniExcel.SaveAs(_miniExcelLargeFile, _largeData, overwriteFile: true);
    }

    [GlobalCleanup]
    public void GlobalCleanup()
    {
        try
        {
            if (Directory.Exists(_tempDir))
                Directory.Delete(_tempDir, true);
        }
        catch
        {
        }
    }

    private static List<TestModel> GenerateData(int count)
    {
        var random = new Random(42);
        var data = new List<TestModel>(count);
        for (var i = 0; i < count; i++)
        {
            data.Add(new TestModel
            {
                Id = i + 1,
                Name = $"User_{i}_{random.Next(1000, 9999)}",
                Age = random.Next(18, 80),
                Score = random.NextDouble() * 100,
                CreatedAt = DateTime.UtcNow.AddDays(-random.Next(0, 365)),
                IsActive = random.Next(0, 2) == 1
            });
        }
        return data;
    }

    #region Write Benchmarks

    [Benchmark(Description = "TUtility.Excel - Write 100 rows")]
    public void TUtility_Write_Small()
    {
        var file = Path.Combine(_tempDir, "tutility_write_small.xlsx");
        Excel.SaveAs(file, _smallData);
    }

    [Benchmark(Description = "MiniExcel - Write 100 rows")]
    public void MiniExcel_Write_Small()
    {
        var file = Path.Combine(_tempDir, "miniexcel_write_small.xlsx");
        MiniExcel.SaveAs(file, _smallData, overwriteFile: true);
    }

    [Benchmark(Description = "TUtility.Excel - Write 10,000 rows")]
    public void TUtility_Write_Medium()
    {
        var file = Path.Combine(_tempDir, "tutility_write_medium.xlsx");
        Excel.SaveAs(file, _mediumData);
    }

    [Benchmark(Description = "MiniExcel - Write 10,000 rows")]
    public void MiniExcel_Write_Medium()
    {
        var file = Path.Combine(_tempDir, "miniexcel_write_medium.xlsx");
        MiniExcel.SaveAs(file, _mediumData, overwriteFile: true);
    }

    [Benchmark(Description = "TUtility.Excel - Write 100,000 rows")]
    public void TUtility_Write_Large()
    {
        var file = Path.Combine(_tempDir, "tutility_write_large.xlsx");
        Excel.SaveAs(file, _largeData);
    }

    [Benchmark(Description = "MiniExcel - Write 100,000 rows")]
    public void MiniExcel_Write_Large()
    {
        var file = Path.Combine(_tempDir, "miniexcel_write_large.xlsx");
        MiniExcel.SaveAs(file, _largeData, overwriteFile: true);
    }

    #endregion

    #region Read Benchmarks

    [Benchmark(Description = "TUtility.Excel - Read 100 rows")]
    public List<TestModel> TUtility_Read_Small()
    {
        return Excel.Query<TestModel>(_tutilitySmallFile).ToList();
    }

    [Benchmark(Description = "MiniExcel - Read 100 rows")]
    public List<TestModel> MiniExcel_Read_Small()
    {
        using var stream = File.OpenRead(_miniExcelSmallFile);
        return stream.Query<TestModel>().ToList();
    }

    [Benchmark(Description = "TUtility.Excel - Read 10,000 rows")]
    public List<TestModel> TUtility_Read_Medium()
    {
        return Excel.Query<TestModel>(_tutilityMediumFile).ToList();
    }

    [Benchmark(Description = "MiniExcel - Read 10,000 rows")]
    public List<TestModel> MiniExcel_Read_Medium()
    {
        using var stream = File.OpenRead(_miniExcelMediumFile);
        return stream.Query<TestModel>().ToList();
    }

    [Benchmark(Description = "TUtility.Excel - Read 100,000 rows")]
    public List<TestModel> TUtility_Read_Large()
    {
        return Excel.Query<TestModel>(_tutilityLargeFile).ToList();
    }

    [Benchmark(Description = "MiniExcel - Read 100,000 rows")]
    public List<TestModel> MiniExcel_Read_Large()
    {
        using var stream = File.OpenRead(_miniExcelLargeFile);
        return stream.Query<TestModel>().ToList();
    }

    #endregion

    #region Dictionary Read Benchmarks

    [Benchmark(Description = "TUtility.Excel - Read as Dictionary 10,000 rows")]
    public List<IDictionary<string, object?>> TUtility_Read_Dictionary()
    {
        return Excel.QueryAsDictionary(_tutilityMediumFile).ToList();
    }

    [Benchmark(Description = "MiniExcel - Read as Dictionary 10,000 rows")]
    public List<dynamic> MiniExcel_Read_Dictionary()
    {
        using var stream = File.OpenRead(_miniExcelMediumFile);
        return stream.Query(useHeaderRow: true).ToList();
    }

    #endregion

    #region Dictionary Write Benchmarks

    [Benchmark(Description = "TUtility.Excel - Write Dictionary 10,000 rows")]
    public void TUtility_Write_Dictionary()
    {
        var file = Path.Combine(_tempDir, "tutility_write_dict.xlsx");
        Excel.SaveAs(file, _dictData);
    }

    [Benchmark(Description = "MiniExcel - Write Dictionary 10,000 rows")]
    public void MiniExcel_Write_Dictionary()
    {
        var file = Path.Combine(_tempDir, "miniexcel_write_dict.xlsx");
        MiniExcel.SaveAs(file, _dictData, overwriteFile: true);
    }

    #endregion

    #region Streaming Read Benchmarks

    [Benchmark(Description = "TUtility.Excel - Streaming Read 100,000 rows (count only)")]
    public int TUtility_Read_Streaming()
    {
        var count = 0;
        foreach (var _ in Excel.Query<TestModel>(_tutilityLargeFile))
        {
            count++;
        }
        return count;
    }

    [Benchmark(Description = "MiniExcel - Streaming Read 100,000 rows (count only)")]
    public int MiniExcel_Read_Streaming()
    {
        var count = 0;
        using var stream = File.OpenRead(_miniExcelLargeFile);
        foreach (var _ in stream.Query<TestModel>())
        {
            count++;
        }
        return count;
    }

    #endregion
}

public class TestModel
{
    public int Id { get; set; }
    public string Name { get; set; } = string.Empty;
    public int Age { get; set; }
    public double Score { get; set; }
    public DateTime CreatedAt { get; set; }
    public bool IsActive { get; set; }
}
