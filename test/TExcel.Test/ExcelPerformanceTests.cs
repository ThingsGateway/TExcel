//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TExcel.Test;

public class ExcelPerformanceTests : IDisposable
{
    private readonly string _testDirectory;

    public ExcelPerformanceTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelPerfTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region 写入性能测试

    [Fact]
    public void WritePerformance_10000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "perf_10000.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        var sw = System.Diagnostics.Stopwatch.StartNew();
        Excel.SaveAs(filePath, data);
        sw.Stop();

        Assert.True(File.Exists(filePath));
        Assert.True(sw.ElapsedMilliseconds < 5000, $"写入10000行耗时 {sw.ElapsedMilliseconds}ms，应该小于5000ms");

        var fileInfo = new FileInfo(filePath);
        Assert.True(fileInfo.Length > 0);
    }

    [Fact]
    public void WritePerformance_100000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "perf_100000.xlsx");
        var data = Enumerable.Range(1, 100000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        var sw = System.Diagnostics.Stopwatch.StartNew();
        Excel.SaveAs(filePath, data);
        sw.Stop();

        Assert.True(File.Exists(filePath));
        Assert.True(sw.ElapsedMilliseconds < 30000, $"写入100000行耗时 {sw.ElapsedMilliseconds}ms，应该小于30000ms");

        var fileInfo = new FileInfo(filePath);
        Assert.True(fileInfo.Length > 0);
    }

    [Fact]
    public async Task WritePerformanceAsync_10000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "perf_async_10000.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        var sw = System.Diagnostics.Stopwatch.StartNew();
        await Excel.SaveAsAsync(filePath, data);
        sw.Stop();

        Assert.True(File.Exists(filePath));
        Assert.True(sw.ElapsedMilliseconds < 5000, $"异步写入10000行耗时 {sw.ElapsedMilliseconds}ms，应该小于5000ms");
    }

    [Fact]
    public void WritePerformance_MultipleSheets_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "perf_multi_sheet.xlsx");
        var data = Enumerable.Range(1, 5000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        }).ToList();

        var sw = System.Diagnostics.Stopwatch.StartNew();
        using (var writer = Excel.CreateWriter(filePath))
        {
            writer.WriteSheet(data, "Sheet1");
            writer.WriteSheet(data, "Sheet2");
            writer.WriteSheet(data, "Sheet3");
            writer.Complete();
        }
        sw.Stop();

        Assert.True(File.Exists(filePath));
        Assert.True(sw.ElapsedMilliseconds < 10000, $"写入3个Sheet各5000行耗时 {sw.ElapsedMilliseconds}ms，应该小于10000ms");
    }

    #endregion

    #region 读取性能测试

    [Fact]
    public void ReadPerformance_10000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "read_perf_10000.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        Excel.SaveAs(filePath, data);

        var sw = System.Diagnostics.Stopwatch.StartNew();
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        sw.Stop();

        Assert.Equal(10000, result.Count);
        Assert.True(sw.ElapsedMilliseconds < 5000, $"读取10000行耗时 {sw.ElapsedMilliseconds}ms，应该小于5000ms");
    }

    [Fact]
    public void ReadPerformance_100000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "read_perf_100000.xlsx");
        var data = Enumerable.Range(1, 100000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        Excel.SaveAs(filePath, data);

        var sw = System.Diagnostics.Stopwatch.StartNew();
        var result = Excel.Query<TestModels.SimpleModel>(filePath).ToList();
        sw.Stop();

        Assert.Equal(100000, result.Count);
        Assert.True(sw.ElapsedMilliseconds < 30000, $"读取100000行耗时 {sw.ElapsedMilliseconds}ms，应该小于30000ms");
    }

    [Fact]
    public async Task ReadPerformanceAsync_10000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "read_perf_async_10000.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        await Excel.SaveAsAsync(filePath, data);

        var sw = System.Diagnostics.Stopwatch.StartNew();
        var result = await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync();
        sw.Stop();

        Assert.Equal(10000, result.Count);
        Assert.True(sw.ElapsedMilliseconds < 5000, $"异步读取10000行耗时 {sw.ElapsedMilliseconds}ms，应该小于5000ms");
    }

    [Fact]
    public void ReadPerformance_Dictionary_10000Rows_ShouldBeFast()
    {
        var filePath = Path.Combine(_testDirectory, "read_dict_perf_10000.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        Excel.SaveAs(filePath, data);

        var sw = System.Diagnostics.Stopwatch.StartNew();
        var result = Excel.QueryAsDictionary(filePath).ToList();
        sw.Stop();

        Assert.Equal(10000, result.Count);
        Assert.True(sw.ElapsedMilliseconds < 5000, $"字典方式读取10000行耗时 {sw.ElapsedMilliseconds}ms，应该小于5000ms");
    }

    #endregion

    #region 内存使用测试

    [Fact]
    public void MemoryUsage_StreamingWrite_ShouldNotIncreaseMuch()
    {
        var filePath = Path.Combine(_testDirectory, "memory_streaming.xlsx");
        var initialMemory = GC.GetTotalMemory(true);

        var data = Enumerable.Range(1, 100000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        Excel.SaveAs(filePath, data);

        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();

        var finalMemory = GC.GetTotalMemory(true);
        var memoryIncrease = finalMemory - initialMemory;

        Assert.True(memoryIncrease < 100 * 1024 * 1024, $"内存增长 {memoryIncrease / 1024 / 1024}MB，应该小于100MB");
    }

    [Fact]
    public void MemoryUsage_StreamingRead_ShouldNotLoadAllIntoMemory()
    {
        var filePath = Path.Combine(_testDirectory, "memory_streaming_read.xlsx");
        var data = Enumerable.Range(1, 100000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        Excel.SaveAs(filePath, data);

        var initialMemory = GC.GetTotalMemory(true);
        var count = 0;

        foreach (var item in Excel.Query<TestModels.SimpleModel>(filePath))
        {
            count++;
            if (count == 1000)
            {
                var currentMemory = GC.GetTotalMemory(false);
                Assert.True(currentMemory - initialMemory < 50 * 1024 * 1024, "流式读取前1000行内存增长应该小于50MB");
            }
        }

        Assert.Equal(100000, count);
    }

    #endregion

    #region 文件大小测试

    [Fact]
    public void FileSize_10000Rows_ShouldBeReasonable()
    {
        var filePath = Path.Combine(_testDirectory, "size_10000.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        Excel.SaveAs(filePath, data);

        var fileInfo = new FileInfo(filePath);
        Assert.True(fileInfo.Length < 2 * 1024 * 1024, $"10000行文件大小 {fileInfo.Length / 1024}KB，应该小于2MB");
    }

    [Fact]
    public void FileSize_100000Rows_ShouldBeReasonable()
    {
        var filePath = Path.Combine(_testDirectory, "size_100000.xlsx");
        var data = Enumerable.Range(1, 100000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        Excel.SaveAs(filePath, data);

        var fileInfo = new FileInfo(filePath);
        Assert.True(fileInfo.Length < 15 * 1024 * 1024, $"100000行文件大小 {fileInfo.Length / 1024 / 1024}MB，应该小于15MB");
    }

    [Fact]
    public void FileSize_SharedStrings_ShouldDeduplicate()
    {
        var filePath = Path.Combine(_testDirectory, "shared_strings.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = "重复名称",
            Age = 20
        });

        Excel.SaveAs(filePath, data);

        var fileInfo = new FileInfo(filePath);
        Assert.True(fileInfo.Length < 500 * 1024, $"使用共享字符串的文件大小 {fileInfo.Length / 1024}KB，应该小于500KB");
    }

    #endregion

    #region 并发测试

    [Fact]
    public async Task ConcurrentWrites_ShouldBeThreadSafe()
    {
        var tasks = Enumerable.Range(0, 10).Select(async i =>
        {
            var filePath = Path.Combine(_testDirectory, $"concurrent_{i}.xlsx");
            var data = Enumerable.Range(1, 1000).Select(j => new TestModels.SimpleModel
            {
                Id = j,
                Name = $"用户{j}",
                Age = 20 + (j % 50)
            });

            await Excel.SaveAsAsync(filePath, data);

            var result = await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync();
            Assert.Equal(1000, result.Count);
        });

        await Task.WhenAll(tasks);
    }

    [Fact]
    public async Task ConcurrentReads_ShouldBeThreadSafe()
    {
        var filePath = Path.Combine(_testDirectory, "concurrent_read.xlsx");
        var data = Enumerable.Range(1, 10000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });
        await Excel.SaveAsAsync(filePath, data);

        var tasks = Enumerable.Range(0, 10).Select(async _ =>
        {
            var result = await Excel.QueryAsync<TestModels.SimpleModel>(filePath).ToListAsync();
            Assert.Equal(10000, result.Count);
        });

        await Task.WhenAll(tasks);
    }

    #endregion

    #region 压缩效率测试

    [Fact]
    public void Compression_Efficiency_ShouldBeGood()
    {
        var filePath = Path.Combine(_testDirectory, "compression.xlsx");
        var data = Enumerable.Range(1, 50000).Select(i => new TestModels.SimpleModel
        {
            Id = i,
            Name = $"用户{i}",
            Age = 20 + (i % 50)
        });

        Excel.SaveAs(filePath, data);

        var fileInfo = new FileInfo(filePath);
        var rawSize = 50000 * 50;
        var compressionRatio = (double)fileInfo.Length / rawSize;

        Assert.True(compressionRatio < 0.7, $"压缩比 {compressionRatio:P}，应该小于70%");
    }

    #endregion
}
