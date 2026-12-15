<p align="center">
  <img src="logo.svg" width="112" height="112" alt="TExcel" />
</p>

<h1 align="center">TExcel - 高性能 .NET Excel 读写库</h1>

<div align="center">

[![License](https://img.shields.io/badge/license-Apache%202-4EB1BA.svg)](https://www.apache.org/licenses/LICENSE-2.0.html)
[![NuGet](https://img.shields.io/nuget/v/TExcel.svg)](https://www.nuget.org/packages/TExcel)
[![.NET](https://img.shields.io/badge/.NET-10.0%20%7C%2011.0-blue.svg)](https://dotnet.microsoft.com/)

**轻量级、高性能、低内存占用的 Excel 读写库，支持 AOT 编译**

**TGateway** 生态系统中的 **Excel** 组件

[中文手册](https://common.thingsgateway.cn/docs/excel/) · [English](https://common.thingsgateway.cn/en/docs/excel/) · [快速开始](https://common.thingsgateway.cn/docs/excel/quickstart/) · [性能与大文件](https://common.thingsgateway.cn/docs/excel/performance/) · [API 参考](https://common.thingsgateway.cn/docs/excel/reference/) · [更新日志](https://common.thingsgateway.cn/docs/excel/changelog/) · [Changelog](https://common.thingsgateway.cn/en/docs/excel/changelog/)

</div>

## 项目简介

TExcel 支持 XLSX 读写和 CSV 导出，可在没有 Microsoft Office 的服务器上运行。逐行解析工作表、复用列绑定、分批生成 XML，减少处理大文件时需要保留的中间对象。它支持 .NET 10 / 11 和 Native AOT，依赖 `TUtility.Core`，无需其他 Excel 引擎。

| 任务 | 使用方式 |
| --- | --- |
| 上传固定格式的模板 | 用 [ExcelColumn](https://common.thingsgateway.cn/docs/excel/mapping/) 映射表头，再用 `Excel.Query<T>` 逐行读取 |
| 读取列名不固定的工作簿 | 用 [QueryAsDictionary](https://common.thingsgateway.cn/docs/excel/reading/) 按表头取值 |
| 导出大批数据 | 用 [CreateWriter](https://common.thingsgateway.cn/docs/excel/writing/) 分批写入，或直接[导出数据库查询结果](https://common.thingsgateway.cn/docs/excel/database-export/) |
| 制作可打印的报表 | [设置列宽、冻结窗格、筛选和打印布局](https://common.thingsgateway.cn/docs/excel/design/) |
| 只需要纯文本表格 | 使用 [SaveAsCsv](https://common.thingsgateway.cn/docs/excel/csv/) 导出 CSV |

## 快速开始

在控制台项目中安装 `TExcel`。已有项目可直接执行最后一条命令。

```sh
dotnet new console -n ExcelDemo -f net10.0
cd ExcelDemo
dotnet add package TExcel
```

将以下代码保存为 `Program.cs`。示例把两条记录写入 `Users` 工作表，再按表名读取。

```csharp
using TExcel;

var users = new[]
{
    new User { Id = 1, Name = "张三", Age = 25 },
    new User { Id = 2, Name = "李四", Age = 30 }
};

Excel.SaveAs("users.xlsx", users, sheetName: "Users");
foreach (var user in Excel.Query<User>("users.xlsx", sheetName: "Users"))
{
    Console.WriteLine($"{user.Id} {user.Name} {user.Age}");
}

/// <summary>按中文表头读写用户信息。</summary>
public sealed class User
{
    /// <summary>唯一标识用户的编号。</summary>
    [ExcelColumn("用户编号", Order = 0)]
    public int Id { get; set; }

    /// <summary>表格中显示的姓名。</summary>
    [ExcelColumn("姓名", Order = 1)]
    public string Name { get; set; } = string.Empty;

    /// <summary>以周岁记录的年龄。</summary>
    [ExcelColumn("年龄", Order = 2)]
    public int Age { get; set; }
}
```

执行 `dotnet run`，当前目录会生成 `users.xlsx`。再次运行会覆盖同名文件。控制台应依次输出两行。

```text
1 张三 25
2 李四 30
```

## 常用读写方式

下面的片段沿用上例的 `users` 和 `User`，放在 `User` 类型声明之前。列映射还支持 `Format` 指定日期等值的格式，以及 `Ignore = true` 排除属性。

### 按工作表和表头读取

```csharp
foreach (var sheet in Excel.GetSheets("users.xlsx"))
{
    Console.WriteLine($"{sheet.Index} {sheet.Name}");
}

foreach (var row in Excel.QueryAsDictionary("users.xlsx", sheetName: "Users"))
{
    Console.WriteLine(row["姓名"]);
}
```

导入大文件时可直接遍历 `Query<T>` 或 `QueryAsync<T>`。只有确实要同时保留所有行时才调用 `ToList()`。接收外部文件前，建议设置[文件读取限制](https://common.thingsgateway.cn/docs/excel/safety/)并处理[列转换错误](https://common.thingsgateway.cn/docs/excel/import-validation/)。

```csharp
await foreach (var user in Excel.QueryAsync<User>("users.xlsx"))
{
    Console.WriteLine(user.Name);
}
```

### 写入多个工作表并导出 CSV

```csharp
using (var writer = Excel.CreateWriter("report.xlsx"))
{
    writer.WriteSheet(users, "全部用户");
    writer.WriteSheet(users.Where(user => user.Age >= 30), "30 岁及以上");
    writer.Complete();
}

Excel.SaveAsCsv("users.csv", users);
```

### 按字典写入动态列

```csharp
IEnumerable<IDictionary<string, object?>> rows =
[
    new Dictionary<string, object?> { ["编号"] = 1, ["姓名"] = "张三" },
    new Dictionary<string, object?> { ["编号"] = 2, ["姓名"] = "李四" }
];
Excel.SaveAs("dynamic.xlsx", rows);
```

### 调整列宽、冻结首列并标记单元格

先完成写入并关闭写入器，再修改工作表。这里为 `users.xlsx` 第二行的第一个单元格填色。

```csharp
Excel.ApplyWorksheetDesign("users.xlsx", new ExcelWorksheetDesign
{
    Columns = [new() { WidthPixels = 120 }, new() { WidthPixels = 180 }],
    FrozenColumnCount = 1,
    CellFills = [new() { RowNumber = 2, ColumnNumber = 1, Color = "#F56C6C" }]
});
```

## 性能测试

以下数据来自 .NET 8.0.25 历史报告。对照组与 TExcel 都预热 3 次、测量 10 次。`ShortRun` 使用另一组参数，结果单独列出。

| 十万行实体 | TExcel 平均耗时 | MiniExcel 平均耗时 | TExcel 累计托管分配 | MiniExcel 累计托管分配 |
| --- | ---: | ---: | ---: | ---: |
| 写入 | 182.87 ms | 237.30 ms | 41,032 KB | 232,294 KB |
| 读取 | 238.77 ms | 503.11 ms | 87,859 KB | 558,097 KB |

该环境中，读取耗时减少 52.5%，写入和读取的累计托管分配分别减少 82.3% 和 84.3%。`Allocated` 统计一次操作的累计托管分配，峰值内存还取决于共享字符串、结果保留和输出缓冲。报告没有记录精确的库版本，评估当前版本请在目标环境重新测量。详见[性能与大文件处理](https://common.thingsgateway.cn/docs/excel/performance/)。

<details>
<summary>展开完整 BenchmarkDotNet 报告与运行环境</summary>

```text
BenchmarkDotNet v0.15.8, Windows 11 (10.0.26200.8246/25H2/2025Update/HudsonValley2)
Intel Core Ultra 9 285H 2.90GHz, 1 CPU, 16 logical and 16 physical cores
.NET SDK 10.0.201
  [Host]     : .NET 8.0.25 (8.0.25, 8.0.2526.11203), X64 RyuJIT x86-64-v3
  Job-YFEFPZ : .NET 8.0.25 (8.0.25, 8.0.2526.11203), X64 RyuJIT x86-64-v3
  ShortRun   : .NET 8.0.25 (8.0.25, 8.0.2526.11203), X64 RyuJIT x86-64-v3

WarmupCount=3
```

| Method                                                 | Job        | IterationCount | LaunchCount | Mean         | Error         | StdDev       | Min          | Max          | Gen0       | Gen1      | Gen2     | Allocated    |
|------------------------------------------------------- |----------- |--------------- |------------ |-------------:|--------------:|-------------:|-------------:|-------------:|-----------:|----------:|---------:|-------------:|
| &#39;TExcel - Write 100 rows&#39;                              | Job-YFEFPZ | 10             | Default     |     971.2 μs |      30.72 μs |     20.32 μs |     945.8 μs |   1,000.9 μs |    91.7969 |   84.9609 |  81.0547 |   1794.87 KB |
| &#39;MiniExcel - Write 100 rows&#39;                           | Job-YFEFPZ | 10             | Default     |   3,801.9 μs |     108.07 μs |     71.48 μs |   3,679.4 μs |   3,889.1 μs |   488.2813 |  464.8438 | 460.9375 |  15687.84 KB |
| &#39;TExcel - Write 10,000 rows&#39;                           | Job-YFEFPZ | 10             | Default     |  20,090.7 μs |     252.06 μs |    166.72 μs |  19,844.6 μs |  20,320.1 μs |   500.0000 |  312.5000 | 218.7500 |   6946.49 KB |
| &#39;MiniExcel - Write 10,000 rows&#39;                        | Job-YFEFPZ | 10             | Default     |  33,360.0 μs |   2,214.50 μs |  1,464.76 μs |  31,381.8 μs |  35,491.9 μs |  2687.5000 | 1062.5000 | 968.7500 |  36439.35 KB |
| &#39;TExcel - Write 100,000 rows&#39;                          | Job-YFEFPZ | 10             | Default     | 182,865.7 μs |   6,622.49 μs |  3,463.69 μs | 179,116.0 μs | 189,278.1 μs |  3000.0000 | 1000.0000 | 750.0000 |  41031.66 KB |
| &#39;MiniExcel - Write 100,000 rows&#39;                       | Job-YFEFPZ | 10             | Default     | 237,299.2 μs |  14,094.96 μs |  9,322.95 μs | 216,521.8 μs | 244,466.2 μs | 18333.3333 |  666.6667 | 666.6667 | 232293.94 KB |
| &#39;TExcel - Read 100 rows&#39;                               | Job-YFEFPZ | 10             | Default     |     193.8 μs |       6.92 μs |      4.58 μs |     186.9 μs |     202.4 μs |    11.7188 |    0.9766 |        - |       151 KB |
| &#39;MiniExcel - Read 100 rows&#39;                            | Job-YFEFPZ | 10             | Default     |   1,894.0 μs |     550.76 μs |    364.29 μs |   1,600.1 μs |   2,621.3 μs |    58.5938 |   27.3438 |        - |    720.82 KB |
| &#39;TExcel - Read 10,000 rows&#39;                            | Job-YFEFPZ | 10             | Default     |  22,787.3 μs |   1,580.78 μs |  1,045.59 μs |  19,837.1 μs |  23,317.1 μs |   687.5000 |  281.2500 |  62.5000 |   8571.34 KB |
| &#39;MiniExcel - Read 10,000 rows&#39;                         | Job-YFEFPZ | 10             | Default     |  52,307.6 μs |   1,629.63 μs |  1,077.90 μs |  50,875.4 μs |  53,518.6 μs |  4400.0000 | 1200.0000 |        - |  55438.66 KB |
| &#39;TExcel - Read 100,000 rows&#39;                           | Job-YFEFPZ | 10             | Default     | 238,770.2 μs |  25,584.39 μs | 16,922.49 μs | 191,120.1 μs | 249,130.5 μs |  6000.0000 | 2000.0000 |        - |  87858.84 KB |
| &#39;MiniExcel - Read 100,000 rows&#39;                        | Job-YFEFPZ | 10             | Default     | 503,109.0 μs |   6,303.34 μs |  3,751.02 μs | 499,808.6 μs | 509,326.7 μs | 45000.0000 | 8000.0000 |        - | 558096.67 KB |
| &#39;TExcel - Read as Dictionary 10,000 rows&#39;              | Job-YFEFPZ | 10             | Default     |  26,208.3 μs |     705.36 μs |    419.75 μs |  25,558.4 μs |  26,742.0 μs |   968.7500 |  937.5000 | 218.7500 |  10054.47 KB |
| &#39;MiniExcel - Read as Dictionary 10,000 rows&#39;           | Job-YFEFPZ | 10             | Default     |  63,052.7 μs |   3,268.95 μs |  1,945.30 μs |  60,449.1 μs |  66,596.5 μs |  4500.0000 | 1250.0000 |        - |  56573.87 KB |
| &#39;TExcel - Write Dictionary 10,000 rows&#39;                | Job-YFEFPZ | 10             | Default     |  17,376.3 μs |   1,386.86 μs |    917.32 μs |  16,605.1 μs |  19,035.0 μs |   406.2500 |  312.5000 | 234.3750 |   5773.77 KB |
| &#39;MiniExcel - Write Dictionary 10,000 rows&#39;             | Job-YFEFPZ | 10             | Default     |  33,335.1 μs |   2,590.43 μs |  1,713.41 μs |  31,595.8 μs |  36,625.5 μs |  2538.4615 |  923.0769 | 923.0769 |  35241.51 KB |
| &#39;TExcel - Streaming Read 100,000 rows (count only)&#39;    | Job-YFEFPZ | 10             | Default     | 223,261.2 μs |  21,424.81 μs | 14,171.19 μs | 183,013.7 μs | 228,764.7 μs |  6000.0000 | 1000.0000 |        - |   85822.9 KB |
| &#39;MiniExcel - Streaming Read 100,000 rows (count only)&#39; | Job-YFEFPZ | 10             | Default     | 375,842.3 μs |  20,388.42 μs | 13,485.68 μs | 360,171.5 μs | 391,911.4 μs | 45000.0000 |         - |        - | 556055.82 KB |
| &#39;TExcel - Write 100 rows&#39;                              | ShortRun   | 3              | 1           |   1,014.1 μs |     883.78 μs |     48.44 μs |     981.8 μs |   1,069.8 μs |    87.8906 |   82.0313 |  78.1250 |   1794.88 KB |
| &#39;MiniExcel - Write 100 rows&#39;                           | ShortRun   | 3              | 1           |   4,467.9 μs |     327.49 μs |     17.95 μs |   4,447.5 μs |   4,481.4 μs |   507.8125 |  484.3750 | 484.3750 |  15705.71 KB |
| &#39;TExcel - Write 10,000 rows&#39;                           | ShortRun   | 3              | 1           |  19,259.6 μs |   2,610.56 μs |    143.09 μs |  19,160.2 μs |  19,423.6 μs |   500.0000 |  312.5000 | 218.7500 |   6946.56 KB |
| &#39;MiniExcel - Write 10,000 rows&#39;                        | ShortRun   | 3              | 1           |  31,256.7 μs |   1,170.84 μs |     64.18 μs |  31,184.2 μs |  31,306.3 μs |  2687.5000 | 1062.5000 | 968.7500 |  36509.27 KB |
| &#39;TExcel - Write 100,000 rows&#39;                          | ShortRun   | 3              | 1           | 187,436.4 μs |  20,152.59 μs |  1,104.63 μs | 186,161.0 μs | 188,083.3 μs |  3000.0000 | 1000.0000 | 750.0000 |  40994.56 KB |
| &#39;MiniExcel - Write 100,000 rows&#39;                       | ShortRun   | 3              | 1           | 241,877.4 μs |  35,593.83 μs |  1,951.02 μs | 239,882.3 μs | 243,781.2 μs | 18333.3333 |  666.6667 | 666.6667 | 232293.77 KB |
| &#39;TExcel - Read 100 rows&#39;                               | ShortRun   | 3              | 1           |     191.2 μs |     111.42 μs |      6.11 μs |     184.1 μs |     195.0 μs |    11.7188 |    0.9766 |        - |       151 KB |
| &#39;MiniExcel - Read 100 rows&#39;                            | ShortRun   | 3              | 1           |   2,551.3 μs |   8,995.01 μs |    493.05 μs |   2,019.0 μs |   2,992.4 μs |    58.5938 |   27.3438 |        - |    720.83 KB |
| &#39;TExcel - Read 10,000 rows&#39;                            | ShortRun   | 3              | 1           |  22,862.5 μs |     831.35 μs |     45.57 μs |  22,819.1 μs |  22,910.0 μs |   687.5000 |  281.2500 |  62.5000 |   8572.03 KB |
| &#39;MiniExcel - Read 10,000 rows&#39;                         | ShortRun   | 3              | 1           |  52,561.7 μs |  15,407.39 μs |    844.53 μs |  51,586.7 μs |  53,064.6 μs |  4400.0000 | 1200.0000 |        - |  55544.43 KB |
| &#39;TExcel - Read 100,000 rows&#39;                           | ShortRun   | 3              | 1           | 208,351.2 μs | 455,226.66 μs | 24,952.51 μs | 190,083.4 μs | 236,781.3 μs |  6000.0000 | 2000.0000 |        - |  87873.95 KB |
| &#39;MiniExcel - Read 100,000 rows&#39;                        | ShortRun   | 3              | 1           | 437,025.1 μs | 181,166.13 μs |  9,930.33 μs | 426,880.5 μs | 446,726.3 μs | 45000.0000 | 8000.0000 |        - | 558134.32 KB |
| &#39;TExcel - Read as Dictionary 10,000 rows&#39;              | ShortRun   | 3              | 1           |  26,069.1 μs |   9,933.84 μs |    544.51 μs |  25,626.1 μs |  26,677.0 μs |   968.7500 |  937.5000 | 218.7500 |  10056.21 KB |
| &#39;MiniExcel - Read as Dictionary 10,000 rows&#39;           | ShortRun   | 3              | 1           |  60,103.5 μs |  10,449.48 μs |    572.77 μs |  59,737.2 μs |  60,763.6 μs |  4500.0000 | 1250.0000 |        - |  56483.33 KB |
| &#39;TExcel - Write Dictionary 10,000 rows&#39;                | ShortRun   | 3              | 1           |  19,684.5 μs |  60,452.62 μs |  3,313.61 μs |  15,869.7 μs |  21,847.4 μs |   375.0000 |  281.2500 | 218.7500 |   5733.06 KB |
| &#39;MiniExcel - Write Dictionary 10,000 rows&#39;             | ShortRun   | 3              | 1           |  32,546.5 μs |  44,142.91 μs |  2,419.62 μs |  30,728.2 μs |  35,292.7 μs |  2500.0000 |  937.5000 | 937.5000 |  35241.41 KB |
| &#39;TExcel - Streaming Read 100,000 rows (count only)&#39;    | ShortRun   | 3              | 1           | 202,586.2 μs | 490,380.75 μs | 26,879.42 μs | 180,069.0 μs | 232,344.4 μs |  6000.0000 | 1000.0000 |        - |  85795.63 KB |
| &#39;MiniExcel - Streaming Read 100,000 rows (count only)&#39; | ShortRun   | 3              | 1           | 477,040.6 μs | 171,858.41 μs |  9,420.14 μs | 466,183.3 μs | 483,041.8 μs | 45000.0000 |         - |        - | 556047.02 KB |

</details>

## 源码与构建

[核心 API](src/TExcel/Core/Excel.cs) · [工作表设计](src/TExcel/Core/ExcelDesign.cs) · [流式示例](demo/StreamDemo) · [单元测试](test/TExcel.Test) · [基准项目](benchmark/TExcel.Benchmark)

完整多目标构建使用 .NET 11 SDK。在仓库根目录执行以下命令可将目标限定为 .NET 10，并运行当前基准。

```sh
dotnet build src/TExcel/TExcel.csproj -c Release -p:OtherTargetFrameworks=net10.0
dotnet run --project benchmark/TExcel.Benchmark/TExcel.Benchmark.csproj -c Release -f net10.0 -p:OtherTargetFrameworks=net10.0
```

## 相关资源

[Gitee 源码](https://gitee.com/diego2098/TExcel) · [TGateway](https://github.com/kimdiego2098/ThingsGateway) · QQ 群 605534569

## 许可证

TExcel 采用 [Apache License 2.0](LICENSE)。
