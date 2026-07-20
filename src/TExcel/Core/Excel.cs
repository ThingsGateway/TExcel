//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://runtime.thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TExcel;

/// <summary>
/// 提供静态便捷方法用于 Excel 文件的读写操作
/// </summary>
public static partial class Excel
{
    #region SaveAsCsv

    /// <summary>
    /// 将实体列表保存到 CSV 文件
    /// </summary>
    public static void SaveAsCsv<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true) where T : class
    {
        using var writer = new CsvWriter(path);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 将实体列表保存到 CSV 流
    /// </summary>
    public static void SaveAsCsv<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true) where T : class
    {
        using var writer = new CsvWriter(stream, leaveOpen: true);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 异步将实体列表保存到 CSV 文件
    /// </summary>
    public static async ValueTask SaveAsCsvAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        using var writer = new CsvWriter(path);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将实体列表保存到 CSV 流
    /// </summary>
    public static async ValueTask SaveAsCsvAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        using var writer = new CsvWriter(stream, leaveOpen: true);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 将字典列表保存到 CSV 文件
    /// </summary>
    public static void SaveAsCsv(string path, IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true)
    {
        using var writer = new CsvWriter(path);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 异步将字典列表保存到 CSV 文件
    /// </summary>
    public static async ValueTask SaveAsCsvAsync(string path, IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new CsvWriter(path);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 将多列数据保存到 CSV 文件
    /// </summary>
    public static void SaveAsCsv(string path, IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true)
    {
        using var writer = new CsvWriter(path);
        writer.WriteSheet(columns, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 异步将多列数据保存到 CSV 文件
    /// </summary>
    public static async ValueTask SaveAsCsvAsync(string path, IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new CsvWriter(path);
        await writer.WriteSheetAsync(columns, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    #endregion

    #region SaveAs - 实体列表

    /// <summary>
    /// 将实体列表保存到 Excel 文件
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="path">文件路径</param>
    /// <param name="data">实体数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    public static void SaveAs<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true) where T : class
    {
        using var writer = new ExcelWriter(path);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 将实体列表保存到 Excel 文件
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="stream">输出流</param>
    /// <param name="data">实体数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    public static void SaveAs<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true) where T : class
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 异步将实体列表保存到 Excel 文件
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="path">文件路径</param>
    /// <param name="data">实体数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        using var writer = new ExcelWriter(path);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将实体列表保存到 Excel 文件
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="stream">输出流</param>
    /// <param name="data">实体数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将异步枚举实体数据保存到 Excel 文件
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="path">文件路径</param>
    /// <param name="data">异步枚举实体数据</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, IAsyncEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        using var writer = new ExcelWriter(path);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将异步枚举实体数据保存到 Excel 文件
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="stream">输出流</param>
    /// <param name="data">异步枚举实体数据</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, IAsyncEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    #endregion

    #region SaveAs - 字典列表

    /// <summary>
    /// 将字典列表保存到 Excel 文件
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="data">字典数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    public static void SaveAs(string path, IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true)
    {
        using var writer = new ExcelWriter(path);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 将字典列表保存到 Excel 文件
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="data">字典数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    public static void SaveAs(Stream stream, IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true)
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        writer.WriteSheet(data, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 异步将字典列表保存到 Excel 文件
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="data">字典数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync(string path, IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new ExcelWriter(path);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将字典列表保存到 Excel 文件
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="data">字典数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync(Stream stream, IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将异步枚举字典数据保存到 Excel 文件
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="data">异步枚举字典数据</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync(string path, IAsyncEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new ExcelWriter(path);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将异步枚举字典数据保存到 Excel 文件
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="data">异步枚举字典数据</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync(Stream stream, IAsyncEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        await writer.WriteSheetAsync(data, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    #endregion

    #region SaveAs - 多列数据

    /// <summary>
    /// 将多列数据保存到 Excel 文件
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="columns">列定义，键为列名，值为数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    public static void SaveAs(string path, IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true)
    {
        using var writer = new ExcelWriter(path);
        writer.WriteSheet(columns, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 将多列数据保存到 Excel 文件
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="columns">列定义，键为列名，值为数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    public static void SaveAs(Stream stream, IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true)
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        writer.WriteSheet(columns, sheetName, printHeader);
        writer.Complete();
    }

    /// <summary>
    /// 异步将多列数据保存到 Excel 文件
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="columns">列定义，键为列名，值为数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync(string path, IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new ExcelWriter(path);
        await writer.WriteSheetAsync(columns, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    /// <summary>
    /// 异步将多列数据保存到 Excel 文件
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="columns">列定义，键为列名，值为数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    public static async ValueTask SaveAsAsync(Stream stream, IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default)
    {
        using var writer = new ExcelWriter(stream, leaveOpen: true);
        await writer.WriteSheetAsync(columns, sheetName, printHeader, cancellationToken).ConfigureAwait(false);
        await writer.CompleteAsync().ConfigureAwait(false);
    }

    #endregion

    #region Query - 实体列表

    /// <summary>
    /// 从 Excel 文件读取实体列表
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="path">文件路径</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>实体列表</returns>
    public static IEnumerable<T> Query<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null) where T : class, new()
    {
        using var reader = new ExcelReader(path, onConvertError);
        foreach (var item in reader.ReadSheet<T>(sheetName, hasHeader))
            yield return item;
    }

    /// <summary>
    /// 从 Excel 文件读取实体列表
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="stream">输入流</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>实体列表</returns>
    public static IEnumerable<T> Query<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null) where T : class, new()
    {
        using var reader = new ExcelReader(stream, leaveOpen: true, onConvertError);
        foreach (var item in reader.ReadSheet<T>(sheetName, hasHeader))
            yield return item;
    }

    /// <summary>
    /// 异步从 Excel 文件读取实体列表
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="path">文件路径</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>实体列表的异步枚举</returns>
    public static async IAsyncEnumerable<T> QueryAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string path, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null, [EnumeratorCancellation] CancellationToken cancellationToken = default) where T : class, new()
    {
        using var reader = new ExcelReader(path, onConvertError);
        await foreach (var item in reader.ReadSheetAsync<T>(sheetName, hasHeader, cancellationToken).ConfigureAwait(false))
            yield return item;
    }

    /// <summary>
    /// 异步从 Excel 文件读取实体列表
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="stream">输入流</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>实体列表的异步枚举</returns>
    public static async IAsyncEnumerable<T> QueryAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(Stream stream, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null, [EnumeratorCancellation] CancellationToken cancellationToken = default) where T : class, new()
    {
        using var reader = new ExcelReader(stream, leaveOpen: true, onConvertError);
        await foreach (var item in reader.ReadSheetAsync<T>(sheetName, hasHeader, cancellationToken).ConfigureAwait(false))
            yield return item;
    }

    #endregion

    #region QueryAsDictionary - 字典列表

    /// <summary>
    /// 从 Excel 文件读取字典列表
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>字典列表</returns>
    public static IEnumerable<IDictionary<string, string?>> QueryAsDictionary(string path, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null)
    {
        using var reader = new ExcelReader(path, onConvertError);
        foreach (var item in reader.ReadSheetAsDictionary(sheetName, hasHeader))
            yield return item;
    }

    /// <summary>
    /// 从 Excel 文件读取字典列表
    /// </summary>
    /// <param name="stream">输入流</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>字典列表</returns>
    public static IEnumerable<IDictionary<string, string?>> QueryAsDictionary(Stream stream, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null)
    {
        using var reader = new ExcelReader(stream, leaveOpen: true, onConvertError);
        foreach (var item in reader.ReadSheetAsDictionary(sheetName, hasHeader))
            yield return item;
    }

    /// <summary>
    /// 异步从 Excel 文件读取字典列表
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>字典列表的异步枚举</returns>
    public static async IAsyncEnumerable<IDictionary<string, string?>> QueryAsDictionaryAsync(string path, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        using var reader = new ExcelReader(path, onConvertError);
        await foreach (var item in reader.ReadSheetAsDictionaryAsync(sheetName, hasHeader, cancellationToken).ConfigureAwait(false))
            yield return item;
    }

    /// <summary>
    /// 异步从 Excel 文件读取字典列表
    /// </summary>
    /// <param name="stream">输入流</param>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>字典列表的异步枚举</returns>
    public static async IAsyncEnumerable<IDictionary<string, string?>> QueryAsDictionaryAsync(Stream stream, string? sheetName = null, bool hasHeader = true, Action<string, Exception>? onConvertError = null, [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        using var reader = new ExcelReader(stream, leaveOpen: true, onConvertError);
        await foreach (var item in reader.ReadSheetAsDictionaryAsync(sheetName, hasHeader, cancellationToken).ConfigureAwait(false))
            yield return item;
    }

    #endregion

    #region GetSheets

    /// <summary>
    /// 获取 Excel 文件中的所有 Sheet 信息
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <returns>Sheet 信息列表</returns>
    public static IReadOnlyList<SheetInfo> GetSheets(string path)
    {
        using var reader = new ExcelReader(path);
        return reader.GetSheets();
    }

    /// <summary>
    /// 获取 Excel 文件中的所有 Sheet 信息
    /// </summary>
    /// <param name="stream">输入流</param>
    /// <returns>Sheet 信息列表</returns>
    public static IReadOnlyList<SheetInfo> GetSheets(Stream stream)
    {
        using var reader = new ExcelReader(stream, leaveOpen: true);
        return reader.GetSheets();
    }

    /// <summary>
    /// 异步获取 Excel 文件中的所有 Sheet 信息
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>Sheet 信息列表</returns>
    public static async ValueTask<IReadOnlyList<SheetInfo>> GetSheetsAsync(string path, CancellationToken cancellationToken = default)
    {
        using var reader = new ExcelReader(path);
        return await reader.GetSheetsAsync(cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// 异步获取 Excel 文件中的所有 Sheet 信息
    /// </summary>
    /// <param name="stream">输入流</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>Sheet 信息列表</returns>
    public static async ValueTask<IReadOnlyList<SheetInfo>> GetSheetsAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        using var reader = new ExcelReader(stream, leaveOpen: true);
        return await reader.GetSheetsAsync(cancellationToken).ConfigureAwait(false);
    }

    #endregion

    #region CreateWriter / CreateReader

    /// <summary>
    /// 创建 Excel 写入器
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <returns>Excel 写入器</returns>
    public static ExcelWriter CreateWriter(string path) => new(path);

    /// <summary>
    /// 创建 Excel 写入器
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="leaveOpen">是否保持流打开</param>
    /// <returns>Excel 写入器</returns>
    public static ExcelWriter CreateWriter(Stream stream, bool leaveOpen = false) => new(stream, leaveOpen);

    /// <summary>
    /// 创建 CSV 写入器
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <returns>CSV 写入器</returns>
    public static CsvWriter CreateCsvWriter(string path) => new(path);

    /// <summary>
    /// 创建 CSV 写入器
    /// </summary>
    /// <param name="stream">输出流</param>
    /// <param name="leaveOpen">是否保持流打开</param>
    /// <returns>CSV 写入器</returns>
    public static CsvWriter CreateCsvWriter(Stream stream, bool leaveOpen = false) => new(stream, leaveOpen);

    /// <summary>
    /// 创建 Excel 读取器
    /// </summary>
    /// <param name="path">文件路径</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>Excel 读取器</returns>
    public static ExcelReader CreateReader(string path, Action<string, Exception>? onConvertError = null) => new(path, onConvertError: onConvertError);

    /// <summary>
    /// 创建 Excel 读取器
    /// </summary>
    /// <param name="stream">输入流</param>
    /// <param name="leaveOpen">是否保持流打开</param>
    /// <param name="onConvertError">转换错误回调，接收原始值和异常</param>
    /// <returns>Excel 读取器</returns>
    public static ExcelReader CreateReader(Stream stream, bool leaveOpen = false, Action<string, Exception>? onConvertError = null) => new(stream, leaveOpen, onConvertError);

    #endregion

    /// <summary>
    /// 是否支持本项目的 Excel 读写功能，主要用于判断类型是否可以直接映射到 Excel 单元格，不支持的会调用ToString()方法转换为字符串写入 Excel 单元格
    /// </summary>
    /// <param name="type">要检查的类型</param>
    /// <returns>如果类型可以映射到 Excel 单元格，则返回 true；否则返回 false</returns>
    public static bool SupportExcel(Type type)
    {
        type = Nullable.GetUnderlyingType(type) ?? type;
        if (type.IsPrimitive || type.IsEnum || type == typeof(byte[]) || type == typeof(string) || type == typeof(DateTime) || type == typeof(DateTimeOffset) || type == typeof(TimeSpan) || type == typeof(Guid) || type == typeof(decimal))
            return true;

        return false;
    }
}
