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
/// Excel 写入器接口，提供流式写入 Excel 文件的功能
/// </summary>
public interface IExcelWriter : IDisposable, IAsyncDisposable
{
    /// <summary>
    /// 时区偏移量，用于将 DateTime 字段转换为指定时区的时间。
    /// 设置后，UTC 和 Unspecified 类型的 DateTime 将按此偏移量转换；Local 类型会先转为 UTC 再应用偏移量。
    /// 未设置时保持原有行为（UTC 自动转为服务器本地时间）。
    /// </summary>
    TimeSpan? TimeZone { get; set; }

    /// <summary>
    /// 写入实体列表到指定的 Sheet
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="data">实体数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    void WriteSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class;

    /// <summary>
    /// 异步写入实体列表到指定的 Sheet
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="data">实体数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask WriteSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class;

    /// <summary>
    /// 异步写入异步枚举实体数据到指定的 Sheet
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="data">异步枚举实体数据</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask WriteSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IAsyncEnumerable<T> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default) where T : class;

    /// <summary>
    /// 追加实体数据到最近写入的 Sheet（不写入列头）
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="data">实体数据列表</param>
    /// <param name="cancellationToken">取消令牌</param>
    void AppendSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, CancellationToken cancellationToken = default) where T : class;

    /// <summary>
    /// 异步追加实体数据到最近写入的 Sheet（不写入列头）
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="data">实体数据列表</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask AppendSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IEnumerable<T> data, CancellationToken cancellationToken = default) where T : class;

    /// <summary>
    /// 异步追加异步枚举实体数据到最近写入的 Sheet（不写入列头）
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="data">异步枚举实体数据</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask AppendSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(IAsyncEnumerable<T> data, CancellationToken cancellationToken = default) where T : class;

    /// <summary>
    /// 写入字典列表到指定的 Sheet
    /// </summary>
    /// <param name="data">字典数据列表，键为列名，值为单元格值</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    void WriteSheet(IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 异步写入字典列表到指定的 Sheet
    /// </summary>
    /// <param name="data">字典数据列表，键为列名，值为单元格值</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask WriteSheetAsync(IEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 异步写入异步枚举字典数据到指定的 Sheet
    /// </summary>
    /// <param name="data">异步枚举字典数据，键为列名，值为单元格值</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask WriteSheetAsync(IAsyncEnumerable<IDictionary<string, object?>> data, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 写入多列数据到指定的 Sheet（无实体场景）
    /// </summary>
    /// <param name="columns">列定义，键为列名，值为数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    void WriteSheet(IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 异步写入多列数据到指定的 Sheet（无实体场景）
    /// </summary>
    /// <param name="columns">列定义，键为列名，值为数据列表</param>
    /// <param name="sheetName">Sheet 名称，默认为 "Sheet1"</param>
    /// <param name="printHeader">是否写入列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>表示异步操作的任务</returns>
    ValueTask WriteSheetAsync(IDictionary<string, IEnumerable<object?>> columns, string sheetName = "Sheet1", bool printHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 完成写入并关闭文件
    /// </summary>
    void Complete();

    /// <summary>
    /// 异步完成写入并关闭文件
    /// </summary>
    /// <returns>表示异步操作的任务</returns>
    ValueTask CompleteAsync();
}
