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
/// Excel 读取器接口，提供流式读取 Excel 文件的功能
/// </summary>
public interface IExcelReader : IDisposable, IAsyncDisposable
{
    /// <summary>
    /// 获取 Excel 文件中的所有 Sheet 信息
    /// </summary>
    /// <returns>Sheet 信息列表</returns>
    IReadOnlyList<SheetInfo> GetSheets();

    /// <summary>
    /// 异步获取 Excel 文件中的所有 Sheet 信息
    /// </summary>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>Sheet 信息列表</returns>
    ValueTask<IReadOnlyList<SheetInfo>> GetSheetsAsync(CancellationToken cancellationToken = default);

    /// <summary>
    /// 读取指定 Sheet 的数据为实体列表
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>实体列表</returns>
    IEnumerable<T> ReadSheet<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default) where T : class, new();

    /// <summary>
    /// 异步读取指定 Sheet 的数据为实体列表
    /// </summary>
    /// <typeparam name="T">实体类型</typeparam>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>实体列表的异步枚举</returns>
    IAsyncEnumerable<T> ReadSheetAsync<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default) where T : class, new();

    /// <summary>
    /// 读取指定 Sheet 的数据为字典列表（每行一个字典）
    /// </summary>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>字典列表，键为列名（如果有列头）或列索引，值为单元格值</returns>
    IEnumerable<IDictionary<string, string?>> ReadSheetAsDictionary(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 异步读取指定 Sheet 的数据为字典列表（每行一个字典）
    /// </summary>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>字典列表的异步枚举，键为列名（如果有列头）或列索引，值为单元格值</returns>
    IAsyncEnumerable<IDictionary<string, string?>> ReadSheetAsDictionaryAsync(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 读取指定 Sheet 的数据为二维数组
    /// </summary>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>二维数组，第一维为行，第二维为列</returns>
    IEnumerable<object?[]> ReadSheetAsArray(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default);

    /// <summary>
    /// 异步读取指定 Sheet 的数据为二维数组
    /// </summary>
    /// <param name="sheetName">Sheet 名称，如果为 null 则读取第一个 Sheet</param>
    /// <param name="hasHeader">是否包含列头，默认为 true</param>
    /// <param name="cancellationToken">取消令牌</param>
    /// <returns>二维数组的异步枚举，第一维为行，第二维为列</returns>
    IAsyncEnumerable<object?[]> ReadSheetAsArrayAsync(string? sheetName = null, bool hasHeader = true, CancellationToken cancellationToken = default);
}
