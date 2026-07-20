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
/// 表示 Excel 文件中的 Sheet 信息
/// </summary>
public sealed class SheetInfo
{
    /// <summary>
    /// 初始化 <see cref="SheetInfo"/> 类的新实例
    /// </summary>
    public SheetInfo()
    {
    }

    /// <summary>
    /// 使用指定的名称和索引初始化 <see cref="SheetInfo"/> 类的新实例
    /// </summary>
    /// <param name="name">Sheet 名称</param>
    /// <param name="index">Sheet 索引（从0开始）</param>
    public SheetInfo(string name, int index)
    {
        Name = name;
        Index = index;
    }

    /// <summary>
    /// 获取或设置 Sheet 名称
    /// </summary>
    public string Name { get; init; } = string.Empty;

    /// <summary>
    /// 获取或设置 Sheet 索引（从0开始）
    /// </summary>
    public int Index { get; set; }

    /// <summary>
    /// 获取或设置 Sheet 的关系ID
    /// </summary>
    internal string? RelationshipId { get; set; }

    /// <inheritdoc/>
    public override string ToString() => $"Sheet[{Index}]: {Name}";
}
