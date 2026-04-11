//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TUtility.Excel;

/// <summary>
/// Excel 列特性，用于自定义列名和顺序
/// </summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field, AllowMultiple = false, Inherited = true)]
public sealed class ExcelColumnAttribute : Attribute
{
    /// <summary>
    /// 初始化 <see cref="ExcelColumnAttribute"/> 类的新实例
    /// </summary>
    public ExcelColumnAttribute()
    {
    }

    /// <summary>
    /// 使用指定的列名初始化 <see cref="ExcelColumnAttribute"/> 类的新实例
    /// </summary>
    /// <param name="name">列名</param>
    public ExcelColumnAttribute(string name)
    {
        Name = name;
    }

    /// <summary>
    /// 使用指定的列名和顺序初始化 <see cref="ExcelColumnAttribute"/> 类的新实例
    /// </summary>
    /// <param name="name">列名</param>
    /// <param name="order">列顺序（从0开始）</param>
    public ExcelColumnAttribute(string name, int order)
    {
        Name = name;
        Order = order;
    }

    /// <summary>
    /// 获取或设置列名。如果为 null，则使用属性名称
    /// </summary>
    public string? Name { get; set; }

    /// <summary>
    /// 获取或设置列顺序。值为 -1 表示未设置，按属性声明顺序排列；否则按指定顺序排列（从0开始）
    /// </summary>
    public int Order { get; set; } = -1;

    /// <summary>
    /// 获取或设置是否忽略此列。默认为 false
    /// </summary>
    public bool Ignore { get; set; }

    /// <summary>
    /// 获取或设置列格式。例如日期格式 "yyyy-MM-dd"
    /// </summary>
    public string? Format { get; set; }
}
