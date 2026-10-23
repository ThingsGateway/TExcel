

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

    /// <summary>标识隐藏或深度隐藏的辅助工作表，业务导入可据此排除选项数据。</summary>
    public bool IsHidden { get; internal set; }

    /// <summary>
    /// 获取或设置 Sheet 的关系ID
    /// </summary>
    internal string? RelationshipId { get; set; }

    /// <inheritdoc/>
    public override string ToString() => $"Sheet[{Index}]: {Name}";
}
