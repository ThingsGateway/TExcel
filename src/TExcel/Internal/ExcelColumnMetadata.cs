using System.Reflection;

namespace TExcel.Internal;

/// <summary>CSV 和 XLSX 使用同一列名称、忽略、格式与同序排序规则。</summary>
internal static class ExcelColumnMetadata
{
    /// <summary>每次写入只解析一次属性元数据，逐行写入复用返回的列绑定。</summary>
    internal static List<(string Name, PropertyInfo Property, int Order, string? Format)> GetColumns<[DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties)] T>()
    {
        var properties = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance);
        var columns = new List<(string Name, PropertyInfo Property, int Order, string? Format)>(properties.Length);
        foreach (var property in properties)
        {
            if (property.GetIndexParameters().Length > 0) continue;
            var attribute = property.GetCustomAttribute<ExcelColumnAttribute>();
            if (attribute?.Ignore == true) continue;
            var order = attribute is not null && attribute.Order >= 0 ? attribute.Order : int.MaxValue;
            columns.Add((attribute?.Name ?? property.Name, property, order, attribute?.Format));
        }
        columns.Sort(static (left, right) =>
        {
            var order = left.Order.CompareTo(right.Order);
            return order != 0 ? order : left.Property.MetadataToken.CompareTo(right.Property.MetadataToken);
        });
        return columns;
    }
}
