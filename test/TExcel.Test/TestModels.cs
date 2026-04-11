//------------------------------------------------------------------------------
//  此代码版权声明为全文件覆盖，如有原作者特别声明，会在下方手动补充
//  此代码版权（除特别声明外的代码）归作者本人Diego所有
//  源代码使用协议遵循本仓库的开源协议及附加协议
//  Gitee源代码仓库：https://gitee.com/diego2098/ThingsGateway
//  Github源代码仓库：https://github.com/kimdiego2098/ThingsGateway
//  使用文档：https://thingsgateway.cn/
//  QQ群：605534569
//------------------------------------------------------------------------------

namespace TUtility.Excel.Test;

public class TestModels
{
    public class SimpleModel
    {
        public int Id { get; set; }
        public string Name { get; set; } = string.Empty;
        public int Age { get; set; }
    }

    public class AllTypesModel
    {
        public int IntValue { get; set; }
        public long LongValue { get; set; }
        public short ShortValue { get; set; }
        public byte ByteValue { get; set; }
        public double DoubleValue { get; set; }
        public float FloatValue { get; set; }
        public decimal DecimalValue { get; set; }
        public bool BoolValue { get; set; }
        public DateTime DateTimeValue { get; set; }
        public DateTimeOffset DateTimeOffsetValue { get; set; }
        public Guid GuidValue { get; set; }
        public string? StringValue { get; set; }
        public int? NullableInt { get; set; }
        public double? NullableDouble { get; set; }
    }

    public class ExtendedTypesModel
    {
        public uint UIntValue { get; set; }
        public ulong ULongValue { get; set; }
        public ushort UShortValue { get; set; }
        public sbyte SByteValue { get; set; }
        public char CharValue { get; set; }
        public TimeSpan TimeSpanValue { get; set; }
        public DateTime? NullableDateTime { get; set; }
        public bool? NullableBool { get; set; }
        public Guid? NullableGuid { get; set; }
        public DateTimeOffset? NullableDateTimeOffset { get; set; }
        public TimeSpan? NullableTimeSpan { get; set; }
    }

    public class BoundaryValuesModel
    {
        public int MaxInt { get; set; }
        public int MinInt { get; set; }
        public long MaxLong { get; set; }
        public long MinLong { get; set; }
        public double MaxDouble { get; set; }
        public double MinDouble { get; set; }
        public double Epsilon { get; set; }
        public decimal MaxDecimal { get; set; }
        public decimal MinDecimal { get; set; }
        public DateTime MaxDateTime { get; set; }
        public DateTime MinDateTime { get; set; }
        public string? EmptyString { get; set; }
        public string? LongString { get; set; }
    }

    public class SpecialCharactersModel
    {
        public int Id { get; set; }
        public string? XmlChars { get; set; }
        public string? UnicodeChars { get; set; }
        public string? EmojiChars { get; set; }
        public string? MultiLineText { get; set; }
        public string? TabAndSpaces { get; set; }
        public string? ChineseChars { get; set; }
        public string? JapaneseChars { get; set; }
        public string? KoreanChars { get; set; }
        public string? RussianChars { get; set; }
        public string? ArabicChars { get; set; }
    }

    public class ModelWithAttribute
    {
        [ExcelColumn("编号", 0)]
        public int Id { get; set; }

        [ExcelColumn("姓名", 1)]
        public string Name { get; set; } = string.Empty;

        [ExcelColumn(Ignore = true)]
        public string Password { get; set; } = string.Empty;

        [ExcelColumn("创建时间", 3)]
        public DateTime CreatedAt { get; set; }

        public int Age { get; set; }
    }

    public class ModelWithEnum
    {
        public int Id { get; set; }
        public Status Status { get; set; }
        public string Name { get; set; } = string.Empty;
    }

    public class ModelWithNullableEnum
    {
        public int Id { get; set; }
        public Status? Status { get; set; }
        public Priority? Priority { get; set; }
    }

    public enum Status
    {
        None = 0,
        Active = 1,
        Inactive = 2,
        Pending = 3
    }

    public enum Priority
    {
        Low = 0,
        Medium = 1,
        High = 2,
        Critical = 3
    }

    public class ModelWithDefaultValues
    {
        public int Id { get; set; } = 100;
        public string Name { get; set; } = "Default";
        public DateTime CreatedAt { get; set; } = DateTime.Now;
        public bool IsActive { get; set; } = true;
        public double Score { get; set; } = 99.9;
    }

    public class ModelWithAllNullable
    {
        public int? Id { get; set; }
        public string? Name { get; set; }
        public DateTime? CreatedAt { get; set; }
        public bool? IsActive { get; set; }
        public double? Score { get; set; }
        public decimal? Amount { get; set; }
        public Guid? UniqueId { get; set; }
        public long? Count { get; set; }
    }

    public class ModelWithManyColumns
    {
        public int Col1 { get; set; }
        public int Col2 { get; set; }
        public int Col3 { get; set; }
        public int Col4 { get; set; }
        public int Col5 { get; set; }
        public int Col6 { get; set; }
        public int Col7 { get; set; }
        public int Col8 { get; set; }
        public int Col9 { get; set; }
        public int Col10 { get; set; }
        public int Col11 { get; set; }
        public int Col12 { get; set; }
        public int Col13 { get; set; }
        public int Col14 { get; set; }
        public int Col15 { get; set; }
        public int Col16 { get; set; }
        public int Col17 { get; set; }
        public int Col18 { get; set; }
        public int Col19 { get; set; }
        public int Col20 { get; set; }
    }
}
