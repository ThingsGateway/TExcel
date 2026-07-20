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

public class SpecialCharactersTests : IDisposable
{
    private readonly string _testDirectory;

    public SpecialCharactersTests()
    {
        _testDirectory = Path.Combine(Path.GetTempPath(), $"ExcelSpecialCharsTests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_testDirectory);
    }

    public void Dispose()
    {
        if (Directory.Exists(_testDirectory))
            Directory.Delete(_testDirectory, true);
    }

    #region XML 特殊字符测试

    [Fact]
    public void WriteAndRead_XmlSpecialCharacters_ShouldEscapeCorrectly()
    {
        var filePath = Path.Combine(_testDirectory, "xml_chars.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, XmlChars = "<test>" },
            new() { Id = 2, XmlChars = "test&data" },
            new() { Id = 3, XmlChars = "\"quoted\"" },
            new() { Id = 4, XmlChars = "'apostrophe'" },
            new() { Id = 5, XmlChars = "<>&\"'all" },
            new() { Id = 6, XmlChars = "a<b&c>d\"e'f" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(6, result.Count);
        Assert.Equal("<test>", result[0].XmlChars);
        Assert.Equal("test&data", result[1].XmlChars);
        Assert.Equal("\"quoted\"", result[2].XmlChars);
        Assert.Equal("'apostrophe'", result[3].XmlChars);
        Assert.Equal("<>&\"'all", result[4].XmlChars);
        Assert.Equal("a<b&c>d\"e'f", result[5].XmlChars);
    }

    [Fact]
    public void WriteAndRead_MultipleXmlChars_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multiple_xml_chars.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, XmlChars = "<<<" },
            new() { Id = 2, XmlChars = ">>>" },
            new() { Id = 3, XmlChars = "&&&" },
            new() { Id = 4, XmlChars = "\"\"\"" },
            new() { Id = 5, XmlChars = "'''" },
            new() { Id = 6, XmlChars = "<<>>&&\"\"''" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(6, result.Count);
        Assert.Equal("<<<", result[0].XmlChars);
        Assert.Equal(">>>", result[1].XmlChars);
        Assert.Equal("&&&", result[2].XmlChars);
        Assert.Equal("\"\"\"", result[3].XmlChars);
        Assert.Equal("'''", result[4].XmlChars);
        Assert.Equal("<<>>&&\"\"''", result[5].XmlChars);
    }

    #endregion

    #region Unicode 字符测试

    [Fact]
    public void WriteAndRead_UnicodeCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "unicode.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, UnicodeChars = "Hello World" },
            new() { Id = 2, UnicodeChars = "\u00A9\u00AE\u2122" },
            new() { Id = 3, UnicodeChars = "\u263A\u263B\u263C" },
            new() { Id = 4, UnicodeChars = "\u4E00\u4E01\u4E02" },
            new() { Id = 5, UnicodeChars = "\u0391\u0392\u0393" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("Hello World", result[0].UnicodeChars);
        Assert.Equal("\u00A9\u00AE\u2122", result[1].UnicodeChars);
        Assert.Equal("\u263A\u263B\u263C", result[2].UnicodeChars);
        Assert.Equal("\u4E00\u4E01\u4E02", result[3].UnicodeChars);
        Assert.Equal("\u0391\u0392\u0393", result[4].UnicodeChars);
    }

    [Fact]
    public void WriteAndRead_EmojiCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "emoji.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, EmojiChars = "😀😁😂" },
            new() { Id = 2, EmojiChars = "🎉🎊🎁" },
            new() { Id = 3, EmojiChars = "❤️💙💚" },
            new() { Id = 4, EmojiChars = "👍👎👌" },
            new() { Id = 5, EmojiChars = "🚀⭐🌈" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("😀😁😂", result[0].EmojiChars);
        Assert.Equal("🎉🎊🎁", result[1].EmojiChars);
        Assert.Equal("❤️💙💚", result[2].EmojiChars);
        Assert.Equal("👍👎👌", result[3].EmojiChars);
        Assert.Equal("🚀⭐🌈", result[4].EmojiChars);
    }

    #endregion

    #region 多语言字符测试

    [Fact]
    public void WriteAndRead_ChineseCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "chinese.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, ChineseChars = "简体中文" },
            new() { Id = 2, ChineseChars = "繁體中文" },
            new() { Id = 3, ChineseChars = "中文测试数据" },
            new() { Id = 4, ChineseChars = "一二三四五六七八九十" },
            new() { Id = 5, ChineseChars = "北京上海广州深圳" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("简体中文", result[0].ChineseChars);
        Assert.Equal("繁體中文", result[1].ChineseChars);
        Assert.Equal("中文测试数据", result[2].ChineseChars);
        Assert.Equal("一二三四五六七八九十", result[3].ChineseChars);
        Assert.Equal("北京上海广州深圳", result[4].ChineseChars);
    }

    [Fact]
    public void WriteAndRead_JapaneseCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "japanese.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, JapaneseChars = "ひらがな" },
            new() { Id = 2, JapaneseChars = "カタカナ" },
            new() { Id = 3, JapaneseChars = "漢字" },
            new() { Id = 4, JapaneseChars = "日本語テスト" },
            new() { Id = 5, JapaneseChars = "東京大阪京都" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("ひらがな", result[0].JapaneseChars);
        Assert.Equal("カタカナ", result[1].JapaneseChars);
        Assert.Equal("漢字", result[2].JapaneseChars);
        Assert.Equal("日本語テスト", result[3].JapaneseChars);
        Assert.Equal("東京大阪京都", result[4].JapaneseChars);
    }

    [Fact]
    public void WriteAndRead_KoreanCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "korean.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, KoreanChars = "한글" },
            new() { Id = 2, KoreanChars = "한국어" },
            new() { Id = 3, KoreanChars = "테스트 데이터" },
            new() { Id = 4, KoreanChars = "서울부산인천" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(4, result.Count);
        Assert.Equal("한글", result[0].KoreanChars);
        Assert.Equal("한국어", result[1].KoreanChars);
        Assert.Equal("테스트 데이터", result[2].KoreanChars);
        Assert.Equal("서울부산인천", result[3].KoreanChars);
    }

    [Fact]
    public void WriteAndRead_RussianCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "russian.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, RussianChars = "Русский" },
            new() { Id = 2, RussianChars = "Тестовые данные" },
            new() { Id = 3, RussianChars = "Москва" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("Русский", result[0].RussianChars);
        Assert.Equal("Тестовые данные", result[1].RussianChars);
        Assert.Equal("Москва", result[2].RussianChars);
    }

    [Fact]
    public void WriteAndRead_ArabicCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "arabic.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, ArabicChars = "العربية" },
            new() { Id = 2, ArabicChars = "اختبار" },
            new() { Id = 3, ArabicChars = "بيانات" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("العربية", result[0].ArabicChars);
        Assert.Equal("اختبار", result[1].ArabicChars);
        Assert.Equal("بيانات", result[2].ArabicChars);
    }

    [Fact]
    public void WriteAndRead_MixedLanguages_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "mixed_languages.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Chinese"] = "中文", ["Japanese"] = "日本語", ["Korean"] = "한국어", ["English"] = "English" },
            new() { ["Chinese"] = "你好世界", ["Japanese"] = "こんにちは", ["Korean"] = "안녕하세요", ["English"] = "Hello World" },
            new() { ["Chinese"] = "测试123", ["Japanese"] = "テスト456", ["Korean"] = "테스트789", ["English"] = "Test000" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("中文", result[0]["Chinese"]);
        Assert.Equal("日本語", result[0]["Japanese"]);
        Assert.Equal("한국어", result[0]["Korean"]);
        Assert.Equal("English", result[0]["English"]);
    }

    #endregion

    #region 多行文本测试

    [Fact]
    public void WriteAndRead_MultiLineText_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "multiline.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, MultiLineText = "Line1\nLine2\nLine3" },
            new() { Id = 2, MultiLineText = "First line\r\nSecond line" },
            new() { Id = 3, MultiLineText = "Single line" },
            new() { Id = 4, MultiLineText = "\n\n\n" },
            new() { Id = 5, MultiLineText = "Line1\rLine2\rLine3" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(5, result.Count);
        Assert.Equal("Line1\nLine2\nLine3", result[0].MultiLineText);
        Assert.Equal("First line\r\nSecond line", result[1].MultiLineText);
        Assert.Equal("Single line", result[2].MultiLineText);
        Assert.Equal("\n\n\n", result[3].MultiLineText);
        Assert.Equal("Line1\rLine2\rLine3", result[4].MultiLineText);
    }

    [Fact]
    public void WriteAndRead_ComplexMultiLine_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "complex_multiline.xlsx");
        var complexText = "Header\n" +
                          "=======\n" +
                          "Line 1: <tag>content</tag>\n" +
                          "Line 2: Special & chars \"quotes\"\n" +
                          "Line 3: 中文测试\n" +
                          "Line 4: 😀emoji\n" +
                          "Footer";

        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, MultiLineText = complexText }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(complexText, result[0].MultiLineText);
    }

    #endregion

    #region 制表符和空格测试

    [Fact]
    public void WriteAndRead_TabAndSpaces_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "tabs_spaces.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, TabAndSpaces = "\t\t\t" },
            new() { Id = 2, TabAndSpaces = "   " },
            new() { Id = 3, TabAndSpaces = "\t \t \t " },
            new() { Id = 4, TabAndSpaces = "Tab\tSeparated\tValues" },
            new() { Id = 5, TabAndSpaces = "  Leading and trailing  " },
            new() { Id = 6, TabAndSpaces = "Mixed\t spaces\nand newlines" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Equal(6, result.Count);
        Assert.Equal("\t\t\t", result[0].TabAndSpaces);
        Assert.Equal("   ", result[1].TabAndSpaces);
        Assert.Equal("\t \t \t ", result[2].TabAndSpaces);
        Assert.Equal("Tab\tSeparated\tValues", result[3].TabAndSpaces);
        Assert.Equal("  Leading and trailing  ", result[4].TabAndSpaces);
        Assert.Equal("Mixed\t spaces\nand newlines", result[5].TabAndSpaces);
    }

    #endregion

    #region 组合特殊字符测试

    [Fact]
    public void WriteAndRead_AllSpecialCharacters_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "all_special.xlsx");
        var allSpecial = "XML: <>&\"'\n" +
                         "Unicode: \u00A9\u00AE\n" +
                         "Emoji: 😀🎉\n" +
                         "Chinese: 中文\n" +
                         "Japanese: 日本語\n" +
                         "Tabs: \t\t\n" +
                         "Spaces:     ";

        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, XmlChars = allSpecial }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(allSpecial, result[0].XmlChars);
    }

    [Fact]
    public void WriteAndRead_DictionaryWithSpecialChars_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "dict_special.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["<Key>"] = "<Value>", ["Key&Name"] = "Value&Data", ["Key\"Quote"] = "Value\"Quote" },
            new() { ["<Key>"] = "中文值", ["Key&Name"] = "日本語値", ["Key\"Quote"] = "한글값" },
            new() { ["<Key>"] = "Line1\nLine2", ["Key&Name"] = "Tab\tValue", ["Key\"Quote"] = "Test" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(3, result.Count);
        Assert.Equal("<Value>", result[0]["<Key>"]);
        Assert.Equal("Value&Data", result[0]["Key&Name"]);
        Assert.Equal("Value\"Quote", result[0]["Key\"Quote"]);
        Assert.Equal("中文值", result[1]["<Key>"]);
        Assert.Equal("日本語値", result[1]["Key&Name"]);
        Assert.Equal("한글값", result[1]["Key\"Quote"]);
        Assert.Equal("Line1\nLine2", result[2]["<Key>"]);
        Assert.Equal("Tab\tValue", result[2]["Key&Name"]);
        Assert.Equal("Test", result[2]["Key\"Quote"]);
    }

    #endregion

    #region OpenXML 转义序列测试

    [Fact]
    public void WriteAndRead_JsonWithCarriageReturns_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "json_with_cr.xlsx");
        var jsonContent = "{\r\n   \"InputMin\": \"0\",\r\n   \"OutputMin\": \"0\",\r\n   \"InputMax\": \"3000\",\r\n   \"OutputMax\": \"300\"\r\n }";

        var data = new List<Dictionary<string, object?>>
        {
            new() { ["JsonData"] = jsonContent }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Single(result);
        Assert.Equal(jsonContent, result[0]["JsonData"]);
    }

    [Fact]
    public void WriteAndRead_MixedLineEndings_ShouldPreserveCarriageReturn()
    {
        var filePath = Path.Combine(_testDirectory, "mixed_line_endings.xlsx");
        var data = new List<TestModels.SpecialCharactersModel>
        {
            new() { Id = 1, MultiLineText = "Line1\rLine2\nLine3\r\nLine4" }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.Query<TestModels.SpecialCharactersModel>(filePath).ToList();

        Assert.Single(result);
        Assert.Equal("Line1\rLine2\nLine3\r\nLine4", result[0].MultiLineText);
    }

    #endregion

    #region 空白字符测试

    [Fact]
    public void WriteAndRead_WhitespaceVariants_ShouldWork()
    {
        var filePath = Path.Combine(_testDirectory, "whitespace.xlsx");
        var data = new List<Dictionary<string, object?>>
        {
            new() { ["Value"] = " " },
            new() { ["Value"] = "  " },
            new() { ["Value"] = "\t" },
            new() { ["Value"] = "\n" },
            new() { ["Value"] = "\r" },
            new() { ["Value"] = "\r\n" },
            new() { ["Value"] = " \t\n\r " }
        };

        Excel.SaveAs(filePath, data);
        var result = Excel.QueryAsDictionary(filePath).ToList();

        Assert.Equal(7, result.Count);
        Assert.Equal(" ", result[0]["Value"]);
        Assert.Equal("  ", result[1]["Value"]);
        Assert.Equal("\t", result[2]["Value"]);
        Assert.Equal("\n", result[3]["Value"]);
        Assert.Equal("\r", result[4]["Value"]);
        Assert.Equal("\r\n", result[5]["Value"]);
        Assert.Equal(" \t\n\r ", result[6]["Value"]);
    }

    #endregion
}
