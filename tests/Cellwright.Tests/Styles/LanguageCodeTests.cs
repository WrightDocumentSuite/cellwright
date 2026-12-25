using System.Globalization;
using System.Text.Json;
using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests.Styles;

/// <summary>
/// The names of months and days in the language a format asks for: <c>[$-419]d mmmm</c>. What Excel
/// 16.0 (build 20326) showed lies in <c>excel-language-codes.jsonl</c>, the same few codes for each
/// of 107 languages and everything its Russian ones were asked.
/// </summary>
public sealed class LanguageCodeTests
{
    /// <summary>
    /// Both the agreements and the known differences are asserted, see <c>why</c> in the file: the
    /// system's own formats, other calendars and scripts, and marks that name no language.
    /// </summary>
    [Fact]
    public void NamesAreTheOnesExcelShows()
    {
        CultureInfo culture = Russian();
        var failures = new List<string>();
        int read = 0;
        int differ = 0;
        foreach (string line in File.ReadLines(Path.Combine(TestDirectory(), "excel-language-codes.jsonl")))
        {
            using JsonDocument document = JsonDocument.Parse(line);
            JsonElement row = document.RootElement;
            string code = row.GetProperty("code").GetString()!;
            bool differs = row.TryGetProperty("cellwright", out JsonElement own);
            string expected = (differs ? own : row.GetProperty("excel")).GetString()!;
            string actual = NumberFormatRenderer.Format(CellValue.Number(row.GetProperty("serial").GetDouble()), code, culture);
            read++;
            differ += differs ? 1 : 0;
            if (actual != expected)
                failures.Add($"{row.GetProperty("serial")} as {code}: expected '{expected}', got '{actual}'");
        }

        Assert.Equal(2_261, read);
        Assert.Equal(169, differ);
        Assert.True(failures.Count == 0, $"{failures.Count} of {read} cases changed:\n{string.Join("\n", failures.Take(25))}");
    }

    /// <summary>The language is the format's, whatever the culture of the output is.</summary>
    [Theory]
    [InlineData("[$-419]d mmmm yyyy", "6 Март 2026")]
    [InlineData("[$-FC19]d mmmm yyyy", "6 марта 2026")]
    [InlineData("[$-ru-RU]dddd", "пятница")]
    [InlineData("[$-409]dddd, mmmm d", "Friday, March 6")]
    [InlineData("[$-de-DE]mmmm", "März")]
    [InlineData("[$-de]mmm", "Mrz")]
    [InlineData("[$-zh-Hans-CN]dddd", "星期五")]
    [InlineData("[$-409]h:mm AM/PM", "2:24 PM")]
    public void TheCultureOfTheOutputDoesNotMatter(string code, string expected)
    {
        foreach (string culture in new[] { "", "en-US", "ru-RU", "ja-JP" })
            Assert.Equal(expected, NumberFormatRenderer.Format(CellValue.Number(46087.6), code, CultureInfo.GetCultureInfo(culture)));
    }

    /// <summary>A bracket in quotes is text, and each section has a language of its own.</summary>
    [Theory]
    [InlineData(46087.0, "\"[$-419]\"mmmm", "[$-419]March")]
    [InlineData(46087.0, "[$-419]mmmm;[$-407]mmmm", "Март")]
    [InlineData(46087.0, "mmmm;[$-419]mmmm", "March")]
    [InlineData(46087.0, "[$€-407]mmmm", "€März")]
    public void TheMarkIsReadWhereItCounts(double serial, string code, string expected) =>
        Assert.Equal(expected, NumberFormatRenderer.Format(CellValue.Number(serial), code, CultureInfo.InvariantCulture));

    /// <summary>
    /// The culture of the Excel that was asked. Its names are written out, because every platform
    /// spells them its own way; the file relies on them where a mark names no language.
    /// </summary>
    private static CultureInfo Russian()
    {
        var culture = (CultureInfo)CultureInfo.GetCultureInfo("ru-RU").Clone();
        DateTimeFormatInfo dates = culture.DateTimeFormat;
        dates.MonthNames =
            ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь", ""];
        dates.AbbreviatedMonthNames =
            ["янв.", "февр.", "март", "апр.", "май", "июнь", "июль", "авг.", "сент.", "окт.", "нояб.", "дек.", ""];
        dates.DayNames = ["воскресенье", "понедельник", "вторник", "среда", "четверг", "пятница", "суббота"];
        dates.AbbreviatedDayNames = ["вс", "пн", "вт", "ср", "чт", "пт", "сб"];
        dates.AMDesignator = "AM";
        dates.PMDesignator = "PM";
        dates.DateSeparator = ".";
        dates.TimeSeparator = ":";
        return CultureInfo.ReadOnly(culture);
    }

    private static string TestDirectory()
    {
        for (DirectoryInfo? directory = new(AppContext.BaseDirectory); directory is not null; directory = directory.Parent)
        {
            if (File.Exists(Path.Combine(directory.FullName, "Cellwright.slnx")))
                return Path.Combine(directory.FullName, "tests", "Cellwright.Tests", "Styles");
        }

        throw new DirectoryNotFoundException("The tests are not running from inside the repository.");
    }
}
