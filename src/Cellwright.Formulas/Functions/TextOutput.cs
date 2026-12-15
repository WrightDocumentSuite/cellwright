using System.Globalization;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// The culture <c>TEXT</c> prints with. It starts from the culture the format was written in
/// and corrects the two places where a platform's locale data and Excel part ways.
/// </summary>
/// <remarks>
/// A non-breaking space as the group separator: Excel groups digits in <c>TEXT</c> with a plain
/// space under such a locale — measured with the separator set to U+00A0, and the reason a
/// Swedish-authored workbook caches <c>349 578 723 238,40</c> with ordinary spaces.
/// <para>
/// Russian month and day names: Excel writes <c>Март</c>, <c>мар</c>, <c>Ср</c> and
/// <c>среда</c>, while the names a runtime ships differ by platform and by the version of its
/// locale data. A formula's result should not.
/// </para>
/// <para>
/// The date separator: <c>TEXT(d,"М/Д/ГГГГ")</c> gives <c>3/15/2023</c> under a locale whose
/// dates are written with points. The slash is printed as typed.
/// </para>
/// </remarks>
internal static class TextOutput
{
    public static CultureInfo For(CultureInfo culture)
    {
        bool hardSpace = culture.NumberFormat.NumberGroupSeparator == "\u00A0";
        bool russian = culture.TwoLetterISOLanguageName == "ru";
        bool ownDateSeparator = culture.DateTimeFormat.DateSeparator != "/";
        if (!hardSpace && !russian && !ownDateSeparator)
            return culture;

        var output = (CultureInfo)culture.Clone();
        if (hardSpace)
            output.NumberFormat.NumberGroupSeparator = " ";

        // A slash in the format is a slash in the text, whatever separates dates in the locale.
        output.DateTimeFormat.DateSeparator = "/";

        if (russian)
        {
            DateTimeFormatInfo dates = output.DateTimeFormat;
            dates.MonthNames =
            [
                "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь",
                "Ноябрь", "Декабрь", "",
            ];
            dates.AbbreviatedMonthNames =
                ["янв", "фев", "мар", "апр", "май", "июн", "июл", "авг", "сен", "окт", "ноя", "дек", ""];
            dates.DayNames =
                ["воскресенье", "понедельник", "вторник", "среда", "четверг", "пятница", "суббота"];
            dates.AbbreviatedDayNames = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];
        }

        return CultureInfo.ReadOnly(output);
    }
}
