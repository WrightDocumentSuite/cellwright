using System.Globalization;

namespace Cellwright.Styles;

/// <summary>
/// The sixty table styles Excel has built in: <c>TableStyleLight1</c> to <c>21</c>, <c>TableStyleMedium1</c>
/// to <c>28</c> and <c>TableStyleDark1</c> to <c>11</c>.
/// </summary>
/// <remarks>
/// A file only names them, and the standard does not say what they look like. These are the definitions Excel
/// writes when a built-in style is duplicated and the copy is saved. They come in groups of seven — one in
/// black and grey, then one for each accent of the theme — so a group is one method with the colour given.
/// </remarks>
internal static class BuiltInTableStyles
{
    private const string Prefix = "TableStyle";

    // The tints as Excel writes them. The round numbers they stand for can come out one step off in a colour.
    private const double Pale = 0.79998168889431442;
    private const double Soft = 0.59999389629810485;
    private const double Muted = 0.39997558519241921;
    private const double Deep = -0.249977111117893;
    private const double Deepest = -0.499984740745262;
    private const double Grey = -0.14999847407452621;
    private const double DarkGrey = -0.34998626667073579;

    private static readonly ExcelColor White = ExcelColor.FromTheme(0);
    private static readonly ExcelColor Black = ExcelColor.FromTheme(1);

    /// <summary>The built-in style of a name, or <see langword="null"/> when Excel has none by it.</summary>
    public static TableStyle? Find(string name)
    {
        if (!name.StartsWith(Prefix, StringComparison.OrdinalIgnoreCase))
            return null;

        ReadOnlySpan<char> rest = name.AsSpan(Prefix.Length);
        return Numbered(rest, "Light", 21) is int light ? Light((light - 1) / 7, (light - 1) % 7)
            : Numbered(rest, "Medium", 28) is int medium ? Medium((medium - 1) / 7, (medium - 1) % 7)
            : Numbered(rest, "Dark", 11) is not int dark ? null
            : dark <= 7 ? Dark(dark - 1) : DarkPair(dark - 8);
    }

    private static int? Numbered(ReadOnlySpan<char> text, string family, int last) =>
        text.StartsWith(family, StringComparison.OrdinalIgnoreCase) &&
        text[family.Length..] is [not '0', ..] digits &&
        int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out int number) &&
        number <= last ? number : null;

    private static TableStyle Light(int group, int accent)
    {
        ExcelColor line = Main(accent);
        BorderEdge thin = new(BorderLineStyle.Thin, line);
        DifferentialStyle stripe = Fill(Paler(accent));

        if (group == 0)
        {
            // The only group that writes in its accent, darkened to stay readable on white.
            ExcelColor ink = accent == 0 ? Black : ExcelColor.FromTheme(line.ThemeIndex, Deep);
            DifferentialStyle bold = Bold(ink);
            return new TableStyle
            {
                [TableStylePart.WholeTable] = Ink(ink) with { Border = new BorderStyle { Top = thin, Bottom = thin } },
                [TableStylePart.HeaderRow] = bold with { Border = new BorderStyle { Bottom = thin } },
                [TableStylePart.TotalRow] = bold with { Border = new BorderStyle { Top = thin } },
                [TableStylePart.FirstColumn] = bold,
                [TableStylePart.LastColumn] = bold,
                [TableStylePart.FirstRowStripe] = stripe,
                [TableStylePart.FirstColumnStripe] = stripe,
            };
        }

        DifferentialStyle total = Bold(Black) with { Border = new BorderStyle { Top = new(BorderLineStyle.Double, line) } };
        if (group == 1)
        {
            // Lines instead of stripes: every row is a stripe of its own with a line above it.
            var above = new DifferentialStyle { Border = new BorderStyle { Top = thin } };
            var before = new DifferentialStyle { Border = new BorderStyle { Left = thin } };
            return new TableStyle
            {
                [TableStylePart.WholeTable] = Ink(Black) with { Border = BorderStyle.All(thin) },
                [TableStylePart.HeaderRow] = Bold(White) with { FillColor = line },
                [TableStylePart.TotalRow] = total,
                [TableStylePart.FirstColumn] = Bold(Black),
                [TableStylePart.LastColumn] = Bold(Black),
                [TableStylePart.FirstRowStripe] = above,
                [TableStylePart.SecondRowStripe] = above,
                [TableStylePart.FirstColumnStripe] = before,
                [TableStylePart.SecondColumnStripe] = before,
            };
        }

        return new TableStyle
        {
            [TableStylePart.WholeTable] = Ink(Black) with { Border = BorderStyle.All(thin), InnerVertical = thin, InnerHorizontal = thin },
            [TableStylePart.HeaderRow] = Bold(Black) with { Border = new BorderStyle { Bottom = new(BorderLineStyle.Medium, line) } },
            [TableStylePart.TotalRow] = total,
            [TableStylePart.FirstColumn] = Bold(Black),
            [TableStylePart.LastColumn] = Bold(Black),
            [TableStylePart.FirstRowStripe] = stripe,
            [TableStylePart.FirstColumnStripe] = stripe,
        };
    }

    private static TableStyle Medium(int group, int accent)
    {
        ExcelColor main = Main(accent);
        BorderEdge thin = new(BorderLineStyle.Thin, accent == 0 ? Black : ExcelColor.FromTheme(main.ThemeIndex, Muted));
        DifferentialStyle solid = Bold(White) with { FillColor = main };

        switch (group)
        {
            case 0:
                {
                    DifferentialStyle stripe = Fill(Paler(accent));
                    return new TableStyle
                    {
                        [TableStylePart.WholeTable] = Ink(Black) with { Border = BorderStyle.All(thin), InnerHorizontal = thin },
                        [TableStylePart.HeaderRow] = solid,
                        [TableStylePart.TotalRow] = Bold(Black) with { Border = new BorderStyle { Top = new(BorderLineStyle.Double, main) } },
                        [TableStylePart.FirstColumn] = Bold(Black),
                        [TableStylePart.LastColumn] = Bold(Black),
                        [TableStylePart.FirstRowStripe] = stripe,
                        [TableStylePart.FirstColumnStripe] = stripe,
                    };
                }

            case 1:
                {
                    BorderEdge gap = new(BorderLineStyle.Thin, White);
                    BorderEdge wide = new(BorderLineStyle.Thick, White);
                    DifferentialStyle stripe = Fill(Stronger(accent));
                    return new TableStyle
                    {
                        [TableStylePart.WholeTable] = Ink(Black) with { FillColor = Paler(accent), InnerVertical = gap, InnerHorizontal = gap },
                        [TableStylePart.HeaderRow] = solid with { Border = new BorderStyle { Bottom = wide } },
                        [TableStylePart.TotalRow] = solid with { Border = new BorderStyle { Top = wide } },
                        [TableStylePart.FirstColumn] = solid,
                        [TableStylePart.LastColumn] = solid,
                        [TableStylePart.FirstRowStripe] = stripe,
                        [TableStylePart.FirstColumnStripe] = stripe,
                    };
                }

            case 2:
                {
                    BorderEdge frame = new(BorderLineStyle.Medium, Black);
                    BorderEdge inner = accent == 0 ? new(BorderLineStyle.Thin, Black) : default;
                    DifferentialStyle stripe = Fill(Paler(0));
                    return new TableStyle
                    {
                        [TableStylePart.WholeTable] = Ink(Black) with
                        {
                            Border = new BorderStyle { Top = frame, Bottom = frame, Left = inner, Right = inner },
                            InnerVertical = inner,
                            InnerHorizontal = inner,
                        },
                        [TableStylePart.HeaderRow] = solid with { Border = new BorderStyle { Bottom = frame } },
                        [TableStylePart.TotalRow] = new() { Border = new BorderStyle { Top = new(BorderLineStyle.Double, Black) } },
                        [TableStylePart.FirstColumn] = solid,
                        [TableStylePart.LastColumn] = solid,
                        [TableStylePart.FirstRowStripe] = stripe,
                        [TableStylePart.FirstColumnStripe] = stripe,
                    };
                }

            default:
                {
                    DifferentialStyle stripe = Fill(Stronger(accent));
                    return new TableStyle
                    {
                        [TableStylePart.WholeTable] = Ink(Black) with
                        {
                            FillColor = Paler(accent),
                            Border = BorderStyle.All(thin),
                            InnerVertical = thin,
                            InnerHorizontal = thin,
                        },
                        [TableStylePart.HeaderRow] = Bold(Black),
                        [TableStylePart.TotalRow] = Bold(Black) with { Border = new BorderStyle { Top = new(BorderLineStyle.Medium, main) } },
                        [TableStylePart.FirstColumn] = Bold(Black),
                        [TableStylePart.LastColumn] = Bold(Black),
                        [TableStylePart.FirstRowStripe] = stripe,
                        [TableStylePart.FirstColumnStripe] = stripe,
                    };
                }
        }
    }

    private static TableStyle Dark(int accent)
    {
        // Black has nothing darker than itself, so the neutral one takes its shades from the grey end.
        ExcelColor body = accent == 0 ? ExcelColor.FromTheme(1, 0.44999542222357858) : Main(accent);
        ExcelColor shade = accent == 0 ? ExcelColor.FromTheme(1, -Deep) : ExcelColor.FromTheme(body.ThemeIndex, Deep);
        ExcelColor foot = accent == 0 ? ExcelColor.FromTheme(1, -Grey) : ExcelColor.FromTheme(body.ThemeIndex, Deepest);
        BorderEdge line = new(BorderLineStyle.Medium, White);
        DifferentialStyle column = Bold(White) with { FillColor = shade };

        return new TableStyle
        {
            [TableStylePart.WholeTable] = Ink(White) with { FillColor = body },
            [TableStylePart.HeaderRow] = Bold(White) with { FillColor = Black, Border = new BorderStyle { Bottom = line } },
            [TableStylePart.TotalRow] = Bold(White) with { FillColor = foot, Border = new BorderStyle { Top = line } },
            [TableStylePart.FirstColumn] = column with { Border = new BorderStyle { Right = line } },
            [TableStylePart.LastColumn] = column with { Border = new BorderStyle { Left = line } },
            [TableStylePart.FirstRowStripe] = Fill(shade),
            [TableStylePart.FirstColumnStripe] = Fill(shade),
        };
    }

    /// <summary>The last four, which pair one accent for the rows with the next one for the header.</summary>
    private static TableStyle DarkPair(int pair)
    {
        int accent = pair == 0 ? 0 : (2 * pair) - 1;
        DifferentialStyle stripe = Fill(Stronger(accent));
        return new TableStyle
        {
            [TableStylePart.WholeTable] = Fill(Paler(accent)),
            [TableStylePart.HeaderRow] = Ink(White) with { FillColor = pair == 0 ? Black : Main(accent + 1) },
            [TableStylePart.TotalRow] = Bold(Black) with { Border = new BorderStyle { Top = new(BorderLineStyle.Double, Black) } },
            [TableStylePart.FirstColumn] = Bold(Black),
            [TableStylePart.LastColumn] = Bold(Black),
            [TableStylePart.FirstRowStripe] = stripe,
            [TableStylePart.FirstColumnStripe] = stripe,
        };
    }

    /// <summary>Black for the neutral style of a group, the theme's accent for the others.</summary>
    private static ExcelColor Main(int accent) => accent == 0 ? Black : ExcelColor.FromTheme(3 + accent);

    private static ExcelColor Paler(int accent) =>
        accent == 0 ? ExcelColor.FromTheme(0, Grey) : ExcelColor.FromTheme(3 + accent, Pale);

    private static ExcelColor Stronger(int accent) =>
        accent == 0 ? ExcelColor.FromTheme(0, DarkGrey) : ExcelColor.FromTheme(3 + accent, Soft);

    private static DifferentialStyle Ink(ExcelColor color) => new() { FontColor = color };

    private static DifferentialStyle Bold(ExcelColor color) => new() { Bold = true, FontColor = color };

    private static DifferentialStyle Fill(ExcelColor color) => new() { FillColor = color };
}
