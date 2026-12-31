using System.Globalization;

namespace Cellwright.Pdf.Tests;

/// <summary>A straight line a page draws, measured from its top left corner.</summary>
internal readonly record struct DrawnLine(double X1, double Y1, double X2, double Y2, double Width, string Color, string Dash)
{
    public bool IsLevel => Math.Abs(Y1 - Y2) < 0.001;

    public double Length => Math.Abs(X2 - X1) + Math.Abs(Y2 - Y1);
}

/// <summary>A filled box a page draws, measured from its top left corner.</summary>
internal readonly record struct DrawnBox(double X, double Y, double Width, double Height, string Color);

/// <summary>Reads the lines and the boxes back out of the content of a page.</summary>
internal static class DrawnLines
{
    /// <summary>The lines in the order they are drawn, with their colours as <c>RRGGBB</c>.</summary>
    public static List<DrawnLine> LinesOf(this Rendered rendered, int page = 0) => Read(rendered, page).Lines;

    /// <summary>The boxes in the order they are filled.</summary>
    public static List<DrawnBox> BoxesOf(this Rendered rendered, int page = 0) => Read(rendered, page).Boxes;

    private static (List<DrawnLine> Lines, List<DrawnBox> Boxes) Read(Rendered rendered, int page)
    {
        double height = rendered.Document.Pages[page].Height;
        var lines = new List<DrawnLine>();
        var boxes = new List<DrawnBox>();
        var states = new Stack<(double Width, string Stroke, string Fill, string Dash)>();
        (double Width, string Stroke, string Fill, string Dash) state = (1, "000000", "000000", "");
        List<double> numbers = [];
        double[] from = [], to = [], box = [];
        string dash = "";

        foreach (string token in rendered.Content(page).Replace("[", " [ ", StringComparison.Ordinal)
            .Replace("]", " ] ", StringComparison.Ordinal).Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries))
        {
            if (double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
            {
                numbers.Add(number);
                continue;
            }

            switch (token)
            {
                case "[": break;
                case "]": dash = string.Join(' ', numbers.Select(static value => value.ToString("0.##", CultureInfo.InvariantCulture))); break;
                case "d": state.Dash = dash; break;
                case "q": states.Push(state); break;
                case "Q": state = states.Pop(); break;
                case "w": state.Width = numbers[^1]; break;
                case "RG": state.Stroke = Hex(numbers); break;
                case "rg": state.Fill = Hex(numbers); break;
                case "m": from = [.. numbers]; break;
                case "l": to = [.. numbers]; break;
                case "re": box = [.. numbers]; break;
                case "S" when to.Length == 2:
                    lines.Add(new DrawnLine(from[0], height - from[1], to[0], height - to[1], state.Width, state.Stroke, state.Dash));
                    break;
                case "f" when box.Length == 4:
                    boxes.Add(new DrawnBox(box[0], height - box[1] - box[3], box[2], box[3], state.Fill));
                    break;
                default: break;
            }

            numbers.Clear();
        }

        return (lines, boxes);
    }

    private static string Hex(List<double> channels) =>
        string.Concat(channels.TakeLast(3).Select(static value => ((int)Math.Round(value * 255)).ToString("X2", CultureInfo.InvariantCulture)));
}
