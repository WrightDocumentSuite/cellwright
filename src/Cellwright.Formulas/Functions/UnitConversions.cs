namespace Cellwright.Formulas.Functions;

/// <summary>
/// The units of <c>CONVERT</c>. Each is so many of the first of its kind; temperatures also start
/// at different points and go through the kelvin.
/// </summary>
/// <remarks>
/// The sizes and the units that take a prefix are those Excel answered with, unit by unit. Some
/// differ from its documentation: the mile per hour, the pond and the British pint take prefixes.
/// </remarks>
internal static class UnitConversions
{
    private const double PointsPerInch = 72;
    private const double Inch = 0.0254;
    private const double Foot = 0.3048;
    private const double Yard = 0.9144;
    private const double Mile = 1609.344;
    private const double NauticalMile = 1852;
    private const double Angstrom = 1e-10;
    private const double LightYear = 9.46073047258e15;
    private const double LitersPerCubicMeter = 1000;

    /// <summary>
    /// A unit: what it measures, how many of the base unit it is, whether a prefix may stand
    /// before it and the power it is raised to with its prefix. A <c>km2</c> is a million <c>m2</c>.
    /// </summary>
    private readonly record struct Unit(string Kind, double Size, bool TakesPrefix, int Power = 1, bool IsBinary = false);

    private static readonly Dictionary<string, Unit> s_units = BuildUnits();

    private static readonly (string Prefix, double Factor)[] s_decimalPrefixes =
    [
        ("Y", 1e24), ("Z", 1e21), ("E", 1e18), ("P", 1e15), ("T", 1e12), ("G", 1e9), ("M", 1e6),
        ("k", 1e3), ("h", 1e2), ("da", 1e1), ("e", 1e1), ("d", 1e-1), ("c", 1e-2), ("m", 1e-3),
        ("u", 1e-6), ("n", 1e-9), ("p", 1e-12), ("f", 1e-15), ("a", 1e-18), ("z", 1e-21), ("y", 1e-24),
    ];

    private static readonly (string Prefix, double Factor)[] s_binaryPrefixes =
    [
        ("Yi", Math.Pow(2, 80)), ("Zi", Math.Pow(2, 70)), ("Ei", Math.Pow(2, 60)), ("Pi", Math.Pow(2, 50)),
        ("Ti", Math.Pow(2, 40)), ("Gi", Math.Pow(2, 30)), ("Mi", Math.Pow(2, 20)), ("ki", Math.Pow(2, 10)),
    ];

    /// <summary><c>CONVERT(number, from, to)</c>. Units it does not know or cannot compare are <c>#N/A</c>.</summary>
    public static FormulaValue Convert(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        if (!Args.TryNumber(context, args[0], out double number, out CellValue error))
            return FormulaValue.Scalar(error);
        if (args[1].IsError || args[2].IsError)
            return args[1].IsError ? args[1] : args[2];

        if (!TryResolve(Args.Text(context, args[1]), out Unit from, out double fromSize, out double fromZero) ||
            !TryResolve(Args.Text(context, args[2]), out Unit to, out double toSize, out double toZero) ||
            from.Kind != to.Kind)
        {
            return FormulaValue.Error(ExcelError.NotAvailable);
        }

        if (fromZero == toZero)
            return DistributionFunctions.Finite(number * fromSize / toSize);

        // 32 F come to 0 C and not to the 5.7E-14 the subtraction leaves in binary.
        double degrees = (number + fromZero) * fromSize / toSize;
        return DistributionFunctions.Finite(Precision.Clear(degrees, degrees - toZero));
    }

    /// <summary>Looks a unit up, with a prefix or without. Capital and small letters are not the same.</summary>
    /// <param name="text">What it is called.</param>
    /// <param name="unit">The unit.</param>
    /// <param name="size">Its size with the prefix.</param>
    /// <param name="zero">How many of it lie between the absolute zero and its own.</param>
    private static bool TryResolve(string text, out Unit unit, out double size, out double zero)
    {
        zero = 0;
        if (s_units.TryGetValue(text, out unit))
        {
            size = unit.Size;
            zero = ZeroOf(text);
            return true;
        }

        foreach ((string prefix, double factor) in s_binaryPrefixes)
        {
            if (text.StartsWith(prefix, StringComparison.Ordinal) &&
                s_units.TryGetValue(text[prefix.Length..], out unit) && unit.IsBinary)
            {
                size = unit.Size * factor;
                return true;
            }
        }

        foreach ((string prefix, double factor) in s_decimalPrefixes)
        {
            if (text.StartsWith(prefix, StringComparison.Ordinal) &&
                s_units.TryGetValue(text[prefix.Length..], out unit) && unit.TakesPrefix)
            {
                size = unit.Size * unit.Power switch
                {
                    1 => factor,
                    2 => factor * factor,
                    _ => factor * factor * factor,
                };
                return true;
            }
        }

        size = 0;
        return false;
    }

    private static double ZeroOf(string unit) => unit switch
    {
        "C" or "cel" => 273.15,
        "F" or "fah" => 459.67,
        "Reau" => 273.15 * 0.8,
        _ => 0,
    };

    private static Dictionary<string, Unit> BuildUnits()
    {
        var units = new Dictionary<string, Unit>(StringComparer.Ordinal);

        // Grams.
        AddMetric("weight", 1, "g");
        AddMetric("weight", 1.660538782e-24, "u");
        Add("weight", 14593.90293720636, "sg");
        Add("weight", 453.59237, "lbm");
        Add("weight", 28.349523125, "ozm");
        Add("weight", 0.06479891, "grain");
        Add("weight", 45359.237, "cwt", "shweight");
        Add("weight", 50802.34544, "uk_cwt", "lcwt", "hweight");
        Add("weight", 6350.29318, "stone");
        Add("weight", 907184.74, "ton");
        Add("weight", 1016046.9088, "uk_ton", "LTON", "brton");

        // Meters.
        AddMetric("distance", 1, "m");
        AddMetric("distance", Angstrom, "ang");
        AddMetric("distance", LightYear, "ly");
        AddMetric("distance", 3.08567758128e16, "parsec", "pc");
        Add("distance", Mile, "mi");
        Add("distance", NauticalMile, "Nmi");
        Add("distance", Inch, "in");
        Add("distance", Foot, "ft");
        Add("distance", Yard, "yd");
        Add("distance", 1.143, "ell");
        Add("distance", Inch / PointsPerInch, "Picapt", "Pica");
        Add("distance", Inch / 6, "pica");
        Add("distance", 1609.3472186944375, "survey_mi");

        // Seconds.
        AddMetric("time", 1, "sec", "s");
        Add("time", 31557600, "yr");
        Add("time", 86400, "day", "d");
        Add("time", 3600, "hr");
        Add("time", 60, "mn", "min");

        // Pascals.
        AddMetric("pressure", 1, "Pa", "p");
        AddMetric("pressure", 101325, "atm", "at");
        AddMetric("pressure", 133.322, "mmHg");
        Add("pressure", 6894.757293168361, "psi");
        Add("pressure", 133.32236842105263, "Torr");

        // Newtons.
        AddMetric("force", 1, "N");
        AddMetric("force", 1e-5, "dyn", "dy");
        AddMetric("force", 0.00980665, "pond");
        Add("force", 4.4482216152605, "lbf");

        // Joules.
        AddMetric("energy", 1, "J");
        AddMetric("energy", 1e-7, "e");
        AddMetric("energy", 4.184, "c");
        AddMetric("energy", 4.1868, "cal");
        AddMetric("energy", 1.602176487e-19, "eV", "ev");
        AddMetric("energy", 3600, "Wh", "wh");
        Add("energy", 2684519.5376961729, "HPh", "hh");
        Add("energy", 1.3558179483314004, "flb");
        Add("energy", 1055.05585262, "BTU", "btu");

        // Watts.
        AddMetric("power", 1, "W", "w");
        Add("power", 745.69987158227022, "HP", "h");
        Add("power", 735.49875, "PS");

        // Teslas.
        AddMetric("magnetism", 1, "T");
        AddMetric("magnetism", 1e-4, "ga");

        // Kelvins, see also ZeroOf.
        AddMetric("temperature", 1, "K", "kel");
        Add("temperature", 1, "C", "cel");
        Add("temperature", 5.0 / 9, "F", "fah", "Rank");
        Add("temperature", 1.25, "Reau");

        // Liters.
        AddMetric("volume", 1, "l", "L", "lt");
        AddMetric("volume", 0.56826125, "uk_pt");
        Add("volume", 0.00492892159375, "tsp");
        Add("volume", 0.005, "tspm");
        Add("volume", 0.01478676478125, "tbs");
        Add("volume", 0.0295735295625, "oz");
        Add("volume", 0.2365882365, "cup");
        Add("volume", 0.473176473, "pt", "us_pt");
        Add("volume", 0.946352946, "qt");
        Add("volume", 1.1365225, "uk_qt");
        Add("volume", 3.785411784, "gal");
        Add("volume", 4.54609, "uk_gal");
        Add("volume", 158.987294928, "barrel");
        Add("volume", 35.23907016688, "bushel");
        Add("volume", 2831.6846592, "GRT", "regton");
        Add("volume", 1132.67386368, "MTON");
        AddCube(1, "m", takesPrefix: true);
        AddCube(Angstrom, "ang", takesPrefix: true);
        AddCube(LightYear, "ly");
        AddCube(Mile, "mi");
        AddCube(NauticalMile, "Nmi");
        AddCube(Inch, "in");
        AddCube(Foot, "ft");
        AddCube(Yard, "yd");
        AddCube(Inch / PointsPerInch, "Picapt");
        AddCube(Inch / PointsPerInch, "Pica");

        // Square meters.
        AddMetric("area", 100, "ar");
        Add("area", 10_000, "ha");
        Add("area", 2500, "Morgen");
        Add("area", 4046.8564224, "uk_acre");
        Add("area", 4046.8726098742522, "us_acre");
        AddSquare(1, "m", takesPrefix: true);
        AddSquare(Angstrom, "ang", takesPrefix: true);
        AddSquare(LightYear, "ly");
        AddSquare(Mile, "mi");
        AddSquare(NauticalMile, "Nmi");
        AddSquare(Inch, "in");
        AddSquare(Foot, "ft");
        AddSquare(Yard, "yd");
        AddSquare(Inch / PointsPerInch, "Picapt");
        AddSquare(Inch / PointsPerInch, "Pica");

        // Bits, the only ones with binary prefixes.
        units["bit"] = new Unit("information", 1, TakesPrefix: true, IsBinary: true);
        units["byte"] = new Unit("information", 8, TakesPrefix: true, IsBinary: true);

        // Meters per second.
        AddMetric("speed", 1, "m/s", "m/sec");
        AddMetric("speed", 1.0 / 3600, "m/h", "m/hr");
        AddMetric("speed", 0.44704, "mph");
        Add("speed", NauticalMile / 3600, "kn");
        Add("speed", 1853.184 / 3600, "admkn");

        return units;

        void Add(string kind, double size, params ReadOnlySpan<string> names)
        {
            foreach (string name in names)
                units[name] = new Unit(kind, size, TakesPrefix: false);
        }

        void AddMetric(string kind, double size, params ReadOnlySpan<string> names)
        {
            foreach (string name in names)
                units[name] = new Unit(kind, size, TakesPrefix: true);
        }

        void AddSquare(double side, string name, bool takesPrefix = false) =>
            units[name + "2"] = units[name + "^2"] = new Unit("area", side * side, takesPrefix, Power: 2);

        void AddCube(double side, string name, bool takesPrefix = false) =>
            units[name + "3"] = units[name + "^3"] =
                new Unit("volume", side * side * side * LitersPerCubicMeter, takesPrefix, Power: 3);
    }
}
