namespace Cellwright;

/// <summary>
/// Excel's "Enable iterative calculation" setting: whether formulas caught in a circular
/// reference are repeated until they settle, how many rounds one recalculation may take and
/// how small a change counts as settled. Stored in the <c>iterate</c>, <c>iterateCount</c> and
/// <c>iterateDelta</c> attributes of <c>calcPr</c> (§18.2.2).
/// </summary>
/// <remarks>
/// The setting travels with the file, so a workbook that was built around a circular
/// reference — a loan that funds its own interest, a running counter — calculates the same
/// way after a round trip. The calculation engine reads it on every pass.
/// </remarks>
public sealed class IterationSettings
{
    /// <summary>Rounds Excel allows by default.</summary>
    public const int DefaultMaxIterations = 100;

    /// <summary>The change Excel treats as settled by default.</summary>
    public const double DefaultMaxChange = 0.001;

    /// <summary>The largest round count Excel's own options dialog accepts.</summary>
    public const int MaxIterationsLimit = 32767;

    private readonly Action? _changed;

    /// <summary>Creates the default setting: iteration off, 100 rounds, a change of 0.001.</summary>
    public IterationSettings()
    {
    }

    internal IterationSettings(Action changed) => _changed = changed;

    /// <summary>
    /// Whether circular references are iterated. When off, a cell in a circular reference and
    /// every formula that depends on it keep the value they had.
    /// </summary>
    public bool Enabled
    {
        get;
        set
        {
            if (field == value)
                return;
            field = value;
            _changed?.Invoke();
        }
    }

    /// <summary>
    /// The most rounds one recalculation may take, from 0 to <see cref="MaxIterationsLimit"/>.
    /// Zero evaluates nothing, which is also what Excel does with a file that says so.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is outside the range.</exception>
    public int MaxIterations
    {
        get;
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, MaxIterationsLimit);
            if (field == value)
                return;
            field = value;
            _changed?.Invoke();
        }
    } = DefaultMaxIterations;

    /// <summary>
    /// Iteration stops once no number changed by this much or more in a round. Zero never
    /// stops early: every round up to <see cref="MaxIterations"/> runs.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is negative or not finite.</exception>
    public double MaxChange
    {
        get;
        set
        {
            if (!double.IsFinite(value) || value < 0)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The maximum change must be a non-negative finite number.");
            if (field.Equals(value))
                return;
            field = value;
            _changed?.Invoke();
        }
    } = DefaultMaxChange;

    /// <summary>Whether every value is the one a file without the attributes means.</summary>
    internal bool IsDefault =>
        !Enabled && MaxIterations == DefaultMaxIterations && MaxChange.Equals(DefaultMaxChange);

    /// <summary>Takes the values of another instance, as when a loaded file is applied to the model.</summary>
    internal void CopyFrom(IterationSettings other)
    {
        Enabled = other.Enabled;
        MaxIterations = other.MaxIterations;
        MaxChange = other.MaxChange;
    }

    /// <summary>
    /// Applies values read from a file. Out-of-range numbers are brought into range rather than
    /// rejected: a workbook is still readable when its producer wrote a count Excel would refuse.
    /// </summary>
    internal void Load(bool enabled, long maxIterations, double maxChange)
    {
        Enabled = enabled;
        MaxIterations = (int)Math.Clamp(maxIterations, 0, MaxIterationsLimit);
        MaxChange = double.IsFinite(maxChange) && maxChange >= 0 ? maxChange : DefaultMaxChange;
    }
}
