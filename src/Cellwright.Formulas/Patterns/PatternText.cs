namespace Cellwright.Formulas.Patterns;

/// <summary>A pattern or a replacement while it is read, with the ways of writing that both have.</summary>
internal sealed class PatternText(string text)
{
    /// <summary>The highest number that a group can have, or be asked for by.</summary>
    public const int MaxGroup = 65535;

    public string Text { get; } = text;

    public int Position { get; set; }

    public bool AtEnd => Position >= Text.Length;

    /// <summary>How many characters are left, a pair of surrogates counting for two.</summary>
    public int Left => Text.Length - Position;

    public bool Is(char expected) => Position < Text.Length && Text[Position] == expected;

    public bool Is(string expected) => Text.AsSpan(Position).StartsWith(expected);

    /// <summary>Whether the character that many places on is the expected one.</summary>
    public bool IsAhead(int distance, char expected) =>
        Position + distance < Text.Length && Text[Position + distance] == expected;

    public bool IsDigit => IsDigitAhead(0);

    public bool IsDigitAhead(int distance) =>
        Position + distance < Text.Length && char.IsAsciiDigit(Text[Position + distance]);

    /// <summary>Goes past the character if it is there.</summary>
    public bool Take(char expected)
    {
        if (!Is(expected))
            return false;
        Position++;
        return true;
    }

    /// <summary>The next character, both halves of it if there are two.</summary>
    public int Next()
    {
        int character = PeekAt(Text, Position);
        Position += character > 0xFFFF ? 2 : 1;
        return character;
    }

    public static int PeekAt(string text, int position)
    {
        char unit = text[position];
        return char.IsHighSurrogate(unit) && position + 1 < text.Length && char.IsLowSurrogate(text[position + 1])
            ? char.ConvertToUtf32(unit, text[position + 1])
            : unit;
    }

    public void SkipBlanks()
    {
        while (Is(' ') || Is('\t'))
            Position++;
    }

    /// <summary>Reads the number of a group or a count.</summary>
    /// <param name="number">The number; one with a sign is counted from <paramref name="groups"/>.</param>
    /// <param name="max">The greatest number that is no mistake.</param>
    /// <param name="groups">How many groups there are so far, or -1 where no sign can be.</param>
    /// <returns><see langword="false"/> when there is no number, and then nothing was read.</returns>
    public bool TryReadNumber(out int number, int max, int groups = -1)
    {
        number = 0;
        int start = Position;
        int sign = 0;
        if (groups >= 0)
        {
            if (Take('+'))
            {
                sign = 1;
                max -= groups;
            }
            else if (Take('-'))
            {
                sign = -1;
            }
        }

        if (!IsDigit)
        {
            Position = start;
            return false;
        }

        while (IsDigit)
        {
            number = number * 10 + (Text[Position++] - '0');
            if (number > max)
                throw new PatternException("The number is too large.");
        }

        if (sign == 0)
            return true;
        if (number == 0)
            throw new PatternException("A number with a sign cannot be zero.");
        if (sign > 0)
            number += groups;
        else if (number > groups)
            throw new PatternException("There is no such group.");
        else
            number = groups + 1 - number;
        return true;
    }

    /// <summary>The character of a <c>\c</c>.</summary>
    public int ReadControl()
    {
        if (AtEnd || Text[Position] is < ' ' or > '~')
            throw new PatternException(@"\c needs a printable ASCII character.");
        return char.ToUpperInvariant(Text[Position++]) ^ 0x40;
    }

    /// <summary>The character of a <c>\x</c>.</summary>
    public int ReadHex()
    {
        if (Take('{'))
        {
            SkipBlanks();
            return ReadBraced(16);
        }

        int value = AtEnd ? -1 : HexValue(Text[Position]);
        if (value < 0)
            throw new PatternException(@"\x needs a number.");
        Position++;
        int second = AtEnd ? -1 : HexValue(Text[Position]);
        if (second < 0)
            return value;
        Position++;
        return value * 16 + second;
    }

    /// <summary>The character of a <c>\o</c>.</summary>
    public int ReadOctal()
    {
        if (!Take('{'))
            throw new PatternException(@"\o needs braces.");
        SkipBlanks();
        return ReadBraced(8);
    }

    /// <summary>The rest of an octal number of up to three digits.</summary>
    public int ReadShortOctal(int value)
    {
        for (int i = 0; i < 2 && !AtEnd && Text[Position] is >= '0' and <= '7'; i++)
            value = value * 8 + (Text[Position++] - '0');
        return value <= 0xFF ? value : throw new PatternException("The octal number is too large.");
    }

    /// <summary>The number up to a closing brace, as the character it stands for.</summary>
    public int ReadBraced(int radix)
    {
        if (AtEnd || Is('}'))
            throw new PatternException("There is no number in the braces.");

        int value = 0;
        while (!AtEnd && HexValue(Text[Position]) is int digit and >= 0 && digit < radix)
        {
            Position++;
            value = value * radix + digit;
            if (value >= UnicodeData.CodePoints)
                throw new PatternException("There is no such character.");
        }

        SkipBlanks();
        if (!Take('}'))
            throw new PatternException("The number in the braces is not one.");
        if (value is >= 0xD800 and <= 0xDFFF)
            throw new PatternException("Half of a pair is no character.");
        return value;
    }

    private static int HexValue(char digit) => char.IsAsciiHexDigit(digit)
        ? char.IsAsciiDigit(digit) ? digit - '0' : (digit | 0x20) - 'a' + 10
        : -1;
}
