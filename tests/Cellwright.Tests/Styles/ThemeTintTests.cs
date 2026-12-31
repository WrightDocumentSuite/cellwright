using Cellwright.Styles;
using Xunit;

namespace Cellwright.Tests.Styles;

/// <summary>
/// The lighter and darker shades of the theme that Excel offers in its colour menu, for the Office theme of
/// 2007. The colours are the ones Excel shows, to the last step of each channel, and the tints are the
/// numbers it stores for them.
/// </summary>
public sealed class ThemeTintTests
{
    private const double T80 = 0.79998168889431442, T60 = 0.59999389629810485, T40 = 0.39997558519241921;
    private const double D25 = -0.249977111117893, D50 = -0.499984740745262;

    [Theory]
    [InlineData(4, "DCE6F1", "B8CCE4", "95B3D7", "366092", "244062")]
    [InlineData(5, "F2DCDB", "E6B8B7", "DA9694", "963634", "632523")]
    [InlineData(6, "EBF1DE", "D8E4BC", "C4D79B", "76933C", "4F6228")]
    [InlineData(7, "E4DFEC", "CCC0DA", "B1A0C7", "60497A", "403151")]
    [InlineData(8, "DAEEF3", "B7DEE8", "92CDDC", "31869B", "215967")]
    [InlineData(9, "FDE9D9", "FCD5B4", "FABF8F", "E26B0A", "974706")]
    [InlineData(3, "C5D9F1", "8DB4E2", "538DD5", "16365C", "0F243E")]
    public void TheShadesOfAnAccentAreThoseOfExcel(int slot, params string[] shades) =>
        Assert.Equal(shades, new[] { T80, T60, T40, D25, D50 }.Select(tint => Shown(slot, tint)));

    [Theory]
    [InlineData(0, -4.9989318521683403E-2, "F2F2F2")]
    [InlineData(0, -0.14999847407452621, "D9D9D9")]
    [InlineData(0, D25, "BFBFBF")]
    [InlineData(0, -0.34998626667073579, "A6A6A6")]
    [InlineData(0, D50, "808080")]
    [InlineData(1, 0.499984740745262, "808080")]
    [InlineData(1, 0.34998626667073579, "595959")]
    [InlineData(1, 0.249977111117893, "404040")]
    [InlineData(1, 0.14999847407452621, "262626")]
    [InlineData(1, 4.9989318521683403E-2, "0D0D0D")]
    [InlineData(2, -9.9978637043366805E-2, "DDD9C4")]
    [InlineData(2, D25, "C4BD97")]
    [InlineData(2, D50, "948A54")]
    [InlineData(2, -0.749992370372631, "494529")]
    [InlineData(2, -0.89999084444715716, "1D1B10")]
    [InlineData(4, 0, "4F81BD")]
    [InlineData(4, 1, "FFFFFF")]
    [InlineData(4, -1, "000000")]
    public void TheShadesOfTheTextAndTheBackgroundAreThoseOfExcel(int slot, double tint, string shade) =>
        Assert.Equal(shade, Shown(slot, tint));

    private static string Shown(int slot, double tint) =>
        WorkbookTheme.Office.Resolve(ExcelColor.FromTheme(slot, tint)).ToHex()[2..];
}
