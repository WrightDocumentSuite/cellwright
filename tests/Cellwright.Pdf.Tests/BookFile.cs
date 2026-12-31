using System.IO.Compression;
using System.Text.RegularExpressions;
using Xunit;

namespace Cellwright.Pdf.Tests;

/// <summary>Workbooks with something in their files that Cellwright itself does not write.</summary>
internal static class BookFile
{
    /// <summary>The workbook set in another standard font, the one its columns and rows are measured by.</summary>
    internal static Task<Workbook> WithStandardFont(Workbook book, string name, double size) => Edited(
        book, "xl/styles.xml", text => Once(
            Once(text, "<name val=\"Calibri\"\\s*/>", $"<name val=\"{name}\"/>"), "<sz val=\"11\"\\s*/>", $"<sz val=\"{size}\"/>"));

    /// <summary>The workbook with one part of its file changed.</summary>
    internal static async Task<Workbook> Edited(Workbook book, string part, Func<string, string> edit)
    {
        CancellationToken cancel = TestContext.Current.CancellationToken;
        using var stream = new MemoryStream();
        await book.SaveAsync(stream, new SaveOptions { LeaveOpen = true }, cancel);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry entry = zip.GetEntry(part)!;
            string text;
            using (var reader = new StreamReader(entry.Open()))
                text = edit(await reader.ReadToEndAsync(cancel));

            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(part).Open());
            await writer.WriteAsync(text);
        }

        stream.Position = 0;
        return await Workbook.LoadAsync(stream, new LoadOptions(), cancel);
    }

    /// <summary>The text with the first match replaced; there has to be one.</summary>
    internal static string Once(string text, string pattern, string replacement)
    {
        Assert.Matches(pattern, text);
        return new Regex(pattern).Replace(text, replacement, 1);
    }
}
