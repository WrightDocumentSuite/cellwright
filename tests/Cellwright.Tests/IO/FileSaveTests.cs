using Cellwright.Sanitization;
using Xunit;

namespace Cellwright.Tests.IO;

public sealed class FileSaveTests
{
    [Fact]
    public async Task SanitizedPathKeepsThePreviousFileOnCancellation()
    {
        DirectoryInfo directory = Directory.CreateTempSubdirectory("cellwright-sanitized-");
        string path = Path.Combine(directory.FullName, "book.xlsx");
        var book = Workbook.Create();
        book.Sheets.Add("Data")["A1"] = "new";
        CancellationToken token = TestContext.Current.CancellationToken;
        try
        {
            await File.WriteAllTextAsync(path, "old", token);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
                book.SaveSanitizedAsync(path, ContentCategories.Macros, new CancellationToken(true)).AsTask());
            Assert.Equal("old", await File.ReadAllTextAsync(path, token));
            await book.SaveSanitizedAsync(path, ContentCategories.Macros, token);
            Workbook result = await Workbook.LoadAsync(path, cancellationToken: token);
            Assert.Equal("new", result.Sheets[0]["A1"].GetText());
            Assert.Single(directory.GetFiles());
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Fact]
    public async Task CancellationJustBeforeCommitKeepsTheOriginalAndRemovesTheTemporaryFile()
    {
        DirectoryInfo directory = Directory.CreateTempSubdirectory("cellwright-save-");
        string path = Path.Combine(directory.FullName, "example.xlsx");
        using var cancel = CancellationTokenSource.CreateLinkedTokenSource(TestContext.Current.CancellationToken);
        try
        {
            await File.WriteAllTextAsync(path, "original", cancel.Token);
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => WorkbookFile.WriteAsync(path, stream =>
            {
                stream.WriteByte(42);
                cancel.Cancel();
                return ValueTask.CompletedTask;
            }, cancel.Token).AsTask());
            Assert.Equal("original", await File.ReadAllTextAsync(path, TestContext.Current.CancellationToken));
            Assert.Single(directory.GetFiles());
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task CancelledSaveKeepsThePreviousFile(bool csv)
    {
        DirectoryInfo directory = Directory.CreateTempSubdirectory("cellwright-save-");
        string path = Path.Combine(directory.FullName, csv ? "book.csv" : "book.xlsx");
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Data");
        ValueTask Save(CancellationToken token) => csv
            ? sheet.SaveCsvAsync(path, cancellationToken: token)
            : book.SaveAsync(path, cancellationToken: token);
        CancellationToken token = TestContext.Current.CancellationToken;
        try
        {
            sheet["A1"] = "original";
            await Save(token);
            byte[] original = await File.ReadAllBytesAsync(path, token);
            sheet["A1"] = "changed";
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Save(new CancellationToken(true)).AsTask());
            Assert.Equal(original, await File.ReadAllBytesAsync(path, token));
            await Save(token);
            Assert.NotEqual(original, await File.ReadAllBytesAsync(path, token));
            Assert.Single(directory.GetFiles());
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Fact]
    public async Task SerializationFailureDoesNotPublishAnIncompletePackage()
    {
        DirectoryInfo directory = Directory.CreateTempSubdirectory("cellwright-save-");
        string path = Path.Combine(directory.FullName, "book.xlsx");
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("Data");
        CancellationToken token = TestContext.Current.CancellationToken;
        try
        {
            sheet["A1"] = "Item";
            await book.SaveAsync(path, cancellationToken: token);
            byte[] original = await File.ReadAllBytesAsync(path, token);
            List<string> columns = ["Item"];
            sheet.Tables.Add(new ExcelTable { Name = "Sales", Range = RangeRef.Parse("A1:A2"), Columns = columns });
            columns.Clear();
            await Assert.ThrowsAsync<InvalidOperationException>(() => book.SaveAsync(path, cancellationToken: token).AsTask());
            Assert.Equal(original, await File.ReadAllBytesAsync(path, token));
            Assert.Single(directory.GetFiles());
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }
}
