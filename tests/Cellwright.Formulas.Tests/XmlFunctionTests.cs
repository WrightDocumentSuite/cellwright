using System.Diagnostics;
using Xunit;

namespace Cellwright.Formulas.Tests;

/// <summary>
/// What <c>FILTERXML</c> does besides finding things, which the recorded answers in
/// <see cref="ExcelAccuracyTests"/> are about: it spills, it loads nothing and it can be stopped.
/// </summary>
public sealed class XmlFunctionTests
{
    [Fact]
    public void WhatIsFoundSpillsDown()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = "a,5,2.5%";
        sheet.Cell("B1").SetFormula("FILTERXML(\"<t><s>\"&SUBSTITUTE(A1,\",\",\"</s><s>\")&\"</s></t>\",\"//s\")");
        book.Calculate();
        Assert.Equal("a", sheet["B1"].GetText());
        Assert.Equal(5, sheet["B2"].GetNumber());
        Assert.Equal(0.025, sheet["B3"].GetNumber());
    }

    /// <summary>Entities that multiply and files to fetch both need a document type, and none is read.</summary>
    [Theory]
    [InlineData("<!DOCTYPE a [<!ENTITY e \"\"x\"\"><!ENTITY f \"\"&e;&e;&e;\"\">]><a>&f;</a>")]
    [InlineData("<!DOCTYPE a SYSTEM \"\"http://localhost:9/a.dtd\"\"><a>5</a>")]
    [InlineData("<!DOCTYPE a [<!ENTITY e SYSTEM \"\"file:///c:/windows/win.ini\"\">]><a>&e;</a>")]
    public void ADocumentTypeIsRefused(string xml)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula($"FILTERXML(\"{xml}\",\"/a\")");
        book.Calculate();
        Assert.Equal("#VALUE!", sheet["A1"].ToString());
    }

    /// <summary>
    /// Three conditions inside each other over some thousand elements are more steps than anyone waits
    /// for. The cancellation has to reach into the XPath.
    /// </summary>
    [Fact]
    public void ASearchWithoutEndCanBeCancelled()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet["A1"] = "<a>" + string.Concat(Enumerable.Repeat("<b/>", 8_000)) + "</a>";
        sheet.Cell("B1").SetFormula("FILTERXML(A1,\"//b[count(preceding::b[count(following::b[count(preceding::b)>5])>5])>1]\")");
        using var stop = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));
        var watch = Stopwatch.StartNew();
        Assert.ThrowsAny<OperationCanceledException>(() => book.Calculate(new CalculateOptions { CancellationToken = stop.Token }));
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(20), $"It took {watch.Elapsed}.");
    }

    [Theory]
    [InlineData("//a//a//a", 1_498)]
    [InlineData("//a[.=5]", 1_500)]
    public void DeepNestingIsNoTrouble(string path, int count)
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula($"ROWS(FILTERXML(REPT(\"<a>\",1500)&\"5\"&REPT(\"</a>\",1500),\"{path}\"))");
        book.Calculate();
        Assert.Equal(count, sheet["A1"].GetNumber());
    }

    /// <summary>There is no network to ask, which is what Excel says without one as well.</summary>
    [Fact]
    public void AWebServiceDoesNotAnswer()
    {
        var book = Workbook.Create();
        Worksheet sheet = book.Sheets.Add("S");
        sheet.Cell("A1").SetFormula("WEBSERVICE(\"http://localhost:9/\")");
        sheet.Cell("A2").SetFormula("WEBSERVICE(NA())");
        book.Calculate();
        Assert.Equal("#VALUE!", sheet["A1"].ToString());
        Assert.Equal("#N/A", sheet["A2"].ToString());
    }
}
