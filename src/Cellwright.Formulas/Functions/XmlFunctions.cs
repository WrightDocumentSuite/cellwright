using System.Xml;
using System.Xml.XPath;
using System.Xml.Xsl;

namespace Cellwright.Formulas.Functions;

/// <summary><c>FILTERXML</c>, which looks for an XPath in an XML text.</summary>
internal static class XmlFunctions
{
    public static void Register(FunctionRegistryBuilder builder) => builder.Add("FILTERXML", 2, 2, FilterXml);

    /// <summary>
    /// <c>FILTERXML(xml, xpath)</c>: what the elements and attributes found hold, one below the
    /// other. An XPath that finds nothing or gives anything but nodes is <c>#VALUE!</c>, and so is
    /// an XML text with a document type.
    /// </summary>
    private static FormulaValue FilterXml(EvalContext context, ReadOnlySpan<FormulaValue> args)
    {
        string xml = Args.Text(context, args[0]);
        string path = Args.Text(context, args[1]);
        var values = new List<CellValue>();
        try
        {
            XmlTree tree = XmlTree.Parse(xml, context.CancellationToken);
            if (tree.Namespaces is { } namespaces &&
                tree.CreateNavigator().Evaluate(path, new Names(namespaces, tree.DefaultNamespace)) is XPathNodeIterator nodes)
            {
                foreach (XPathNavigator node in nodes)
                    values.Add(ValueOf(XmlTree.ContentOf(node), context.DateSystem));
            }
        }
        catch (Exception refused) when (refused is XmlException or XPathException or ArgumentException)
        {
            return FormulaValue.Error(ExcelError.Value);
        }

        return values.Count switch
        {
            0 => FormulaValue.Error(ExcelError.Value),
            1 => FormulaValue.Scalar(values[0]),
            _ => FormulaValue.Array(new ArrayValue(values.Count, 1, [.. values])),
        };
    }

    /// <summary>
    /// The value of a text as if it had been typed into a cell: a number or a logical value where it
    /// stands for one. An empty one is an error.
    /// </summary>
    private static CellValue ValueOf(string content, ExcelDateSystem dateSystem)
    {
        string text = content.ReplaceLineEndings("\n");
        if (text.Length == 0)
            return CellValue.Error(ExcelError.Value);
        if (Coercion.ParseNumber(text, dateSystem) is { IsNumber: true } number)
            return number;
        return Coercion.ToBoolean(CellValue.Text(text)) is { IsBoolean: true } logical ? logical : CellValue.Text(text);
    }

    /// <summary>
    /// What the prefixes in an XPath stand for: all that the document declares. A name without one is
    /// in the namespace of the outermost element, although XPath by itself has it in none.
    /// </summary>
    private sealed class Names(Dictionary<string, string> namespaces, string defaultNamespace) : XsltContext
    {
        public override bool Whitespace => true;

        public override string DefaultNamespace => defaultNamespace;

        public override string LookupNamespace(string prefix) =>
            prefix.Length == 0 ? defaultNamespace
            : namespaces.TryGetValue(prefix, out string? name) ? name
            : throw new XPathException($"The prefix '{prefix}' is not declared.");

        // There are no functions but those of XPath, and no variables. An XPath with any is refused.
        public override IXsltContextFunction ResolveFunction(string prefix, string name, XPathResultType[] argTypes) => null!;

        public override IXsltContextVariable ResolveVariable(string prefix, string name) =>
            throw new XPathException($"The variable '{name}' is not declared.");

        public override int CompareDocument(string baseUri, string nextbaseUri) => 0;

        public override bool PreserveWhitespace(XPathNavigator node) => true;
    }
}
