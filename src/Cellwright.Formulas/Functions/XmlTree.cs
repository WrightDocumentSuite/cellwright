using System.Text;
using System.Xml;
using System.Xml.XPath;

namespace Cellwright.Formulas.Functions;

/// <summary>
/// An XML text taken apart for <c>FILTERXML</c>. The nodes lie in the order of the document, the
/// attributes of an element right behind it, which tells the order of two nodes and whether one
/// is within the other at once. Over an <see cref="XmlDocument"/> a harmless <c>//a//a</c> takes
/// minutes when the elements are nested deep enough, and nothing can stop it. Here every step of the
/// way asks whether the calculation was cancelled.
/// </summary>
internal sealed class XmlTree
{
    private const string Reserved = "http://www.w3.org/XML/1998/namespace";
    private const string Declarations = "http://www.w3.org/2000/xmlns/";

    /// <summary>The text comes out of cells, so it may define nothing and load nothing.</summary>
    private static readonly XmlReaderSettings Settings = new() { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };

    /// <param name="Type">What the node is.</param>
    /// <param name="Name">The name with its prefix.</param>
    /// <param name="Prefix">The prefix.</param>
    /// <param name="Namespace">The namespace.</param>
    /// <param name="Parent">The node this one is in.</param>
    /// <param name="Previous">The one before it in the same parent, or −1.</param>
    /// <param name="Value">The text of a node that is not made of the characters of the document.</param>
    private sealed record Node(XPathNodeType Type, string Name, string Prefix, string Namespace, int Parent, int Previous, string? Value)
    {
        /// <summary>The next one in the same parent, or −1.</summary>
        public int Next { get; set; } = -1;

        /// <summary>The last node within this one, or the node itself.</summary>
        public int End { get; set; }

        /// <summary>Where its characters begin and end among those of the document.</summary>
        public Range Characters { get; set; }

        /// <summary>What Excel takes for the content of an element.</summary>
        public string Content { get; set; } = "";
    }

    private readonly List<Node> _nodes = [];
    private readonly StringBuilder _characters = new();
    private readonly CancellationToken _cancellation;
    private string _text = "";
    private int _steps;

    private XmlTree(CancellationToken cancellation) => _cancellation = cancellation;

    /// <summary>
    /// The namespaces of all prefixes declared anywhere in the document, or nothing where a prefix
    /// has two of them. Excel finds nothing at all in such a document.
    /// </summary>
    public Dictionary<string, string>? Namespaces { get; private set; } = new(StringComparer.Ordinal) { ["xml"] = Reserved };

    /// <summary>The namespace the outermost element declares for names without a prefix.</summary>
    public string DefaultNamespace { get; private set; } = "";

    /// <exception cref="XmlException">The text is no well-formed XML or has a document type.</exception>
    public static XmlTree Parse(string xml, CancellationToken cancellation)
    {
        var tree = new XmlTree(cancellation);
        using var reader = XmlReader.Create(new StringReader(xml), Settings);
        tree.Read(reader);
        return tree;
    }

    public XPathNavigator CreateNavigator() => new Navigator(this, 0);

    /// <summary>What Excel takes for the content of a node an XPath has found. Only elements and attributes have one.</summary>
    public static string ContentOf(XPathNavigator found) => ((Navigator)found).Content;

    private void Read(XmlReader reader)
    {
        // For each element still open its last child so far and the pieces of its own text.
        var open = new Stack<(int Node, int LastChild, StringBuilder Content)>();
        _nodes.Add(new Node(XPathNodeType.Root, "", "", "", -1, -1, null));
        open.Push((0, -1, new StringBuilder()));
        while (reader.Read())
        {
            _cancellation.ThrowIfCancellationRequested();
            switch (reader.NodeType)
            {
                case XmlNodeType.Element:
                    bool isEmpty = reader.IsEmptyElement;
                    int element = Append(open, XPathNodeType.Element, reader, null);
                    _nodes[element].Characters = _characters.Length..;
                    ReadAttributes(reader, element);
                    open.Push((element, -1, new StringBuilder()));
                    if (isEmpty)
                        Close(open);
                    break;

                case XmlNodeType.EndElement:
                    Close(open);
                    break;

                // Every piece loses the blanks around it on its own, unless it is written so as to keep them.
                case XmlNodeType.Text:
                    ReadText(open, reader.Value, reader.XmlSpace == XmlSpace.Preserve ? reader.Value : Trim(reader.Value));
                    break;

                case XmlNodeType.CDATA or XmlNodeType.SignificantWhitespace:
                    ReadText(open, reader.Value, reader.Value);
                    break;

                // Between two elements blanks are no node, but among the characters of what is around them.
                case XmlNodeType.Whitespace:
                    _characters.Append(reader.Value);
                    break;

                case XmlNodeType.Comment:
                    Append(open, XPathNodeType.Comment, reader, reader.Value);
                    break;

                case XmlNodeType.ProcessingInstruction:
                    Append(open, XPathNodeType.ProcessingInstruction, reader, reader.Value);
                    break;
            }
        }

        Close(open);
        _text = _characters.ToString();
    }

    private void ReadText(Stack<(int Node, int LastChild, StringBuilder Content)> open, string characters, string content)
    {
        (_, int last, StringBuilder own) = open.Peek();
        own.Append(content);
        if (last < 0 || _nodes[last].Type != XPathNodeType.Text)
        {
            last = Append(open, XPathNodeType.Text, null, null);
            _nodes[last].Characters = _characters.Length..;
        }

        _characters.Append(characters);
        _nodes[last].Characters = _nodes[last].Characters.Start.._characters.Length;
    }

    /// <summary>Adds a node behind the last one of the element that is open.</summary>
    private int Append(Stack<(int Node, int LastChild, StringBuilder Content)> open, XPathNodeType type, XmlReader? reader, string? value)
    {
        (int parent, int last, StringBuilder content) = open.Pop();
        int added = _nodes.Count;
        if (last >= 0)
            _nodes[last].Next = added;
        _nodes.Add(new Node(type, reader?.Name ?? "", reader?.Prefix ?? "", reader?.NamespaceURI ?? "", parent, last, value) { End = added });
        open.Push((parent, added, content));
        return added;
    }

    private void Close(Stack<(int Node, int LastChild, StringBuilder Content)> open)
    {
        (int closed, _, StringBuilder content) = open.Pop();
        Node node = _nodes[closed];
        node.End = _nodes.Count - 1;
        node.Characters = node.Characters.Start.._characters.Length;
        node.Content = content.ToString();
    }

    private void ReadAttributes(XmlReader reader, int element)
    {
        while (reader.MoveToNextAttribute())
        {
            if (reader.NamespaceURI == Declarations)
            {
                string prefix = reader.Prefix.Length == 0 ? "" : reader.LocalName;
                if (Namespaces is not null && !Namespaces.TryAdd(prefix, reader.Value) && Namespaces[prefix] != reader.Value)
                    Namespaces = null;
                if (prefix.Length == 0 && _nodes[element].Parent == 0)
                    DefaultNamespace = reader.Value;
                continue;
            }

            int added = _nodes.Count;
            _nodes.Add(new Node(XPathNodeType.Attribute, reader.Name, reader.Prefix, reader.NamespaceURI, element, -1, reader.Value)
            {
                End = added,
                Content = Trim(reader.Value),
            });
        }

        _nodes[element].End = _nodes.Count - 1;
        reader.MoveToElement();
    }

    private static string Trim(string text) => text.Trim(' ', '\t', '\r', '\n');

    /// <summary>A place in the tree for the XPath of .NET. Of the axes only that of the namespaces is left empty.</summary>
    private sealed class Navigator(XmlTree tree, int at) : XPathNavigator
    {
        private readonly XmlTree _tree = tree;
        private int _at = at;

        private Node Here => _tree._nodes[_at];

        public string Content => Here.Content;

        public override XPathNodeType NodeType => Here.Type;

        public override string Name => Here.Name;

        public override string Prefix => Here.Prefix;

        public override string LocalName => Here.Prefix.Length == 0 ? Here.Name : Here.Name[(Here.Prefix.Length + 1)..];

        /// <summary>
        /// The namespace of the node. An XPath is asked about elements and attributes alike what a name
        /// without a prefix means, although for attributes it always means none. So those have to
        /// be where the names lead.
        /// </summary>
        public override string NamespaceURI =>
            Here is { Type: XPathNodeType.Attribute, Prefix: "" } ? _tree.DefaultNamespace : Here.Namespace;

        public override string Value => Here.Value ?? _tree._text[Here.Characters];

        public override string BaseURI => "";

        public override bool IsEmptyElement => Here.Type == XPathNodeType.Element && FirstChild < 0;

        public override XmlNameTable NameTable { get; } = new NameTable();

        public override XPathNavigator Clone() => new Navigator(_tree, _at);

        public override bool MoveTo(XPathNavigator other)
        {
            if (other is not Navigator navigator || navigator._tree != _tree)
                return false;
            _at = navigator._at;
            return true;
        }

        public override bool IsSamePosition(XPathNavigator other) =>
            other is Navigator navigator && navigator._tree == _tree && navigator._at == _at;

        public override XmlNodeOrder ComparePosition(XPathNavigator? nav)
        {
            if (nav is not Navigator other || other._tree != _tree)
                return XmlNodeOrder.Unknown;
            return _at < other._at ? XmlNodeOrder.Before : _at > other._at ? XmlNodeOrder.After : XmlNodeOrder.Same;
        }

        public override bool IsDescendant(XPathNavigator? nav) =>
            nav is Navigator other && other._tree == _tree && other._at > _at && other._at <= Here.End;

        private int FirstChild
        {
            get
            {
                int child = _at + 1;
                while (child <= Here.End && _tree._nodes[child] is { Type: XPathNodeType.Attribute } attribute && attribute.Parent == _at)
                    child++;
                return child <= Here.End ? child : -1;
            }
        }

        public override bool MoveToFirstChild() => Go(Here.Type is XPathNodeType.Root or XPathNodeType.Element ? FirstChild : -1);

        public override bool MoveToNext() => Go(Here.Next);

        public override bool MoveToPrevious() => Go(Here.Previous);

        public override bool MoveToParent() => Go(Here.Parent);

        public override bool MoveToFirstAttribute() => Go(Here.Type == XPathNodeType.Element ? AttributeAt(_at + 1, _at) : -1);

        public override bool MoveToNextAttribute() => Go(Here.Type == XPathNodeType.Attribute ? AttributeAt(_at + 1, Here.Parent) : -1);

        public override bool MoveToFirstNamespace(XPathNamespaceScope namespaceScope) => false;

        public override bool MoveToNextNamespace(XPathNamespaceScope namespaceScope) => false;

        public override bool MoveToId(string id) => false;

        private int AttributeAt(int index, int element) =>
            index < _tree._nodes.Count && _tree._nodes[index] is { Type: XPathNodeType.Attribute } attribute && attribute.Parent == element
                ? index : -1;

        private bool Go(int index)
        {
            const int BetweenChecks = 1024;
            if (++_tree._steps % BetweenChecks == 0)
                _tree._cancellation.ThrowIfCancellationRequested();
            if (index < 0)
                return false;
            _at = index;
            return true;
        }
    }
}
