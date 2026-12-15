namespace Cellwright.Formulas.Engine;

/// <summary>
/// Topological ordering of formulas with cycle detection. Cycles are found as strongly
/// connected components, so every cell of a circular reference is reported however the
/// traversal happened to enter it. The traversal keeps its own stack: a chain of a hundred
/// thousand dependent formulas costs heap memory rather than call frames.
/// </summary>
internal static class CalculationOrder
{
    private const int Unvisited = -1;

    /// <summary>
    /// Returns the evaluation order, dependencies first, and the set of cells caught in a
    /// circular reference: the members of every component with more than one formula, and
    /// every formula that reads itself.
    /// </summary>
    public static (int[] Order, HashSet<int> Circular) Build(IReadOnlyList<FormulaEntry> entries)
    {
        int count = entries.Count;
        var order = new List<int>(count);
        var circular = new HashSet<int>();

        // Tarjan's algorithm: 'discovered' numbers the nodes in visiting order and 'low' is
        // the earliest node of the open path each one can reach back to.
        int[] discovered = new int[count];
        int[] low = new int[count];
        bool[] open = new bool[count];
        Array.Fill(discovered, Unvisited);

        var path = new Stack<int>();
        var nodes = new List<int>();
        var cursors = new List<int>();
        int next = 0;

        for (int root = 0; root < count; root++)
        {
            if (discovered[root] != Unvisited)
                continue;

            Enter(root);
            while (nodes.Count > 0)
            {
                int node = nodes[^1];
                List<int> precedents = entries[node].Precedents;
                int cursor = cursors[^1];

                if (cursor < precedents.Count)
                {
                    cursors[^1] = cursor + 1;
                    int precedent = precedents[cursor];
                    if (discovered[precedent] == Unvisited)
                        Enter(precedent);
                    else if (open[precedent])
                        low[node] = Math.Min(low[node], discovered[precedent]);

                    continue;
                }

                nodes.RemoveAt(nodes.Count - 1);
                cursors.RemoveAt(cursors.Count - 1);
                if (nodes.Count > 0)
                    low[nodes[^1]] = Math.Min(low[nodes[^1]], low[node]);

                if (low[node] == discovered[node])
                    Close(node, entries, path, open, order, circular);
            }
        }

        return ([.. order], circular);

        void Enter(int node)
        {
            discovered[node] = low[node] = next++;
            open[node] = true;
            path.Push(node);
            nodes.Add(node);
            cursors.Add(0);
        }
    }

    /// <summary>
    /// Takes one finished component off the open path. A component is finished only after
    /// everything it reads, so appending it here keeps the order dependencies-first.
    /// </summary>
    private static void Close(
        int root, IReadOnlyList<FormulaEntry> entries, Stack<int> path, bool[] open,
        List<int> order, HashSet<int> circular)
    {
        int first = order.Count;
        int member;
        do
        {
            member = path.Pop();
            open[member] = false;
            order.Add(member);
        }
        while (member != root);

        if (order.Count - first > 1)
        {
            for (int i = first; i < order.Count; i++)
                circular.Add(order[i]);
        }
        else if (entries[root].Precedents.Contains(root))
        {
            circular.Add(root);
        }
    }
}
