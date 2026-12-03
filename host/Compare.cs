// Review > Compare (and Doc.Compare): two versions of a document compared by Docxodus's own comparison
// (DocxCompare, the engine's front door: it compares the accepted text of each, as Word's Compare does), the
// differences as tracked changes in a new document. Loaded by dAHKxodus.cs (#load).
using Docxodus;

// Which changes the comparison shows, as Word's Compare dialog names them.
public sealed record CompareOptions(bool Moves = true, bool Formatting = true, bool CaseChanges = true, bool Tables = true,
    bool HeadersFooters = true);

// What a comparison found, counted as Word's Reviewing Pane counts them: a move once (its two ends are one change).
public sealed record CompareCounts(int Insertions, int Deletions, int Moves, int Formatting) {
    public int Total => Insertions + Deletions + Moves + Formatting;
}

public static class Compare {
    // The redlined document: what changed from original to revised, as insertions, deletions, moves and formatting
    // changes by author, dated now; and how many of each. One comparison serves both (DocxDiff.CreateComparison),
    // with the inputs' own tracked changes accepted first, as DocxCompare (and Word's Compare) does.
    public static (byte[] Result, CompareCounts Counts) Run(byte[] original, byte[] revised, string author, CompareOptions options) {
        var settings = new DocxDiffSettings {
            AuthorForRevisions = author,
            Deterministic = false,
            PreAcceptInputRevisions = true,
            DetectMoves = options.Moves,
            TrackBlockFormatChanges = options.Formatting,
            TrackNumberingChanges = options.Formatting,
            CaseInsensitive = !options.CaseChanges,
            TrackCellInsertionsAndDeletions = options.Tables,
            CompareHeadersFooters = options.HeadersFooters,
        };
        var comparison = DocxDiff.CreateComparison(new WmlDocument("original.docx", original), new WmlDocument("revised.docx", revised), settings);
        var revisions = comparison.GetRevisions();
        int Count(DocxDiffRevisionType type) => revisions.Count(r => r.Type == type);
        var counts = new CompareCounts(Count(DocxDiffRevisionType.Inserted), Count(DocxDiffRevisionType.Deleted),
            revisions.Where(r => r.Type == DocxDiffRevisionType.Moved).Select(r => r.MoveGroupId).Distinct().Count(),
            Count(DocxDiffRevisionType.FormatChanged));
        return (comparison.ToRedline().DocumentByteArray, counts);
    }

    // A file to compare, as a .docx: an older format converted (host\Import.cs), a template as a document. Throws
    // IOException-family errors as File.ReadAllBytes does, and Import.ImportException.
    public static byte[] Read(string path) {
        var bytes = File.ReadAllBytes(path);
        if (Import.Handles(path)) bytes = Import.ToDocx(bytes);
        else if (Templates.IsTemplate(path)) bytes = Templates.ToDocument(bytes);
        return bytes;
    }
}
