// Review > Compare (and Doc.Compare): two versions of a document compared by Docxodus's own comparison
// (DocxCompare, the engine's front door: it compares the accepted text of each, as Word's Compare does), the
// differences as tracked changes in a new document. Loaded by dAHKxodus.cs (#load).
using Docxodus;

// Which changes the comparison shows, as Word's Compare dialog names them.
public sealed record CompareOptions(bool Moves = true, bool Formatting = true, bool CaseChanges = true, bool Tables = true,
    bool HeadersFooters = true);

public static class Compare {
    // The redlined document: what changed from original to revised, as insertions, deletions, moves and formatting
    // changes by author, dated now.
    public static byte[] Run(byte[] original, byte[] revised, string author, CompareOptions options) {
        var settings = new DocxDiffSettings {
            AuthorForRevisions = author,
            Deterministic = false,
            DetectMoves = options.Moves,
            TrackBlockFormatChanges = options.Formatting,
            TrackNumberingChanges = options.Formatting,
            CaseInsensitive = !options.CaseChanges,
            TrackCellInsertionsAndDeletions = options.Tables,
            CompareHeadersFooters = options.HeadersFooters,
        };
        return DocxCompare.Compare(new WmlDocument("original.docx", original), new WmlDocument("revised.docx", revised), settings)
            .DocumentByteArray;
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
