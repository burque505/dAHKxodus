// Opening older formats: the file becomes .docx bytes here, in the host, and the page opens those as it opens any
// .docx. The window then holds a new document named like the file with .docx, which Save puts beside the old file
// (dAHKxodus writes .docx, never the old format: the old file stays as it was).
//   .doc  Word 97-2003: DocSharp's converter (lib\docsharp, built by build-docsharp.ps1 from the fork commit in
//         docsharp.lock), then Docxodus's pass that puts elements in the order the standard gives
//   .rtf  Rich Text Format: AhkWord's RTF to .docx writer (host\RtfDocx.cs, the same file as AhkWord's rte_rtfdocx.cs:
//         a change to one is made to the other), then the same pass
//   .odt  OpenDocument text: Reglet's ODT reader and DOCX writer (lib\reglet, built by build-reglet.ps1 from the fork
//         commit in reglet.lock)
// A .doc or RTF file the converter above can't read is tried once more with Reglet's reader for it (they keep less of
// the layout: pictures, text boxes, header variants), so it opens with its text rather than not at all.
// What the file is comes from its first bytes, not its name: a ".doc" is often really an RTF file (WordPad and many
// programs saved RTF under .doc) or a .docx renamed.
// An extension's converter for the file's kind (MainForm.AddImporter, host\Extensions.cs) is tried first; when it gives
// nothing, the converters above do as they would without it.
using System.IO.Compression;
using System.Xml.Linq;
using Docxodus;
using DocumentFormat.OpenXml.Packaging;

public static class Import {
    // The extensions File > Open, dropping and Recent take besides Word's own (.docx, .docm, .dotx, .dotm).
    public static readonly string[] Extensions = [".doc", ".rtf", ".odt"];

    public static bool Handles(string path) => Extensions.Contains(Path.GetExtension(path).ToLowerInvariant());

    public enum Kind { Doc, Docx, Rtf, Odt, Unknown }

    public static Kind KindOf(byte[] bytes) {
        if (bytes.Length >= 8 && bytes[0] == 0xD0 && bytes[1] == 0xCF && bytes[2] == 0x11 && bytes[3] == 0xE0
            && bytes[4] == 0xA1 && bytes[5] == 0xB1 && bytes[6] == 0x1A && bytes[7] == 0xE1) return Kind.Doc;
        if (bytes.Length >= 4 && bytes[0] == (byte)'P' && bytes[1] == (byte)'K' && bytes[2] == 3 && bytes[3] == 4) return IsOdt(bytes) ? Kind.Odt : Kind.Docx;
        if (bytes.Length >= 5 && System.Text.Encoding.ASCII.GetString(bytes, 0, 5) == @"{\rtf") return Kind.Rtf;
        return Kind.Unknown;
    }

    /// Why a file couldn't be opened, in words for the user (a Lang key and its argument).
    public sealed class ImportException(string key, string detail = "") : Exception(key) {
        public string Key { get; } = key;
        public string Detail { get; } = detail;
    }

    /// The file's content as .docx bytes. Throws ImportException when it can't be converted.
    public static byte[] ToDocx(byte[] bytes) {
        var kind = KindOf(bytes);
        if (kind is not (Kind.Docx or Kind.Unknown) && ByExtension(kind, bytes) is { } converted) return Order(converted);
        switch (kind) {
            case Kind.Docx: return bytes;    // (a .docx under another name)
            case Kind.Doc: return Order(FromDoc(bytes));
            case Kind.Rtf: return Order(FromRtf(bytes));
            case Kind.Odt: return FromOdt(bytes);
            default: throw new ImportException("import.unknown");
        }
    }

    // The converters extensions added (MainForm.AddImporter), in the order added; read from any thread.
    static volatile ExtensionImporter[] importers = [];

    /// Adds an extension's converter, or replaces the one with its name (MainForm.AddImporter).
    internal static void AddImporter(ExtensionImporter importer) {
        lock (typeof(Import)) importers = [.. importers.Where(i => i.Name != importer.Name), importer];
    }

    // The first extension's converter for the kind that gives a .docx; null when none does (each failure logged).
    static byte[]? ByExtension(Kind kind, byte[] bytes) {
        foreach (var importer in importers.Where(i => i.Kinds.Contains(kind))) {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            try {
                if (importer.Convert(bytes) is { } docx && KindOf(docx) == Kind.Docx) {
                    MainForm.Log($"import: converted by {importer.Name} ({docx.Length:N0} bytes, {clock.ElapsedMilliseconds} ms)");
                    return docx;
                }
                MainForm.Log($"import: {importer.Name} gave no .docx ({clock.ElapsedMilliseconds} ms); dAHKxodus's own converters instead");
            } catch (Exception ex) {
                MainForm.Log($"import: {importer.Name} failed ({ex.GetType().Name}: {ex.Message}); dAHKxodus's own converters instead");
            }
        }
        return null;
    }

    // An OpenDocument text (or text template) package: its mimetype entry says so (ODF puts it first, unpacked).
    static bool IsOdt(byte[] bytes) {
        try {
            using var zip = new ZipArchive(new MemoryStream(bytes, writable: false), ZipArchiveMode.Read);
            if (zip.GetEntry("mimetype") is not { } entry || entry.Length > 200) return false;
            using var reader = new StreamReader(entry.Open());
            return reader.ReadToEnd().Trim().StartsWith("application/vnd.oasis.opendocument.text", StringComparison.Ordinal);
        } catch (InvalidDataException) {
            return false;
        }
    }

    static byte[] FromOdt(byte[] bytes) {
        try {
            // (an encrypted package needs its password, which dAHKxodus doesn't ask for)
            using (var zip = new ZipArchive(new MemoryStream(bytes, writable: false), ZipArchiveMode.Read))
                if (zip.GetEntry("META-INF/manifest.xml") is { } manifest) {
                    using var reader = new StreamReader(manifest.Open());
                    if (reader.ReadToEnd().Contains("encryption-data", StringComparison.Ordinal)) throw new ImportException("import.encrypted");
                }
            return WithReglet(new Reglet.OdtDocumentReader(), bytes);
        } catch (ImportException) {
            throw;
        } catch (Exception ex) {
            throw new ImportException("import.failed", ex.Message);
        }
    }

    // A file read by one of Reglet's readers, written as .docx by Reglet's DOCX writer.
    static byte[] WithReglet(Reglet.IDocumentReader reader, byte[] bytes) {
        var read = reader.Read(new MemoryStream(bytes, writable: false));
        using var output = new MemoryStream();
        new Reglet.DocxDocumentWriter().WriteAsync(read.Document, output).GetAwaiter().GetResult();
        return output.ToArray();
    }

    // The fallback: the file through Reglet's reader for it, or, when that fails too, the first converter's failure.
    static byte[] Fallback(Reglet.IDocumentReader reader, byte[] bytes, Exception first) {
        try {
            var docx = WithReglet(reader, bytes);
            MainForm.Log($"import: {first.GetType().Name} ({first.Message}); converted by Reglet instead");
            return docx;
        } catch (Exception) {
            throw new ImportException("import.failed", first.Message);
        }
    }

    static byte[] FromDoc(byte[] bytes) {
        try {
            using var input = new MemoryStream(bytes, writable: false);
            using var reader = new DocSharp.Binary.StructuredStorage.Reader.StructuredStorageReader(input);
            var doc = new DocSharp.Binary.DocFileFormat.WordDocument(reader);
            // (DocSharp doesn't decrypt: an encrypted file's text would come out as noise)
            if (doc.FIB.fEncrypted) throw new ImportException("import.encrypted");
            using var output = new MemoryStream();
            using (var docx = DocSharp.Binary.OpenXmlLib.WordprocessingML.WordprocessingDocument.Create(output, DocSharp.Binary.OpenXmlLib.WordprocessingDocumentType.Document))
                DocSharp.Binary.WordprocessingMLMapping.Converter.Convert(doc, docx);
            return output.ToArray();
        } catch (ImportException) {
            throw;
        } catch (DocSharp.Binary.DocFileFormat.ByteParseException ex) when (ex.Message.Contains("Word 95")) {
            throw new ImportException("import.tooOld");
        } catch (Exception ex) {
            return Fallback(new Reglet.DocDocumentReader(), bytes, ex);
        }
    }

    static byte[] FromRtf(byte[] bytes) {
        try {
            // RTF is 7-bit text with \'hh escapes the converter decodes by the file's code page (\ansicpg, \fcharset);
            // Latin-1 keeps any raw 8-bit byte as the same value for it to decode the same way.
            // (wordCompatibility: laid out as Word lays the RTF out, as a .doc keeps its own compatibility options)
            return RtfDocx.ToBytes(System.Text.Encoding.Latin1.GetString(bytes), wordCompatibility: true);
        } catch (Exception ex) {
            return Fallback(new Reglet.RtfDocumentReader(), bytes, ex);
        }
    }

    // Docxodus's pass putting each part's elements in the order the standard gives (DocSharp writes some properties
    // out of order; Word and the engine read them anyway, but a file saved from them should be one Word accepts as is).
    static byte[] Order(byte[] docx) {
        using var ms = new MemoryStream();
        ms.Write(docx);
        using (var doc = WordprocessingDocument.Open(ms, true)) {
            var parts = new List<OpenXmlPart>();
            void Walk(OpenXmlPartContainer container) {
                foreach (var part in container.Parts.Select(p => p.OpenXmlPart))
                    if (!parts.Contains(part)) { parts.Add(part); Walk(part); }
            }
            Walk(doc);
            foreach (var part in parts.Where(p => p.ContentType.Contains("wordprocessingml") && p.ContentType.EndsWith("+xml"))) {
                XDocument xml;
                using (var s = part.GetStream()) xml = XDocument.Load(s);
                if (xml.Root == null) continue;
                var root = (XElement)WordprocessingMLUtil.WmlOrderElementsPerStandard(xml.Root);
                using var w = part.GetStream(FileMode.Create, FileAccess.Write);
                new XDocument(xml.Declaration, root).Save(w);
            }
        }
        return ms.ToArray();
    }
}
