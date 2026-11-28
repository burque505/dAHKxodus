// A document's "Remove personal information from file properties on save" (w:removePersonalInformation in its
// settings, Word's File > Info > Inspect Document; a .doc's fFilterPrivacy, kept by the import): as Word does, the
// comments and changes made in it are by "Author" (initials "A"), and saving it puts "Author" on every comment and
// change already in it and clears the file properties that name people (creator, last modified by, manager, company).
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

static class Privacy {
    public const string Author = "Author", Initials = "A";
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
    static readonly XNamespace Ep = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

    /// Whether the document asks for personal information to be removed when it is saved.
    public static bool Removes(byte[] docx) {
        try {
            using var ms = new MemoryStream(docx, false);
            using var doc = WordprocessingDocument.Open(ms, false);
            var part = doc.MainDocumentPart?.DocumentSettingsPart;
            if (part == null) return false;
            XDocument x;
            using (var s = part.GetStream()) x = XDocument.Load(s);
            return x.Root?.Element(W + "removePersonalInformation") is { } e && IsOn(e);
        } catch { return false; }
    }

    // (an on/off property: present means on unless its val says off)
    static bool IsOn(XElement e) => (string?)e.Attribute(W + "val") is not ("0" or "false" or "off");

    /// The document as Word saves it with the setting on: "Author" and "A" on every comment and tracked change (and
    /// on the people part's entries, their presence info dropped), the people-naming file properties cleared.
    public static byte[] Scrub(byte[] docx) {
        using var ms = new MemoryStream();
        ms.Write(docx, 0, docx.Length);
        using (var doc = WordprocessingDocument.Open(ms, true)) {
            var parts = new List<OpenXmlPart>();
            void Walk(OpenXmlPartContainer c) {
                foreach (var p in c.Parts.Select(x => x.OpenXmlPart))
                    if (!parts.Contains(p)) { parts.Add(p); Walk(p); }
            }
            Walk(doc);
            foreach (var part in parts.Where(p => p.ContentType.Contains("wordprocessingml") && p.ContentType.EndsWith("+xml"))) {
                XDocument x;
                using (var s = part.GetStream()) x = XDocument.Load(s);
                var changed = false;
                foreach (var e in x.Descendants()) {
                    changed |= Set(e, W + "author", Author);
                    changed |= Set(e, W + "initials", Initials);
                    if (e.Name == W15 + "person") changed |= Set(e, W15 + "author", Author);
                }
                var presence = x.Descendants(W15 + "presenceInfo").ToList();
                if (presence.Count > 0) { presence.ForEach(p => p.Remove()); changed = true; }
                if (!changed) continue;
                using var w = part.GetStream(FileMode.Create, FileAccess.Write);
                x.Save(w, SaveOptions.DisableFormatting);
            }
            var props = doc.PackageProperties;
            if (!string.IsNullOrEmpty(props.Creator)) props.Creator = "";
            if (!string.IsNullOrEmpty(props.LastModifiedBy)) props.LastModifiedBy = "";
            if (doc.ExtendedFilePropertiesPart is { } app) {
                XDocument x;
                using (var s = app.GetStream()) x = XDocument.Load(s);
                var named = x.Root?.Elements().Where(e => e.Name == Ep + "Company" || e.Name == Ep + "Manager").ToList() ?? new();
                if (named.Count > 0) {
                    named.ForEach(e => e.Remove());
                    using var w = app.GetStream(FileMode.Create, FileAccess.Write);
                    x.Save(w, SaveOptions.DisableFormatting);
                }
            }
        }
        return ms.ToArray();
    }

    static bool Set(XElement e, XName name, string value) {
        var a = e.Attribute(name);
        if (a == null || a.Value == value) return false;
        a.Value = value;
        return true;
    }
}
