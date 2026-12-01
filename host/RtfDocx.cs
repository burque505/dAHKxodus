// (iteration 87) RtfDocx: the built-in .docx writer that needs no Word. It reads the RTF AhkWord gives Word (RichEdit's
// RTF with AhkWord's styles, legal lists, fields, footnotes, header, footer, sections and line numbering added: the
// "finish" step of OfficeConverters.Export) and writes the .docx from it with the Open XML SDK, the way Word does with
// that RTF: no HTML step, no patching afterwards.
//
// What it follows: RTF's own rules. Character and paragraph properties belong to the group they are set in; \pard and
// \plain reset them; a paragraph's properties are the ones in force at its \par. Each style of the style sheet becomes a
// Word style holding the properties its RTF entry gives, with Word's links and flags: paragraph styles (\s), character
// styles (\cs) and table styles (\ts, without their conditional formats); a paragraph and its runs then get only the
// properties that differ from their style and character style (as Word writes them), a table its table style. Lists: the list table's lists (\ls) as Word numbering; RichEdit's own
// (\pn) lists as numbering too, a new instance wherever the number the editor showed ({\pntext}) doesn't follow on.
// Tables: rows by \trowd/\cellx, a grid made of all the rows' cell edges, merged cells, borders, shading. Fields stay
// fields (TOC, PAGEREF, PAGE ...); a HYPERLINK inside one paragraph becomes a Word hyperlink. Footnotes and endnotes,
// headers and footers (per section), sections (page size, margins, columns, breaks, first page), bookmarks, pictures
// (PNG, JPEG, EMF, WMF) with their alt text.

using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using W = DocumentFormat.OpenXml.Wordprocessing;
using DW = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

public static class RtfDocx {
	/// Writes rtf as a .docx at output; returns output.
	public static string Write(string rtf, string output) {
		if (Environment.GetEnvironmentVariable("RT_DUMPRTF") is { Length: > 0 } dump) File.WriteAllText(dump, rtf, Encoding.Latin1);
		var root = Parse(rtf);
		using (var package = WordprocessingDocument.Create(output, WordprocessingDocumentType.Document))
			new Writer(package).Run(root);
		return output;
	}

	/// The .docx written from rtf, as bytes (dAHKxodus opens .rtf files with this: no file is written).
	/// wordCompatibility: the layout compatibility options and mode Word gives the RTF when it opens it (an RTF from an
	/// older Word lays out as there: page breaks, spacing, tables); without, a .docx in Word's current mode.
	public static byte[] ToBytes(string rtf, bool wordCompatibility = false) {
		var root = Parse(rtf);
		using var stream = new MemoryStream();
		using (var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
			new Writer(package, wordCompatibility).Run(root);
		return stream.ToArray();
	}

	// ================================================================ the RTF as a tree of groups

	abstract class Item { }
	sealed class Grp : Item { public readonly List<Item> Kids = new(); }
	sealed class Cw : Item { public string Word = ""; public int? N; }
	sealed class Txt : Item { public string S = ""; }
	sealed class Hex : Item { public byte B; }
	sealed class Uni : Item { public int Code; }
	sealed class Bin : Item { public byte[] Data = Array.Empty<byte>(); }

	static Grp Parse(string s) {
		var root = new Grp();
		var stack = new Stack<(Grp Group, int Uc)>();
		Grp cur = root;
		int uc = 1, skip = 0, i = 0, n = s.Length;
		var text = new StringBuilder();
		void Flush() { if (text.Length > 0) { cur.Kids.Add(new Txt { S = text.ToString() }); text.Clear(); } }
		void Add(Item item) { if (skip > 0) { skip--; return; } Flush(); cur.Kids.Add(item); }
		while (i < n) {
			char c = s[i];
			if (c == '{') { Flush(); skip = 0; var g = new Grp(); cur.Kids.Add(g); stack.Push((cur, uc)); cur = g; i++; continue; }
			if (c == '}') { Flush(); skip = 0; if (stack.Count == 0) break; (cur, uc) = stack.Pop(); i++; continue; }
			if (c == '\r' || c == '\n') { i++; continue; }
			if (c != '\\') {
				if (skip > 0) { skip--; i++; continue; }
				if (c >= 0x80) { Flush(); cur.Kids.Add(new Hex { B = (byte)c }); }
				else text.Append(c);
				i++; continue;
			}
			// a control word or symbol
			if (i + 1 >= n) break;
			char d = s[i + 1];
			if (char.IsAsciiLetter(d)) {
				int start = i + 1, j = start;
				while (j < n && char.IsAsciiLetter(s[j])) j++;
				string word = s[start..j];
				int? param = null;
				if (j < n && (s[j] == '-' || char.IsAsciiDigit(s[j]))) {
					int k = j + 1;
					while (k < n && char.IsAsciiDigit(s[k])) k++;
					if (int.TryParse(s.AsSpan(j, k - j), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int v)) param = v;
					else param = s[j] == '-' ? int.MinValue : int.MaxValue;
					j = k;
				}
				if (j < n && s[j] == ' ') j++;
				i = j;
				if (word == "bin" && param is int count and > 0) {
					var data = Encoding.Latin1.GetBytes(s.Substring(i, Math.Min(count, n - i)));
					i += count;
					Add(new Bin { Data = data });
					continue;
				}
				if (word == "uc") { uc = Math.Max(0, param ?? 1); continue; }
				if (word == "u") {
					if (skip > 0) { skip--; continue; }
					Flush();
					int code = param ?? 0;
					if (code < 0) code += 65536;
					cur.Kids.Add(new Uni { Code = code });
					skip = uc;
					continue;
				}
				Add(new Cw { Word = word, N = param });
				continue;
			}
			if (d == '\'') {
				i += 2;
				byte b = 0;
				if (i + 2 <= n && byte.TryParse(s.AsSpan(i, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var hb)) { b = hb; i += 2; }
				Add(new Hex { B = b });
				continue;
			}
			i += 2;
			if (d == '\\' || d == '{' || d == '}') {
				if (skip > 0) { skip--; continue; }
				text.Append(d);
				continue;
			}
			if (d == '\r' || d == '\n') { Add(new Cw { Word = "par" }); continue; }
			Add(new Cw { Word = d.ToString() });
		}
		Flush();
		return root.Kids.OfType<Grp>().FirstOrDefault() ?? root;
	}

	static string? DestOf(Grp g) {
		if (g.Kids.Count == 0) return null;
		if (g.Kids[0] is Cw { Word: "*" }) return g.Kids.Count > 1 && g.Kids[1] is Cw w ? w.Word : "*";
		return g.Kids[0] is Cw first ? first.Word : null;
	}

	static bool Starred(Grp g) => g.Kids.Count > 0 && g.Kids[0] is Cw { Word: "*" };

	// ================================================================ formats

	sealed class Border {
		public string Style = "single"; public int Width = 10; public int Color = -1; public int Space;
		public Border Clone() => (Border)MemberwiseClone();
		public string Key => $"{Style},{Width},{Color},{Space}";
	}

	sealed class CharFmt {
		public int Font = -1, Size = 24, Color, Highlight, Back = -1, Vert, Spacing, Scale = 100, Position;
		public bool B, I, Strike, DStrike, Caps, SCaps, Hidden, Outline, Shadow, Emboss, Imprint;
		public string Ul = "";
		public int Style;    // (the character style, \cs: 0 none)
		// tracked changes: inserted (\revised \revauth \revdttm), deleted (\deleted \revauthdel \revdttmdel), moved
		// (\mvf from, \mvt to), and a formatting change (\crauth \crdate, the formatting before it {\*\oldcprops})
		public bool Inserted, Deleted, MoveFrom, MoveTo;
		public int InsAuth, DelAuth, CrAuth = -1;
		public long InsDate, DelDate, CrDate;
		public CharFmt? OldC;
		public CharFmt Clone() => (CharFmt)MemberwiseClone();
		public string Key => $"{Font}|{Size}|{Color}|{Highlight}|{Back}|{Vert}|{Spacing}|{Scale}|{Position}|{B}{I}{Strike}{DStrike}{Caps}{SCaps}{Hidden}{Outline}{Shadow}{Emboss}{Imprint}|{Ul}|{Style}"
			+ (Inserted || Deleted || CrAuth >= 0 ? $"|{Inserted}{InsAuth},{InsDate}|{Deleted}{DelAuth},{DelDate}|{MoveFrom}{MoveTo}|{CrAuth},{CrDate},{OldC?.Key}" : "");
		// This (a paragraph style's) formatting with table's wherever this one has reference's: a cell's paragraph style
		// over its table style.
		public CharFmt Under(CharFmt table, CharFmt reference) {
			var t = Clone();
			if (Font == reference.Font) t.Font = table.Font;
			if (Size == reference.Size) t.Size = table.Size;
			if (Color == reference.Color) t.Color = table.Color;
			if (Highlight == reference.Highlight) t.Highlight = table.Highlight;
			if (Back == reference.Back) t.Back = table.Back;
			if (Vert == reference.Vert) t.Vert = table.Vert;
			if (Spacing == reference.Spacing) t.Spacing = table.Spacing;
			if (Scale == reference.Scale) t.Scale = table.Scale;
			if (Position == reference.Position) t.Position = table.Position;
			if (B == reference.B) t.B = table.B;
			if (I == reference.I) t.I = table.I;
			if (Strike == reference.Strike) t.Strike = table.Strike;
			if (DStrike == reference.DStrike) t.DStrike = table.DStrike;
			if (Caps == reference.Caps) t.Caps = table.Caps;
			if (SCaps == reference.SCaps) t.SCaps = table.SCaps;
			if (Hidden == reference.Hidden) t.Hidden = table.Hidden;
			if (Outline == reference.Outline) t.Outline = table.Outline;
			if (Shadow == reference.Shadow) t.Shadow = table.Shadow;
			if (Emboss == reference.Emboss) t.Emboss = table.Emboss;
			if (Imprint == reference.Imprint) t.Imprint = table.Imprint;
			if (Ul == reference.Ul) t.Ul = table.Ul;
			return t;
		}
	}

	sealed class TabStop { public int Pos; public char Kind = 'l'; public char Leader = 'n'; public string Key => $"{Pos}{Kind}{Leader}"; }

	sealed class PnDef {
		public string Kind = "body", Fmt = "dec", Before = "", After = "";
		public int Start = 1, Font = -1;
		public string Key(Func<int, string> fontName) => $"{Kind}|{Fmt}|{Before}|{After}|{fontName(Font)}";
	}

	sealed class ParaFmt {
		public int Style, Left, Right, First, Before, After, Sl, Ls, Ilvl, Outline = -1, Shading = -1;
		public int Suffix;    // (iteration 87: AhkWord's \rtesuffix, what follows the list number: 1 a space, 2 nothing)
		// a positioned frame (\absw, \posx.., \phmrg ..): set by any frame word; the rest only matter then
		public bool Framed, FrLock;
		public int FrW, FrH, FrX, FrY, FrHSpace, FrVSpace, FrDropLines;
		public string? FrHAnchor, FrVAnchor, FrXAlign, FrYAlign, FrWrap, FrDrop;
		public string FrameKey => Framed ? $"{FrW},{FrH},{FrX},{FrY},{FrHSpace},{FrVSpace},{FrDropLines},{FrHAnchor},{FrVAnchor},{FrXAlign},{FrYAlign},{FrWrap},{FrDrop},{FrLock}" : "";
		public bool SlMult, Keep, KeepNext, PageBefore, Widow, Contextual, InTable;
		public int Itap;    // (the table level: 1 a table, 2 a table nested in its cell, ...; 0 with \intbl means 1)
		public char Align = 'l';
		public List<TabStop> Tabs = new();
		public char TabKind = 'l', TabLeader = 'n';
		public PnDef? Pn;
		// a tracked paragraph-format change: by whom and when (\prauth \prdate), and the format before it ({\*\oldpprops})
		public int PrAuth = -1;
		public long PrDate;
		public ParaFmt? OldP;
		public Border?[] Borders = new Border?[4];    // top, left, bottom, right
		public ParaFmt Clone() {
			var p = (ParaFmt)MemberwiseClone();
			p.Tabs = new List<TabStop>(Tabs);
			p.Borders = (Border?[])Borders.Clone();
			return p;
		}
		// This (a paragraph style's) formatting with table's wherever this one has reference's: a cell's paragraph style
		// over its table style (the properties a table style sets).
		public ParaFmt Under(ParaFmt table, ParaFmt reference) {
			var t = Clone();
			if (Align == reference.Align) t.Align = table.Align;
			if (Left == reference.Left) t.Left = table.Left;
			if (Right == reference.Right) t.Right = table.Right;
			if (First == reference.First) t.First = table.First;
			if (Before == reference.Before) t.Before = table.Before;
			if (After == reference.After) t.After = table.After;
			if (Sl == reference.Sl && SlMult == reference.SlMult) { t.Sl = table.Sl; t.SlMult = table.SlMult; }
			if (Keep == reference.Keep) t.Keep = table.Keep;
			if (KeepNext == reference.KeepNext) t.KeepNext = table.KeepNext;
			if (Widow == reference.Widow) t.Widow = table.Widow;
			if (Contextual == reference.Contextual) t.Contextual = table.Contextual;
			return t;
		}
	}

	sealed class CellDef {
		public int Right, CbPat = -1, CfPat = -1, Shading;
		public char VAlign = 't';
		public string? VMerge;
		public bool HMergeFirst, HMerge;
		public Border?[] Borders = new Border?[4];    // top, left, bottom, right
	}

	sealed class RowDef {
		public int Gap, Left, Height;
		public int Style;    // (the table style, \ts: 0 none)
		public int? PadL, PadR;
		public CharFmt? Revision;    // (an inserted or deleted row: the \revised/\deleted its \row was given)
		public char Align = 'l';
		public bool Header, Keep;
		public List<CellDef> Cells = new();
		public RowDef Snapshot() { var r = (RowDef)MemberwiseClone(); r.Cells = new List<CellDef>(Cells); return r; }
	}

	sealed class SectFmt {
		public int PgW = 12240, PgH = 15840, ML = 1800, MR = 1800, MT = 1440, MB = 1440, HeaderY = 720, FooterY = 720, Gutter;
		public bool Landscape, TitlePg, ColLine, PgnRestart;
		public string Break = "page";
		public int Cols = 1, ColSpace = 720, PgnStart = 1, LineMod, LineX, LineStart = 1;
		public string? PgnFmt, LineRestart, VAlign;
		public List<(bool Header, string Type, string Id)> Refs = new();
		public SectFmt Clone() { var s = (SectFmt)MemberwiseClone(); s.Refs = new(); return s; }
	}

	sealed class StyleDef {
		public int Number; public string Name = ""; public string Id = ""; public int BasedOn = -1, Next = -1, Link = -1;
		public char Kind = 'p';    // p paragraph (\s), c character (\cs), t table (\ts)
		public ParaFmt P = new(); public CharFmt C = new();
		// Word's style flags (\sqformat, \spriority, \ssemihidden, \sunhideused, \shidden, \sautoupd, \slocked)
		public bool QFormat, SemiHidden, UnhideWhenUsed, Hidden, AutoUpdate, Locked;
		public int Priority;
		// a character style: its own character words, laid over the text's formatting where it is used
		public readonly List<(string Word, int? N)> Words = new();
		// a table style: the table's borders (top, left, bottom, right, inside horizontal, inside vertical), cell
		// margins, cell shading and vertical alignment
		public Border?[] TableBorders = new Border?[6];
		public int? PadL, PadR, PadT, PadB;
		public int CellCb = -1, CellCf = -1, CellPct;
		public char CellVAlign = 't';
		public bool HasCellLook => CellCb >= 0 || CellCf >= 0;
	}

	sealed class FontInfo { public string Name = ""; public int Charset = 0; public int CodePage = 1252; }

	sealed class Note { public long Id; public bool End; }

	// A comment ({\*\annotation}): its id in the .docx, who wrote it and when, and the comment it answers.
	sealed class Comment {
		public int Id; public bool Written; public string Author = "", Initials = ""; public DateTime? Date;
		public int Index = -1, Parent = -1;    // (its place among the comments, and its parent's: \atnparent counts back)
		public string? ParaId;    // (its last paragraph's w14:paraId, for the reply threads in commentsExtended)
	}

	sealed class PicData { public byte[] Data = Array.Empty<byte>(); public string Type = "png"; public long Cx, Cy; public string Alt = ""; }

	// A floating shape ({\shp}): where it is (twips, from what), how text wraps, and what it is: a picture, a text box, a
	// rectangle, an oval, a line. Props: its {\sp{\sn name}{\sv value}} properties (Word's drawing properties).
	sealed class ShapeData {
		public int Left, Top, Right, Bottom, Z, Wrap = 3, WrapSide;
		public string RelH = "column", RelV = "paragraph";
		public bool Behind;
		public readonly Dictionary<string, string> Props = new(StringComparer.OrdinalIgnoreCase);
		public PicData? Pic;
		public List<OpenXmlElement>? Text;    // a text box's paragraphs and tables
		public int Prop(string name, int fallback) => Props.TryGetValue(name, out var v) && int.TryParse(v.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) ? n : fallback;
		public bool Flag(string name, bool fallback) => Props.TryGetValue(name, out var v) ? v.Trim() is not ("0" or "false") : fallback;
	}

	// ---- the paragraph being written: its pieces in order
	enum K { Run, FldBegin, FldSep, FldEnd, BmStart, BmEnd, HlStart, HlEnd, NoteRef, NoteMark, Pic, Shape, CmStart, CmEnd, CmRef, CmMark,
		MvFromStart, MvFromEnd, MvToStart, MvToEnd }
	sealed class Inline {
		public K Kind; public CharFmt Fmt = null!; public string Key = "";
		public readonly List<(char Type, string Text)> Pieces = new();    // t text, T tab, b line break, p page break, c column break, h no-break hyphen, s soft hyphen
		public string Text = ""; public bool Lock; public int Id; public Note? Note; public PicData? Pic; public ShapeData? Shape; public string? Url, Anchor;
		public Comment? Comment;    // (a comment's range start or end, or its reference)
		public string? CustomMark;    // (a note's own mark, written in place of its number)
	}

	sealed class Story {
		public OpenXmlPart Part = null!;
		public readonly List<OpenXmlElement> Blocks = new();
		public readonly List<Inline> Line = new();
		public string? PnText;
		// the tables being written: [0] the table in the text, [1] a table nested in its cell, ...
		public readonly List<TableLevel> Levels = new() { new TableLevel() };
	}

	sealed class TableLevel {
		public readonly List<(RowDef Def, List<List<OpenXmlElement>> Cells)> Rows = new();
		public List<List<OpenXmlElement>> Cells = new();
		public List<OpenXmlElement> Cell = new();
		public bool Open => Rows.Count > 0 || Cells.Count > 0 || Cell.Count > 0;
	}

	// ================================================================ the writer

	sealed class Writer {
		readonly WordprocessingDocument package;
		readonly MainDocumentPart main;
		Story story = null!;
		CharFmt c = new();
		ParaFmt p = new();
		SectFmt docSect = new(), sect = new();
		RowDef row = new();
		CellDef cell = new();
		Border? border;    // the border the next \brdr... words describe
		readonly List<FontInfo?> fonts = new();
		readonly List<string?> colors = new();
		readonly Dictionary<int, StyleDef> styles = new();
		// tracked changes: the authors ({\*\revtbl}, by index), whether the document tracks them (\revisions), the next
		// revision id, and the moves' range ids by name
		readonly List<string> revAuthors = new();
		bool trackRevisions;
		int nextRevision = 1;
		readonly Dictionary<string, int> moveRanges = new(StringComparer.Ordinal);
		bool styleFlags;    // (the style sheet marks its primary styles, \sqformat, as Word's does; without, every paragraph style is one)
		int defaultFont, ansiCodePage = 1252, defTab = 720;
		bool facing;
		// lists
		readonly List<W.AbstractNum> abstracts = new();
		readonly Dictionary<int, int> abstractOfListId = new();
		readonly Dictionary<(int Abstract, int Level), List<int>> levelTabs = new();    // (the list levels' number tabs)
		readonly Dictionary<int, int> abstractOfNum = new();
		readonly List<W.NumberingInstance> nums = new();
		readonly HashSet<int> numIds = new();
		readonly Dictionary<string, int> pnAbstracts = new();
		(string Key, int NumId, int Next)? lastPn;
		int nextPnNum = 1000;
		// notes, bookmarks, pictures
		FootnotesPart? footnotes;
		EndnotesPart? endnotes;
		long nextFootnote = 1, nextEndnote = 1;
		Note? pendingNote;
		// comments: by the RTF's id for each (\atrfstart, \atrfend, \atnref), in the order written; the author and
		// initials the next one has ({\*\atnauthor}, {\*\atnid}); the reference \chatn made, waiting for its annotation
		WordprocessingCommentsPart? comments;
		readonly Dictionary<string, Comment> commentsByRef = new(StringComparer.Ordinal);
		readonly List<Comment> commentList = new();
		string pendingAuthor = "", pendingInitials = "";
		Inline? pendingCommentRef;
		int nextComment, nextParaId = 0x10000001;
		readonly Dictionary<string, int> openBookmarks = new();
		int nextBookmark = 1;
		uint nextPicture = 1;

		readonly bool wordCompatibility;
		readonly HashSet<string> docWords = new(StringComparer.Ordinal);    // (the RTF's \nouicompat and layout option words)

		public Writer(WordprocessingDocument package, bool wordCompatibility = false) {
			this.package = package;
			this.wordCompatibility = wordCompatibility;
			main = package.AddMainDocumentPart();
			main.Document = new W.Document(new W.Body());
		}

		public void Run(Grp root) {
			try { Encoding.RegisterProvider(CodePagesEncodingProvider.Instance); } catch { }
			story = new Story { Part = main };
			sect = docSect.Clone();
			WalkKids(root);
			FinishStory(story);
			var body = main.Document!.Body!;
			foreach (var block in story.Blocks) body.Append(block);
			if (!story.Blocks.Any(b => b is W.Paragraph) || story.Blocks.LastOrDefault() is W.Table) body.Append(new W.Paragraph());
			body.Append(SectPr(sect));
			WriteStyles();
			WriteNumbering();
			WriteSettings();
			if (footnotes != null) { DeclareDrawingNamespaces(footnotes.Footnotes!); footnotes.Footnotes!.Save(); }
			if (endnotes != null) { DeclareDrawingNamespaces(endnotes.Endnotes!); endnotes.Endnotes!.Save(); }
			WriteComments();
			DeclareDrawingNamespaces(main.Document);
			main.Document.Save();
		}

		// ---- walking the tree

		void Walk(Grp g) {
			var (savedC, savedP) = (c, p);
			c = c.Clone(); p = p.Clone();
			try { WalkGroup(g); }
			finally { (c, p) = (savedC, savedP); }
		}

		// a group's content in a state of its own (footnotes, headers: their handler is the caller)
		// (Its last paragraph, without a \par of its own, ends here with the group's formats, not after them with the
		// text's: a footnote's last paragraph took the body paragraph's spacing and its superscript)
		void WalkInside(Grp g) {
			var (savedC, savedP) = (c, p);
			c = c.Clone(); p = p.Clone();
			try {
				WalkKids(g);
				if (story.Line.Count > 0) EndParagraph();
			}
			finally { (c, p) = (savedC, savedP); }
		}

		void WalkGroup(Grp g) {
			string? dest = DestOf(g);
			switch (dest) {
				case "fonttbl": FontTable(g); return;
				case "colortbl": ColorTable(g); return;
				case "stylesheet": StyleSheet(g); return;
				case "listtable": ListTable(g); return;
				case "listoverridetable": ListOverrides(g); return;
				case "pn": PnGroup(g); return;
				case "pntext": story.PnText = PlainText(g); return;
				case "field": Field(g); return;
				case "pict": Picture(g); return;
				case "shppict": WalkKids(g); return;
				case "shp": Shape(g); return;
				case "footnote": Footnote(g); return;
				case "annotation": Annotation(g); return;
				case "atrfstart": Mark(K.CmStart, i => i.Comment = CommentFor(PlainText(g).Trim())); return;
				case "atrfend": Mark(K.CmEnd, i => i.Comment = CommentFor(PlainText(g).Trim())); return;
				case "atnid": pendingInitials = PlainText(g).Trim(); return;
				case "atnauthor": pendingAuthor = PlainText(g).Trim(); return;
				case "header": case "headerl": case "headerr": case "headerf":
				case "footer": case "footerl": case "footerr": case "footerf":
					HeaderFooter(g, dest); return;
				case "bkmkstart": BookmarkStart(PlainText(g).Trim()); return;
				case "bkmkend": BookmarkEnd(PlainText(g).Trim()); return;
				case "nesttableprops": {
					// a nested table's row: its \trowd...\cellx and \nestrow, kept apart from the outer row's definition
					var saved = (row, cell);
					row = new RowDef(); cell = new CellDef();
					try { WalkKids(g); }
					finally { (row, cell) = saved; }
					return;
				}
				case "nonesttables": return;    // (the text for readers without nested tables)
				case "info": case "listtext": case "nonshppict": case "fldinst": case "ftnsep": case "ftnsepc": case "aftnsep": case "aftnsepc":
				case "revtbl":
					foreach (var entry in g.Kids.OfType<Grp>()) revAuthors.Add(PlainText(entry).Split(';')[0].Trim());
					return;
				// (a move's range: its name, and the same id at both ends)
				case "mvfmf": Mark(K.MvFromStart, i => i.Text = MoveName(g)); return;
				case "mvfml": Mark(K.MvFromEnd, i => i.Text = MoveName(g)); return;
				case "mvtof": Mark(K.MvToStart, i => i.Text = MoveName(g)); return;
				case "mvtol": Mark(K.MvToEnd, i => i.Text = MoveName(g)); return;
				case "rsidtbl": case "filetbl": case "xmlnstbl": case "object": case "colorschememapping": case "themedata":
				case "latentstyles": case "datastore": case "pgdsctbl": case "generator": case "mmathPr": case "userprops": case "docvar":
					return;
			}
			if (Starred(g)) return;    // (a destination this writer doesn't know: RTF says skip it)
			WalkKids(g);
		}

		void WalkKids(Grp g) {
			var bytes = new List<byte>();
			var trailing = new StringBuilder();    // (the text just before a {\footnote}: its own mark when it has no \chftn)
			void FlushBytes() { if (bytes.Count > 0) { string s = Decode(bytes.ToArray(), c.Font); Emit(s); trailing.Append(s); bytes.Clear(); } }
			foreach (var item in g.Kids) {
				if (item is Hex h) { bytes.Add(h.B); continue; }
				FlushBytes();
				switch (item) {
					case Grp sub when DestOf(sub) == "pn": PnGroup(sub); break;    // (the enclosing group's paragraphs)
					case Grp sub when DestOf(sub) == "footnote": footnoteMark = trailing.ToString(); Walk(sub); footnoteMark = ""; break;
					case Grp sub when DestOf(sub) is "oldcprops" or "oldpprops": OldProps(sub); break;    // (this group's formats had them)
					case Grp sub: Walk(sub); break;
					case Txt t: Emit(t.S); trailing.Append(t.S); continue;
					case Uni u: Emit(((char)u.Code).ToString()); trailing.Append((char)u.Code); continue;
					case Cw w: Control(w.Word, w.N); break;
				}
				trailing.Clear();
			}
			FlushBytes();
		}
		string footnoteMark = "";

		// ---- text

		void Emit(string s) {
			if (s.Length == 0) return;
			if (Charset(c.Font) == 2) s = new string(s.Select(ch => ch < 0x100 ? (char)(0xF000 + ch) : ch).ToArray());
			int from = 0;
			for (int k = 0; k < s.Length; k++) {
				if (s[k] != '\t') continue;
				if (k > from) Piece('t', s[from..k]);
				Piece('T');
				from = k + 1;
			}
			if (from < s.Length) Piece('t', s[from..]);
		}

		void Piece(char type, string text = "") {
			string key = c.Key;
			var line = story.Line;
			if (line.Count > 0 && line[^1] is { Kind: K.Run } last && last.Key == key) {
				if (type == 't' && last.Pieces.Count > 0 && last.Pieces[^1].Type == 't') last.Pieces[^1] = ('t', last.Pieces[^1].Text + text);
				else last.Pieces.Add((type, text));
				return;
			}
			var run = new Inline { Kind = K.Run, Fmt = c.Clone(), Key = key };
			run.Pieces.Add((type, text));
			line.Add(run);
		}

		void Mark(K kind, Action<Inline>? set = null) {
			var inline = new Inline { Kind = kind, Fmt = c.Clone(), Key = c.Key };
			set?.Invoke(inline);
			story.Line.Add(inline);
		}

		string Decode(byte[] data, int font) {
			int cs = Charset(font);
			if (cs == 2) return new string(data.Select(b => (char)b).ToArray());    // (Emit maps a symbol font's bytes to U+F0xx)
			int cp = fonts.ElementAtOrDefault(font < 0 ? defaultFont : font)?.CodePage ?? ansiCodePage;
			try { return Encoding.GetEncoding(cp).GetString(data); }
			catch { return Encoding.GetEncoding(1252).GetString(data); }
		}

		int Charset(int font) => fonts.ElementAtOrDefault(font < 0 ? defaultFont : font)?.Charset ?? 0;
		string FontName(int font) => fonts.ElementAtOrDefault(font < 0 ? defaultFont : font)?.Name ?? "";

		string PlainText(Grp g) {
			var sb = new StringBuilder();
			var bytes = new List<byte>();
			void Rec(Grp group) {
				foreach (var item in group.Kids) {
					if (item is Hex h) { bytes.Add(h.B); continue; }
					if (bytes.Count > 0) { sb.Append(Encoding.GetEncoding(ansiCodePage).GetString(bytes.ToArray())); bytes.Clear(); }
					switch (item) {
						case Txt t: sb.Append(t.S); break;
						case Uni u: sb.Append((char)u.Code); break;
						case Cw { Word: "tab" }: sb.Append('\t'); break;
						case Grp sub when DestOf(sub) is not ("*" or "bkmkstart" or "bkmkend" or "fldinst" or "datafield"): Rec(sub); break;
					}
				}
			}
			Rec(g);
			if (bytes.Count > 0) sb.Append(Encoding.GetEncoding(ansiCodePage).GetString(bytes.ToArray()));
			return sb.ToString();
		}

		// ---- control words in the text

		void Control(string w, int? n) {
			switch (w) {
				case "par": EndParagraph(); return;
				case "sect": EndParagraph(section: true); return;
				case "cell": EndParagraph(cellEnd: true, level: 1); return;
				case "nestcell": EndParagraph(cellEnd: true, level: Math.Max(2, p.Itap)); return;
				case "row": EndRow(1); return;
				case "nestrow": EndRow(Math.Max(2, story.Levels.Count)); return;
				case "pard": p = new ParaFmt(); story.PnText = null; return;
				case "plain": c = new CharFmt(); return;
				case "sectd": sect = docSect.Clone(); return;
				case "trowd": row = new RowDef(); cell = new CellDef(); return;
				case "tab": Piece('T'); return;
				case "line": Piece('b'); return;
				case "page": Piece('p'); return;
				case "column": Piece('c'); return;
				case "~": Piece('t', "\u00A0"); return;
				case "_": Piece('h'); return;
				case "-": Piece('s'); return;
				case "emdash": Piece('t', "\u2014"); return;
				case "endash": Piece('t', "\u2013"); return;
				case "emspace": Piece('t', "\u2003"); return;
				case "enspace": Piece('t', "\u2002"); return;
				case "qmspace": Piece('t', "\u2005"); return;
				case "bullet": Piece('t', "\u2022"); return;
				case "lquote": Piece('t', "\u2018"); return;
				case "rquote": Piece('t', "\u2019"); return;
				case "ldblquote": Piece('t', "\u201C"); return;
				case "rdblquote": Piece('t', "\u201D"); return;
				case "zwj": Piece('t', "\u200D"); return;
				case "zwnj": Piece('t', "\u200C"); return;
				case "chftn":
					if (story.Part is FootnotesPart or EndnotesPart) Mark(K.NoteMark, i => i.Note = new Note { End = story.Part is EndnotesPart });
					else { var note = new Note(); pendingNote = note; Mark(K.NoteRef, i => i.Note = note); }
					return;
				case "chatn":
					// (in a comment: the mark its text starts with; in the text: the comment's place, its annotation next)
					if (story.Part is WordprocessingCommentsPart) Mark(K.CmMark);
					else { Mark(K.CmRef); pendingCommentRef = story.Line[^1]; }
					return;
				case "chpgn":
					Mark(K.FldBegin, i => i.Text = " PAGE "); Mark(K.FldSep); Piece('t', "1"); Mark(K.FldEnd);
					return;
				// document
				case "deff": defaultFont = n ?? 0; return;
				case "ansicpg": ansiCodePage = n ?? 1252; return;
				case "deftab": defTab = n ?? 720; return;
				case "facingp": facing = true; return;
				case "paperw": docSect.PgW = sect.PgW = n ?? 12240; return;
				case "paperh": docSect.PgH = sect.PgH = n ?? 15840; return;
				case "margl": docSect.ML = sect.ML = n ?? 1800; return;
				case "margr": docSect.MR = sect.MR = n ?? 1800; return;
				case "margt": docSect.MT = sect.MT = n ?? 1440; return;
				case "margb": docSect.MB = sect.MB = n ?? 1440; return;
				case "gutter": docSect.Gutter = sect.Gutter = n ?? 0; return;
				case "landscape": docSect.Landscape = sect.Landscape = true; return;
				case "revisions": trackRevisions = true; return;
			}
			if (CharWord(c, w, n) || ParaWord(p, w, n) || SectWord(w, n) || TableWord(w, n) || BorderWord(w, n)) return;
			if (w == "nouicompat" || CompatOptions.Any(o => o.Rtf == w)) docWords.Add(w);
		}

		// Word's layout compatibility options and the RTF document words that carry them, in w:compat's order (found
		// with Word itself: each option set in turn, saved as RTF and as .docx). On: the option is on when the word is
		// there; otherwise it is on when the word is NOT there (RTF without the word means Word's older behavior).
		static readonly (string Element, string Rtf, bool On)[] CompatOptions = {
			("useSingleBorderforContiguousCells", "otblrul", true), ("wpJustification", "wpjst", true), ("noTabHangInd", "notabind", true),
			("noLeading", "nolead", true), ("spaceForUL", "nospaceforul", false), ("noColumnBalance", "nocolbal", true),
			("balanceSingleByteDoubleByteWidth", "dntblnsbdb", false), ("noExtraLineSpacing", "lytexcttp", true),
			("doNotLeaveBackslashAlone", "noxlattoyen", false), ("ulTrailSpace", "noultrlspc", false), ("doNotExpandShiftReturn", "expshrtn", false),
			("spacingInWholePoints", "truncex", true), ("lineWrapLikeWord6", "oldlinewrap", true), ("printBodyTextBeforeHeader", "bdbfhdr", true),
			("printColBlack", "prcolbl", true), ("showBreaksInFrames", "brkfrm", true), ("subFontBySize", "subfontbysize", true),
			("suppressBottomSpacing", "sprsbsp", true), ("suppressTopSpacing", "sprstsp", true), ("suppressSpacingAtTopOfPage", "sprstsm", true),
			("suppressTopSpacingWP", "sprslnsp", true), ("suppressSpBfAfterPgBrk", "sprsspbf", true), ("swapBordersFacingPages", "swpbdr", true),
			("convMailMergeEsc", "cvmme", true), ("truncateFontHeightsLikeWP6", "truncatefontheight", true), ("mwSmallCaps", "msmcap", true),
			("usePrinterMetrics", "lytprtmet", true), ("doNotSuppressParagraphBorders", "bdrrlswsix", true), ("wrapTrailSpaces", "wraptrsp", true),
			("footnoteLayoutLikeWW8", "ftnlytwnine", false), ("shapeLayoutLikeWW8", "splytwnine", false), ("alignTablesRowByRow", "alntblind", false),
			("forgetLastTabAlignment", "useltbaln", false), ("adjustLineHeightInTable", "nolnhtadjtbl", false), ("autoSpaceLikeWord95", "oldas", true),
			("noSpaceRaiseLower", "noextrasprl", true), ("doNotUseHTMLParagraphAutoSpacing", "htmautsp", false), ("layoutRawTableWidth", "lytcalctblwd", false),
			("layoutTableRowsApart", "lyttblrtgr", false), ("useWord97LineBreakRules", "lnbrkrule", false), ("doNotBreakWrappedTables", "nobrkwrptbl", false),
			("doNotSnapToGridInCell", "snaptogridincell", false), ("selectFldWithFirstOrLastChar", "allowfieldendsel", false),
			("doNotWrapTextWithPunct", "wrppunct", false), ("doNotUseEastAsianBreakRules", "asianbrkrule", false), ("useWord2002TableStyleRules", "newtblstyruls", false),
			("growAutofit", "nogrowautofit", false), ("useNormalStyleForList", "usenormstyforlist", false), ("doNotUseIndentAsNumberingTabStop", "noindnmbrts", false),
			("useAltKinsokuLineBreakRules", "felnbrelev", false), ("allowSpaceOfSameStyleInTable", "nocxsptable", false), ("doNotSuppressIndentation", "indrlsweleven", false),
			("doNotAutofitConstrainedTables", "noafcnsttbl", false), ("autofitToFirstFixedWidthCell", "afelev", false), ("underlineTabInNumList", "utinl", false),
			("displayHangulFixedWidth", "hwelev", false), ("splitPgBreakAndParaMark", "spltpgpar", false), ("doNotVertAlignCellWithSp", "notcvasp", false),
			("doNotBreakConstrainedForcedTable", "notbrkcnstfrctbl", false), ("doNotVertAlignInTxbx", "notvatxbx", false), ("useAnsiKerningPairs", "krnprsnet", false),
			("cachedColBalance", "cachedcolbal", false),
		};

		static bool On(int? n) => n is null or not 0;

		bool CharWord(CharFmt f, string w, int? n) {
			switch (w) {
				case "f": f.Font = n ?? -1; return true;
				case "fs": f.Size = n ?? 24; return true;
				case "b": f.B = On(n); return true;
				case "i": f.I = On(n); return true;
				case "strike": f.Strike = On(n); return true;
				case "striked": f.DStrike = On(n); return true;
				case "caps": f.Caps = On(n); return true;
				case "scaps": f.SCaps = On(n); return true;
				case "v": f.Hidden = On(n); return true;
				case "outl": f.Outline = On(n); return true;
				case "shad": f.Shadow = On(n); return true;
				case "embo": f.Emboss = On(n); return true;
				case "impr": f.Imprint = On(n); return true;
				case "ul": f.Ul = On(n) ? "single" : ""; return true;
				case "ulnone": f.Ul = ""; return true;
				case "uldb": f.Ul = "double"; return true;
				case "uld": f.Ul = "dotted"; return true;
				case "uldash": f.Ul = "dash"; return true;
				case "uldashd": f.Ul = "dotDash"; return true;
				case "uldashdd": f.Ul = "dotDotDash"; return true;
				case "ulwave": f.Ul = "wave"; return true;
				case "ulth": f.Ul = "thick"; return true;
				case "ulw": f.Ul = "words"; return true;
				case "ulldash": f.Ul = "dashLong"; return true;
				case "uldb2": f.Ul = "double"; return true;
				case "cf": f.Color = n ?? 0; return true;
				case "highlight": f.Highlight = n ?? 0; return true;
				case "cb": case "chcbpat": f.Back = n is null or 0 ? -1 : n.Value; return true;
				case "super": f.Vert = 1; return true;
				case "sub": f.Vert = 2; return true;
				case "nosupersub": f.Vert = 0; return true;
				case "up": f.Position = n ?? 6; return true;
				case "dn": f.Position = -(n ?? 6); return true;
				case "expnd": f.Spacing = (n ?? 0) * 5; return true;
				case "expndtw": f.Spacing = n ?? 0; return true;
				case "charscalex": f.Scale = n ?? 100; return true;
				case "cs": f.Style = n ?? 0; return true;
				case "revised": f.Inserted = On(n); return true;
				case "revauth": f.InsAuth = n ?? 0; return true;
				case "revdttm": f.InsDate = n ?? 0; return true;
				case "deleted": f.Deleted = On(n); return true;
				case "revauthdel": f.DelAuth = n ?? 0; return true;
				case "revdttmdel": f.DelDate = n ?? 0; return true;
				case "mvf": f.MoveFrom = true; return true;
				case "mvt": f.MoveTo = true; return true;
				case "crauth": f.CrAuth = n ?? 0; return true;
				case "crdate": f.CrDate = n ?? 0; return true;
				case "mvauth": case "mvdate": case "delrsid": return true;
				case "lang": case "langfe": case "langnp": case "langfenp": case "noproof": case "kerning": case "loch": case "hich": case "dbch": case "af": case "afs": case "ab": case "ai": case "alang": case "insrsid": case "charrsid": case "rtlch": case "ltrch":
					return true;
			}
			return false;
		}

		bool ParaWord(ParaFmt f, string w, int? n) {
			switch (w) {
				case "s": f.Style = n ?? 0; return true;
				case "prauth": f.PrAuth = n ?? 0; return true;
				case "prdate": f.PrDate = n ?? 0; return true;
				case "ql": f.Align = 'l'; return true;
				case "qc": f.Align = 'c'; return true;
				case "qr": f.Align = 'r'; return true;
				case "qj": f.Align = 'j'; return true;
				case "qd": f.Align = 'd'; return true;
				case "li": case "lin": f.Left = n ?? 0; return true;
				case "ri": case "rin": f.Right = n ?? 0; return true;
				case "fi": f.First = n ?? 0; return true;
				case "sb": f.Before = n ?? 0; return true;
				case "sa": f.After = n ?? 0; return true;
				case "sl": f.Sl = n ?? 0; if (f.Sl == 0) f.SlMult = false; return true;
				case "slmult": f.SlMult = On(n); return true;
				case "keep": f.Keep = On(n); return true;
				case "keepn": f.KeepNext = On(n); return true;
				case "pagebb": f.PageBefore = On(n); return true;
				case "widctlpar": f.Widow = true; return true;
				case "nowidctlpar": f.Widow = false; return true;
				case "contextualspace": f.Contextual = true; return true;
				case "intbl": f.InTable = true; return true;
				case "itap": f.Itap = n ?? 1; f.InTable = f.Itap > 0; return true;
				case "ls": f.Ls = n ?? 0; return true;
				case "ilvl": f.Ilvl = n ?? 0; return true;
				case "rtesuffix": f.Suffix = n ?? 0; return true;
				case "outlinelevel": f.Outline = n ?? -1; return true;
				case "tqr": f.TabKind = 'r'; return true;
				case "tqc": f.TabKind = 'c'; return true;
				case "tqdec": f.TabKind = 'd'; return true;
				case "tldot": f.TabLeader = 'd'; return true;
				case "tlhyph": f.TabLeader = 'h'; return true;
				case "tlul": f.TabLeader = 'u'; return true;
				case "tlth": f.TabLeader = 't'; return true;
				case "tleq": f.TabLeader = 'e'; return true;
				case "tlmdot": f.TabLeader = 'm'; return true;
				case "tx": case "tb":
					f.Tabs.RemoveAll(t => t.Pos == (n ?? 0));
					f.Tabs.Add(new TabStop { Pos = n ?? 0, Kind = w == "tb" ? 'b' : f.TabKind, Leader = f.TabLeader });
					f.TabKind = 'l'; f.TabLeader = 'n';
					return true;
				case "jclisttab": return true;
				case "cbpat": f.Shading = n ?? -1; return true;
				case "brdrt": border = f.Borders[0] = new Border(); return true;
				case "brdrl": border = f.Borders[1] = new Border(); return true;
				case "brdrb": border = f.Borders[2] = new Border(); return true;
				case "brdrr": border = f.Borders[3] = new Border(); return true;
				case "box": border = new Border(); for (int k = 0; k < 4; k++) f.Borders[k] = border; return true;
				// a positioned frame (w:framePr)
				case "absw": f.Framed = true; f.FrW = n ?? 0; return true;
				case "absh": f.Framed = true; f.FrH = n ?? 0; return true;
				case "phmrg": f.Framed = true; f.FrHAnchor = "margin"; return true;
				case "phpg": f.Framed = true; f.FrHAnchor = "page"; return true;
				case "phcol": f.Framed = true; f.FrHAnchor = "text"; return true;
				case "posx": f.Framed = true; f.FrX = n ?? 0; f.FrXAlign = null; return true;
				case "posnegx": f.Framed = true; f.FrX = -(n ?? 0); f.FrXAlign = null; return true;
				case "posxc": f.Framed = true; f.FrXAlign = "center"; return true;
				case "posxl": f.Framed = true; f.FrXAlign = "left"; return true;
				case "posxr": f.Framed = true; f.FrXAlign = "right"; return true;
				case "posxi": f.Framed = true; f.FrXAlign = "inside"; return true;
				case "posxo": f.Framed = true; f.FrXAlign = "outside"; return true;
				case "pvmrg": f.Framed = true; f.FrVAnchor = "margin"; return true;
				case "pvpg": f.Framed = true; f.FrVAnchor = "page"; return true;
				case "pvpara": f.Framed = true; f.FrVAnchor = "text"; return true;
				case "posy": f.Framed = true; f.FrY = n ?? 0; f.FrYAlign = null; return true;
				case "posnegy": f.Framed = true; f.FrY = -(n ?? 0); f.FrYAlign = null; return true;
				case "posyc": f.Framed = true; f.FrYAlign = "center"; return true;
				case "posyt": f.Framed = true; f.FrYAlign = "top"; return true;
				case "posyb": f.Framed = true; f.FrYAlign = "bottom"; return true;
				case "posyin": f.Framed = true; f.FrYAlign = "inline"; return true;
				case "posyil": f.Framed = true; f.FrYAlign = "inside"; return true;
				case "posyout": f.Framed = true; f.FrYAlign = "outside"; return true;
				case "dxfrtext": f.FrHSpace = f.FrVSpace = n ?? 0; return true;
				case "dfrmtxtx": f.FrHSpace = n ?? 0; return true;
				case "dfrmtxty": f.FrVSpace = n ?? 0; return true;
				case "abslock": f.FrLock = On(n); return true;
				case "dropcapli": f.FrDropLines = n ?? 0; return true;
				case "dropcapt": f.Framed = true; f.FrDrop = n == 2 ? "margin" : "drop"; return true;
				case "wrapdefault": f.FrWrap = null; return true;
				case "wraparound": f.FrWrap = "around"; return true;
				case "wraptight": f.FrWrap = "tight"; return true;
				case "wrapthrough": f.FrWrap = "through"; return true;
				case "nowrap": f.FrWrap = "notBeside"; return true;
				case "overlay": return true;
				case "nooverflow": case "nocwrap": case "aspalpha": case "aspnum": case "faauto": case "adjustright": case "rtlpar": case "ltrpar": case "sbauto": case "saauto": case "nosnaplinegrid": case "pararsid": case "yts": case "noline": case "hyphpar":
					return true;
			}
			return false;
		}

		bool SectWord(string w, int? n) {
			switch (w) {
				case "sbknone": sect.Break = "continuous"; return true;
				case "sbkpage": sect.Break = "page"; return true;
				case "sbkcol": sect.Break = "column"; return true;
				case "sbkeven": sect.Break = "even"; return true;
				case "sbkodd": sect.Break = "odd"; return true;
				case "cols": sect.Cols = Math.Max(1, n ?? 1); return true;
				case "colsx": sect.ColSpace = n ?? 720; return true;
				case "linebetcol": sect.ColLine = true; return true;
				case "pgwsxn": sect.PgW = n ?? sect.PgW; return true;
				case "pghsxn": sect.PgH = n ?? sect.PgH; return true;
				case "marglsxn": sect.ML = n ?? sect.ML; return true;
				case "margrsxn": sect.MR = n ?? sect.MR; return true;
				case "margtsxn": sect.MT = n ?? sect.MT; return true;
				case "margbsxn": sect.MB = n ?? sect.MB; return true;
				case "guttersxn": sect.Gutter = n ?? 0; return true;
				case "headery": sect.HeaderY = n ?? 720; return true;
				case "footery": sect.FooterY = n ?? 720; return true;
				case "lndscpsxn": sect.Landscape = true; return true;
				case "titlepg": sect.TitlePg = true; return true;
				case "pgnstarts": sect.PgnStart = n ?? 1; return true;
				case "pgnrestart": sect.PgnRestart = true; return true;
				case "pgncont": sect.PgnRestart = false; return true;
				case "pgndec": sect.PgnFmt = null; return true;
				case "pgnucrm": sect.PgnFmt = "upperRoman"; return true;
				case "pgnlcrm": sect.PgnFmt = "lowerRoman"; return true;
				case "pgnucltr": sect.PgnFmt = "upperLetter"; return true;
				case "pgnlcltr": sect.PgnFmt = "lowerLetter"; return true;
				case "linemod": sect.LineMod = n ?? 0; return true;
				case "linex": sect.LineX = n ?? 0; return true;
				case "linestarts": sect.LineStart = n ?? 1; return true;
				case "linerestart": sect.LineRestart = "newSection"; return true;
				case "lineppage": sect.LineRestart = "newPage"; return true;
				case "linecont": sect.LineRestart = "continuous"; return true;
				case "vertalt": sect.VAlign = null; return true;
				case "vertalc": sect.VAlign = "center"; return true;
				case "vertalj": sect.VAlign = "both"; return true;
				case "vertalb": sect.VAlign = "bottom"; return true;
				case "endnhere": case "sectunlocked": case "sftnbj": case "srauth": case "srdate": case "sectrsid": case "sectlinegrid": case "pgnhn": case "pgnhnsc":
					return true;
			}
			return false;
		}

		bool TableWord(string w, int? n) {
			switch (w) {
				case "trgaph": row.Gap = n ?? 0; return true;
				case "trleft": row.Left = n ?? 0; return true;
				case "trql": row.Align = 'l'; return true;
				case "trqc": row.Align = 'c'; return true;
				case "trqr": row.Align = 'r'; return true;
				case "trrh": row.Height = n ?? 0; return true;
				case "trhdr": row.Header = true; return true;
				case "trkeep": row.Keep = true; return true;
				case "trpaddl": row.PadL = n; return true;
				case "trpaddr": row.PadR = n; return true;
				case "ts": row.Style = n ?? 0; return true;
				case "clbrdrt": border = cell.Borders[0] = new Border(); return true;
				case "clbrdrl": border = cell.Borders[1] = new Border(); return true;
				case "clbrdrb": border = cell.Borders[2] = new Border(); return true;
				case "clbrdrr": border = cell.Borders[3] = new Border(); return true;
				case "trbrdrt": case "trbrdrl": case "trbrdrb": case "trbrdrr": case "trbrdrh": case "trbrdrv": border = new Border(); return true;
				case "clcbpat": cell.CbPat = n ?? -1; return true;
				case "clcfpat": cell.CfPat = n ?? -1; return true;
				case "clshdng": cell.Shading = n ?? 0; return true;
				case "clvertalt": cell.VAlign = 't'; return true;
				case "clvertalc": cell.VAlign = 'c'; return true;
				case "clvertalb": cell.VAlign = 'b'; return true;
				case "clvmgf": cell.VMerge = "restart"; return true;
				case "clvmrg": cell.VMerge = "continue"; return true;
				case "clmgf": cell.HMergeFirst = true; return true;
				case "clmrg": cell.HMerge = true; return true;
				case "cellx": cell.Right = n ?? 0; row.Cells.Add(cell); cell = new CellDef(); return true;
				case "trpaddt": case "trpaddb": case "trpaddfl": case "trpaddfr": case "trpaddft": case "trpaddfb": case "trautofit": case "trftsWidth": case "trwWidth": case "trwWidthB": case "trwWidthA": case "trftsWidthB": case "trftsWidthA":
				case "tblind": case "tblindtype": case "clwWidth": case "clftsWidth": case "clpadl": case "clpadr": case "clpadt": case "clpadb": case "clpadfl": case "clpadfr": case "clpadft": case "clpadfb": case "irowband": case "irow": case "lastrow": case "trspdl": case "trspdr": case "trspdfl": case "trspdfr":
					return true;
			}
			return false;
		}

		bool BorderWord(string w, int? n) {
			if (border == null) return w.StartsWith("brdr", StringComparison.Ordinal);
			switch (w) {
				case "brdrs": border.Style = "single"; return true;
				case "brdrdb": border.Style = "double"; return true;
				case "brdrth": border.Style = "thick"; return true;
				case "brdrdot": border.Style = "dotted"; return true;
				case "brdrdash": border.Style = "dashed"; return true;
				case "brdrdashsm": border.Style = "dashSmallGap"; return true;
				case "brdrdashd": border.Style = "dotDash"; return true;
				case "brdrdashdd": border.Style = "dotDotDash"; return true;
				case "brdrtriple": border.Style = "triple"; return true;
				case "brdrwavy": border.Style = "wave"; return true;
				case "brdrinset": border.Style = "inset"; return true;
				case "brdroutset": border.Style = "outset"; return true;
				case "brdrnone": case "brdrnil": case "brdrtbl": border.Style = "none"; return true;
				case "brdrw": border.Width = n ?? 10; return true;
				case "brdrcf": border.Color = n ?? -1; return true;
				case "brsp": border.Space = n ?? 0; return true;
			}
			return w.StartsWith("brdr", StringComparison.Ordinal);
		}

		// ---- the header tables

		void FontTable(Grp g) {
			foreach (var entry in g.Kids.OfType<Grp>()) {
				var info = new FontInfo();
				int number = -1;
				var name = new StringBuilder();
				foreach (var item in entry.Kids) {
					switch (item) {
						case Cw { Word: "f" } f: number = f.N ?? -1; break;
						case Cw { Word: "fcharset" } cs: info.Charset = cs.N ?? 0; break;
						case Cw { Word: "cpg" } cpg: info.CodePage = cpg.N ?? 1252; break;
						case Txt t: name.Append(t.S); break;
						case Hex h: name.Append((char)h.B); break;
						case Uni u: name.Append((char)u.Code); break;
					}
				}
				if (number < 0) continue;
				info.Name = name.ToString().Split(';')[0].Trim();
				if (!entry.Kids.OfType<Cw>().Any(k => k.Word == "cpg")) info.CodePage = CodePageOf(info.Charset);
				while (fonts.Count <= number) fonts.Add(null);
				fonts[number] = info;
			}
		}

		int CodePageOf(int charset) => charset switch {
			0 => 1252, 1 => ansiCodePage, 2 => 1252, 77 => 10000, 128 => 932, 129 => 949, 130 => 1361, 134 => 936, 136 => 950, 161 => 1253, 162 => 1254, 163 => 1258,
			177 => 1255, 178 => 1256, 186 => 1257, 204 => 1251, 222 => 874, 238 => 1250, 255 => 437, _ => ansiCodePage };

		void ColorTable(Grp g) {
			int r = -1, gr = -1, b = -1;
			foreach (var item in g.Kids.Skip(1)) {
				switch (item) {
					case Cw { Word: "red" } x: r = x.N ?? 0; break;
					case Cw { Word: "green" } x: gr = x.N ?? 0; break;
					case Cw { Word: "blue" } x: b = x.N ?? 0; break;
					case Txt t:
						foreach (char ch in t.S) {
							if (ch != ';') continue;
							colors.Add(r < 0 && gr < 0 && b < 0 ? null : $"{Math.Max(0, r):X2}{Math.Max(0, gr):X2}{Math.Max(0, b):X2}");
							r = gr = b = -1;
						}
						break;
				}
			}
		}

		string? ColorHex(int index) => index > 0 && index < colors.Count ? colors[index] : null;

		// The style sheet: paragraph (\s), character ({\*\cs}) and table ({\*\ts}) styles, each with its properties and
		// Word's flags. (Section styles, \ds, are not written. A table style's conditional formats, \tsc..., are left out:
		// the RTF gives each cell its formatting anyway.)
		void StyleSheet(Grp g) {
			foreach (var entry in g.Kids.OfType<Grp>()) {
				var words = entry.Kids.OfType<Cw>().ToList();
				if (words.Any(k => k.Word == "ds")) continue;
				var def = new StyleDef { Kind = words.Any(k => k.Word == "cs") ? 'c' : words.Any(k => k.Word == "ts") ? 't' : 'p' };
				if (Starred(entry) && def.Kind == 'p') continue;    // (an unknown starred entry)
				var savedBorder = border;
				border = null;
				bool conditional = false;
				var name = new StringBuilder();
				foreach (var item in entry.Kids) {
					switch (item) {
						case Cw { Word: "s" or "cs" or "ts" } s: def.Number = s.N ?? 0; break;
						case Cw { Word: "sbasedon" } x: def.BasedOn = x.N ?? -1; break;
						case Cw { Word: "snext" } x: def.Next = x.N ?? -1; break;
						case Cw { Word: "slink" } x: def.Link = x.N ?? -1; break;
						case Cw { Word: "sqformat" }: def.QFormat = styleFlags = true; break;
						case Cw { Word: "spriority" } x: def.Priority = x.N ?? 0; break;
						case Cw { Word: "ssemihidden" } x: def.SemiHidden = On(x.N); break;
						case Cw { Word: "sunhideused" } x: def.UnhideWhenUsed = On(x.N); break;
						case Cw { Word: "shidden" }: def.Hidden = true; break;
						case Cw { Word: "sautoupd" }: def.AutoUpdate = true; break;
						case Cw { Word: "slocked" }: def.Locked = true; break;
						case Cw { Word: "additive" or "tsrowd" or "styrsid" or "*" }: break;
						case Cw x when conditional: break;
						case Cw x when def.Kind == 't' && x.Word.StartsWith("tsc", StringComparison.Ordinal) && !x.Word.StartsWith("tscell", StringComparison.Ordinal):
							conditional = true;    // (\tscfirstrow ...: what follows formats only those cells)
							break;
						case Cw x when def.Kind == 't' && TableStyleWord(def, x.Word, x.N): break;
						case Cw x:
							if (CharWord(def.C, x.Word, x.N)) { if (def.Kind == 'c') def.Words.Add((x.Word, x.N)); }
							else if (def.Kind == 'c' || !ParaWord(def.P, x.Word, x.N)) BorderWord(x.Word, x.N);    // (\brdrs ... after \brdrt)
							break;
						case Txt t: name.Append(t.S); break;
						case Hex h: name.Append((char)h.B); break;
						case Uni u: name.Append((char)u.Code); break;
					}
				}
				border = savedBorder;
				def.P.Style = def.Kind == 'p' ? def.Number : 0;
				def.C.Style = 0;
				def.Name = name.ToString().Split(';')[0].Trim();
				if (def.Name == "") def.Name = "Style " + def.Number;
				styles[def.Number] = def;
			}
			var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
			foreach (var def in styles.Values.OrderBy(d => d.Number)) {
				string id = def.Number == 0 ? "Normal" : StyleIdOf(def.Name);
				string unique = id;
				for (int k = 2; !used.Add(unique); k++) unique = id + k;
				def.Id = unique;
			}
		}

		// A table style's own words: the table's borders (each followed by its \brdr... words), cell margins (twips),
		// cell shading and vertical alignment.
		bool TableStyleWord(StyleDef def, string w, int? n) {
			switch (w) {
				case "trbrdrt": border = def.TableBorders[0] = new Border(); return true;
				case "trbrdrl": border = def.TableBorders[1] = new Border(); return true;
				case "trbrdrb": border = def.TableBorders[2] = new Border(); return true;
				case "trbrdrr": border = def.TableBorders[3] = new Border(); return true;
				case "trbrdrh": border = def.TableBorders[4] = new Border(); return true;
				case "trbrdrv": border = def.TableBorders[5] = new Border(); return true;
				case "tsbrdrt": case "tsbrdrl": case "tsbrdrb": case "tsbrdrr": case "tsbrdrh": case "tsbrdrv": case "tsbrdrdgl": case "tsbrdrdgr":
					border = null; return true;    // (the cells' own borders in a style: not written)
				case "trpaddl": def.PadL = n; return true;
				case "trpaddr": def.PadR = n; return true;
				case "trpaddt": def.PadT = n; return true;
				case "trpaddb": def.PadB = n; return true;
				case "tscellcbpat": def.CellCb = n ?? -1; return true;
				case "tscellcfpat": def.CellCf = n ?? -1; return true;
				case "tscellpct": def.CellPct = n ?? 0; return true;
				case "tsvertalt": def.CellVAlign = 't'; return true;
				case "tsvertalc": def.CellVAlign = 'c'; return true;
				case "tsvertalb": def.CellVAlign = 'b'; return true;
			}
			return w.StartsWith("tr", StringComparison.Ordinal) || w.StartsWith("ts", StringComparison.Ordinal) || w.StartsWith("tbl", StringComparison.Ordinal);
		}

		static string StyleIdOf(string name) {
			// (Word's ids for built-in styles whose names don't give them)
			switch (name.ToLowerInvariant()) {
				case "normal table": return "TableNormal";
				case "annotation text": return "CommentText";
				case "annotation reference": return "CommentReference";
				case "annotation subject": return "CommentSubject";
			}
			var m = Regex.Match(name, @"^toc (\d)$", RegexOptions.IgnoreCase);
			if (m.Success) return "TOC" + m.Groups[1].Value;
			var sb = new StringBuilder();
			foreach (var word in Regex.Split(name, @"[^A-Za-z0-9]+").Where(x => x.Length > 0))
				sb.Append(char.ToUpperInvariant(word[0])).Append(word[1..]);
			return sb.Length > 0 ? sb.ToString() : "Style";
		}

		StyleDef? StyleOf(int number) => styles.TryGetValue(number, out var s) ? s : null;
		StyleDef? ParaStyleOf(int number) => StyleOf(number) is { Kind: 'p' } s ? s : null;

		// A character style in use: its own words (those of the styles it is based on first) over the text's basis.
		// (Default Paragraph Font is no style to write.)
		StyleDef? CharStyleOf(int number) => number > 0 && StyleOf(number) is { Kind: 'c' } s && s.Id != "DefaultParagraphFont" ? s : null;
		CharFmt CharStyleFmt(CharFmt basis, StyleDef def, int depth = 0) {
			var f = def.BasedOn != def.Number && depth < 10 && CharStyleOf(def.BasedOn) is { } b ? CharStyleFmt(basis, b, depth + 1) : basis.Clone();
			foreach (var (w, n) in def.Words) CharWord(f, w, n);
			f.Style = 0;
			return f;
		}

		// A table style in use by a cell's paragraph, as the cell's text sees it: the table style's formatting with the
		// paragraph style's own over it (a paragraph style outranks a table style).
		StyleDef? TableStyleOf(int number) => number > 0 && StyleOf(number) is { Kind: 't' } s && s.Id != "TableNormal" ? s : null;

		// A table style's table, cell, paragraph and run properties (w:style's pPr, rPr, tblPr, tcPr, in that order).
		void TableStyleParts(W.Style style, StyleDef def) {
			var pPr = new W.StyleParagraphProperties();
			ParaDiff(pPr, def.P, new ParaFmt(), null, forceIndent: false);
			if (pPr.HasChildren) style.Append(pPr);
			var rPr = RunDiff(def.C, new CharFmt());
			if (rPr.Count > 0) style.Append(new W.StyleRunProperties(rPr));
			var tblPr = new W.StyleTableProperties();
			if (def.TableBorders.Any(x => x != null)) {
				var borders = new W.TableBorders();
				if (def.TableBorders[0] is { } t) borders.Append(BorderOf<W.TopBorder>(t));
				if (def.TableBorders[1] is { } l) borders.Append(BorderOf<W.LeftBorder>(l));
				if (def.TableBorders[2] is { } bt) borders.Append(BorderOf<W.BottomBorder>(bt));
				if (def.TableBorders[3] is { } r) borders.Append(BorderOf<W.RightBorder>(r));
				if (def.TableBorders[4] is { } h) borders.Append(BorderOf<W.InsideHorizontalBorder>(h));
				if (def.TableBorders[5] is { } v) borders.Append(BorderOf<W.InsideVerticalBorder>(v));
				tblPr.Append(borders);
			}
			if (def.PadL != null || def.PadR != null || def.PadT != null || def.PadB != null) {
				var mar = new W.TableCellMarginDefault();
				if (def.PadT is int pt) mar.Append(new W.TopMargin { Width = pt.ToString(CultureInfo.InvariantCulture), Type = W.TableWidthUnitValues.Dxa });
				if (def.PadL is int pl) mar.Append(new W.TableCellLeftMargin { Width = (short)Math.Clamp(pl, 0, 2000), Type = W.TableWidthValues.Dxa });
				if (def.PadB is int pb) mar.Append(new W.BottomMargin { Width = pb.ToString(CultureInfo.InvariantCulture), Type = W.TableWidthUnitValues.Dxa });
				if (def.PadR is int pr) mar.Append(new W.TableCellRightMargin { Width = (short)Math.Clamp(pr, 0, 2000), Type = W.TableWidthValues.Dxa });
				tblPr.Append(mar);
			}
			if (tblPr.HasChildren) style.Append(tblPr);
			var tcPr = new W.StyleTableCellProperties();
			if (CellFill(def.CellCb, def.CellCf, def.CellPct) is { } fill) tcPr.Append(new W.Shading { Val = W.ShadingPatternValues.Clear, Color = "auto", Fill = fill });
			if (def.CellVAlign != 't') tcPr.Append(new W.TableCellVerticalAlignment { Val = def.CellVAlign == 'c' ? W.TableVerticalAlignmentValues.Center : W.TableVerticalAlignmentValues.Bottom });
			if (tcPr.HasChildren) style.Append(tcPr);
		}

		// A cell's fill: its background pattern color, or the foreground over it at the shading's percentage (1/100 %).
		string? CellFill(int cb, int cf, int shading) {
			string? fill = cf >= 0 && shading >= 10000 ? ColorHex(cf) : cb >= 0 ? ColorHex(cb) : null;
			if (cf >= 0 && cb >= 0 && shading is > 0 and < 10000) fill = Blend(ColorHex(cb) ?? "FFFFFF", ColorHex(cf) ?? "000000", shading / 10000.0);
			return fill;
		}

		// ---- lists

		void ListTable(Grp g) {
			foreach (var list in g.Kids.OfType<Grp>().Where(x => DestOf(x) == "list")) {
				int listId = list.Kids.OfType<Cw>().FirstOrDefault(k => k.Word == "listid")?.N ?? 0;
				bool hybrid = list.Kids.OfType<Cw>().Any(k => k.Word == "listhybrid");
				bool simple = list.Kids.OfType<Cw>().Any(k => k.Word == "listsimple" && On(k.N));
				var levels = list.Kids.OfType<Grp>().Where(x => DestOf(x) == "listlevel").ToList();
				int id = abstracts.Count;
				var abs = new W.AbstractNum { AbstractNumberId = id };
				abs.Append(new W.Nsid { Val = ((uint)listId).ToString("X8") });    // (the RTF's list id, as Word keeps it: Word tells lists apart by it)
				abs.Append(new W.MultiLevelType { Val = hybrid ? W.MultiLevelValues.HybridMultilevel : simple || levels.Count == 1 ? W.MultiLevelValues.SingleLevel : W.MultiLevelValues.Multilevel });
				abs.Append(new W.TemplateCode { Val = "FFFFFFFF" });
				for (int k = 0; k < levels.Count && k < 9; k++) abs.Append(Level(levels[k], k, id));
				// (all nine levels, as Word writes them: a list the RTF gives fewer levels came back from Word differently)
				for (int k = levels.Count; k < 9; k++) abs.Append(new W.Level(new W.NumberingFormat { Val = W.NumberFormatValues.Decimal }, new W.LevelText { Val = "" }, new W.LevelJustification { Val = W.LevelJustificationValues.Left }) { LevelIndex = k, TemplateCode = "FFFFFFFF" });
				abstracts.Add(abs);
				abstractOfListId[listId] = id;
			}
		}

		W.Level Level(Grp g, int index, int abstractId) {
			var cf = new CharFmt { Font = int.MinValue };
			var pf = new ParaFmt();
			int nfc = 0, jc = 0, follow = 0, start = 1;
			bool legal = false, noRestart = false;
			var units = new List<(bool IsByte, int Value)>();
			var savedBorder = border;
			foreach (var item in g.Kids) {
				switch (item) {
					case Cw { Word: "levelnfc" or "levelnfcn" } x: nfc = x.N ?? 0; break;
					case Cw { Word: "leveljc" or "leveljcn" } x: jc = x.N ?? 0; break;
					case Cw { Word: "levelfollow" } x: follow = x.N ?? 0; break;
					case Cw { Word: "levelstartat" } x: start = x.N ?? 1; break;
					case Cw { Word: "levellegal" } x: legal = On(x.N); break;
					case Cw { Word: "levelnorestart" } x: noRestart = On(x.N); break;
					case Cw x: if (!CharWord(cf, x.Word, x.N)) ParaWord(pf, x.Word, x.N); break;
					case Grp sub when DestOf(sub) == "leveltext":
						foreach (var u in sub.Kids) {
							if (u is Hex h) units.Add((true, h.B));
							else if (u is Txt t) foreach (char ch in t.S) units.Add((false, ch));
							else if (u is Uni un) units.Add((false, un.Code));
						}
						break;
				}
			}
			border = savedBorder;
			int font = cf.Font == int.MinValue ? -1 : cf.Font;
			var text = new StringBuilder();
			if (units.Count > 0) {
				int length = units[0].Value;
				var bytes = new List<byte>();
				// (a symbol font's bullet stays its byte, U+00B7 in Symbol, as Word keeps it: U+F0B7 came back from Word's RTF as a \u
				// escape, which RichEdit couldn't read in a list level, and the whole list then lost its numbering)
				void FlushBytes() { if (bytes.Count > 0) { text.Append(Decode(bytes.ToArray(), font)); bytes.Clear(); } }
				for (int k = 1; k <= length && k < units.Count; k++) {
					var (isByte, value) = units[k];
					if (isByte && value < 9) { FlushBytes(); text.Append('%').Append(value + 1); }
					else if (isByte) bytes.Add((byte)value);
					else { FlushBytes(); text.Append((char)value); }
				}
				FlushBytes();
			}
			// (iteration 89) RichEdit keeps one bullet, Symbol's, at every level: below the first, Word's own for a new list's
			// levels (o in Courier New, then Wingdings' square, then Symbol's again), so the levels look apart in Word
			string? fontOverride = null;
			if (nfc == 23 && index % 3 != 0 && text.ToString() == "·" && font >= 0 && FontName(font).Equals("Symbol", StringComparison.OrdinalIgnoreCase)) {
				text.Clear();
				if (index % 3 == 1) { text.Append('o'); fontOverride = "Courier New"; } else { text.Append(''); fontOverride = "Wingdings"; }
			}
			var level = new W.Level { LevelIndex = index, TemplateCode = "FFFFFFFF" };    // (as Word writes a list it read from RTF)
			level.Append(new W.StartNumberingValue { Val = start });
			level.Append(new W.NumberingFormat { Val = NumberFormat(nfc) });
			if (noRestart) level.Append(new W.LevelRestart { Val = 0 });
			if (legal) level.Append(new W.IsLegalNumberingStyle());
			if (follow == 1) level.Append(new W.LevelSuffix { Val = W.LevelSuffixValues.Space });
			else if (follow == 2) level.Append(new W.LevelSuffix { Val = W.LevelSuffixValues.Nothing });
			level.Append(new W.LevelText { Val = text.ToString() });
			level.Append(new W.LevelJustification { Val = jc == 1 ? W.LevelJustificationValues.Center : jc == 2 ? W.LevelJustificationValues.Right : W.LevelJustificationValues.Left });
			var ppr = new W.PreviousParagraphProperties();
			if (pf.Tabs.Count > 0) ppr.Append(new W.Tabs(pf.Tabs.Select(t => new W.TabStop { Val = W.TabStopValues.Number, Position = t.Pos })));
			levelTabs[(abstractId, index)] = pf.Tabs.Select(t => t.Pos).ToList();
			if (pf.Left != 0 || pf.First != 0) ppr.Append(Indent(pf.Left, pf.Right, pf.First));
			if (ppr.HasChildren) level.Append(ppr);
			if (font >= 0) {
				string name = fontOverride ?? FontName(font);
				level.Append(new W.NumberingSymbolRunProperties(new W.RunFonts { Ascii = name, HighAnsi = name, ComplexScript = name, Hint = W.FontTypeHintValues.Default }));
			}
			return level;
		}

		static W.NumberFormatValues NumberFormat(int nfc) => nfc switch {
			1 => W.NumberFormatValues.UpperRoman, 2 => W.NumberFormatValues.LowerRoman, 3 => W.NumberFormatValues.UpperLetter, 4 => W.NumberFormatValues.LowerLetter,
			5 => W.NumberFormatValues.Ordinal, 6 => W.NumberFormatValues.CardinalText, 7 => W.NumberFormatValues.OrdinalText, 22 => W.NumberFormatValues.DecimalZero,
			23 => W.NumberFormatValues.Bullet, 255 => W.NumberFormatValues.None, _ => W.NumberFormatValues.Decimal };

		void ListOverrides(Grp g) {
			foreach (var o in g.Kids.OfType<Grp>().Where(x => DestOf(x) == "listoverride")) {
				int listId = o.Kids.OfType<Cw>().FirstOrDefault(k => k.Word == "listid")?.N ?? 0;
				int ls = o.Kids.OfType<Cw>().FirstOrDefault(k => k.Word == "ls")?.N ?? 0;
				if (ls <= 0 || !abstractOfListId.TryGetValue(listId, out int abs)) continue;
				var num = new W.NumberingInstance(new W.AbstractNumId { Val = abs }) { NumberID = ls };
				abstractOfNum[ls] = abs;
				int level = 0;
				foreach (var lfo in o.Kids.OfType<Grp>().Where(x => DestOf(x) == "lfolevel")) {
					var words = lfo.Kids.OfType<Cw>().ToList();
					if (words.Any(k => k.Word == "listoverridestartat") && words.FirstOrDefault(k => k.Word == "levelstartat") is { } at)
						num.Append(new W.LevelOverride(new W.StartOverrideNumberingValue { Val = at.N ?? 1 }) { LevelIndex = level });
					level++;
				}
				nums.Add(num);
				numIds.Add(ls);
			}
		}

		void PnGroup(Grp g) {
			var pn = new PnDef();
			foreach (var item in g.Kids) {
				switch (item) {
					case Cw { Word: "pnlvlbody" }: pn.Kind = "body"; break;
					case Cw { Word: "pnlvlblt" }: pn.Kind = "blt"; pn.Fmt = "blt"; break;
					case Cw { Word: "pnlvlcont" }: pn.Kind = "cont"; break;
					case Cw { Word: "pnlvl" } x: pn.Kind = "lvl" + (x.N ?? 1); break;
					case Cw { Word: "pndec" }: pn.Fmt = "dec"; break;
					case Cw { Word: "pnucrm" }: pn.Fmt = "ucrm"; break;
					case Cw { Word: "pnlcrm" }: pn.Fmt = "lcrm"; break;
					case Cw { Word: "pnucltr" }: pn.Fmt = "ucltr"; break;
					case Cw { Word: "pnlcltr" }: pn.Fmt = "lcltr"; break;
					case Cw { Word: "pnord" }: pn.Fmt = "ord"; break;
					case Cw { Word: "pncard" }: pn.Fmt = "card"; break;
					case Cw { Word: "pnordt" }: pn.Fmt = "ordt"; break;
					case Cw { Word: "pnstart" } x: pn.Start = x.N ?? 1; break;
					case Cw { Word: "pnf" } x: pn.Font = x.N ?? -1; break;
					case Grp sub when DestOf(sub) == "pntxtb": pn.Before = PnText(sub, pn.Font); break;
					case Grp sub when DestOf(sub) == "pntxta": pn.After = PnText(sub, pn.Font); break;
				}
			}
			p.Pn = pn;
		}

		// (iteration 87) A list level's suffix (1 space, 2 nothing), where it has none: what follows its numbers.
		void SuffixInto(int? abstractId, int level, int suffix) {
			if (abstractId is not int id || abstracts.FirstOrDefault(a => a.AbstractNumberId?.Value == id) is not { } abs) return;
			if (abs.Elements<W.Level>().FirstOrDefault(l => l.LevelIndex?.Value == level) is not { } lvl || lvl.GetFirstChild<W.LevelSuffix>() != null) return;
			var suff = new W.LevelSuffix { Val = suffix == 1 ? W.LevelSuffixValues.Space : W.LevelSuffixValues.Nothing };
			if (lvl.GetFirstChild<W.LevelText>() is { } text) text.InsertBeforeSelf(suff); else lvl.Append(suff);
		}

		string PnText(Grp g, int font) {
			var sb = new StringBuilder();
			var bytes = new List<byte>();
			foreach (var item in g.Kids.Skip(1)) {
				if (item is Hex h) { bytes.Add(h.B); continue; }
				if (bytes.Count > 0) { sb.Append(Decode(bytes.ToArray(), font)); bytes.Clear(); }
				if (item is Txt t) sb.Append(t.S);
				else if (item is Uni u) sb.Append((char)u.Code);
			}
			if (bytes.Count > 0) sb.Append(Decode(bytes.ToArray(), font));
			return sb.ToString();    // (a symbol font's byte as it is, as in the list levels)
		}

		// The numbering of a paragraph: (numId, level), or null.
		(int Id, int Level)? Numbering(ParaFmt f, string? shown) {
			if (f.Ls > 0 && numIds.Contains(f.Ls)) {
				if (f.Suffix > 0) SuffixInto(nums.FirstOrDefault(n => n.NumberID?.Value == f.Ls)?.AbstractNumId?.Val?.Value, Math.Clamp(f.Ilvl, 0, 8), f.Suffix);
				return (f.Ls, Math.Clamp(f.Ilvl, 0, 8));
			}
			if (f.Pn is not { } pn || pn.Kind == "cont") return null;
			string key = pn.Key(FontName) + (f.Suffix > 0 ? "|suffix" + f.Suffix : "");
			if (!pnAbstracts.TryGetValue(key, out int abs)) {
				abs = abstracts.Count;
				var a = new W.AbstractNum { AbstractNumberId = abs };
				a.Append(new W.Nsid { Val = (0x2A000000 + abs).ToString("X8") });
				a.Append(new W.MultiLevelType { Val = W.MultiLevelValues.SingleLevel });
				var level = new W.Level { LevelIndex = 0 };
				level.Append(new W.StartNumberingValue { Val = 1 });
				level.Append(new W.NumberingFormat { Val = pn.Fmt switch {
					"blt" => W.NumberFormatValues.Bullet, "ucrm" => W.NumberFormatValues.UpperRoman, "lcrm" => W.NumberFormatValues.LowerRoman,
					"ucltr" => W.NumberFormatValues.UpperLetter, "lcltr" => W.NumberFormatValues.LowerLetter, "ord" => W.NumberFormatValues.Ordinal,
					"card" => W.NumberFormatValues.CardinalText, "ordt" => W.NumberFormatValues.OrdinalText, _ => W.NumberFormatValues.Decimal } });
				if (f.Suffix > 0) level.Append(new W.LevelSuffix { Val = f.Suffix == 1 ? W.LevelSuffixValues.Space : W.LevelSuffixValues.Nothing });
				level.Append(new W.LevelText { Val = pn.Fmt == "blt" ? (pn.Before.Length > 0 ? pn.Before : "\u2022") : pn.Before + "%1" + pn.After });
				level.Append(new W.LevelJustification { Val = W.LevelJustificationValues.Left });
				if (pn.Font >= 0) {
					string name = FontName(pn.Font);
					level.Append(new W.NumberingSymbolRunProperties(new W.RunFonts { Ascii = name, HighAnsi = name, ComplexScript = name, Hint = W.FontTypeHintValues.Default }));
				}
				a.Append(level);
				abstracts.Add(a);
				pnAbstracts[key] = abs;
			}
			int number = pn.Fmt == "blt" ? 1 : ShownNumber(shown, pn) ?? pn.Start;
			if (lastPn is { } last && last.Key == key && (pn.Fmt == "blt" || number == last.Next)) {
				lastPn = (key, last.NumId, number + 1);
				return (last.NumId, 0);
			}
			int id = nextPnNum++;
			var num = new W.NumberingInstance(new W.AbstractNumId { Val = abs }) { NumberID = id };
			// (a start of 1 said too where an earlier list had this definition: Word numbers such lists on, one after the other)
			if (number != 1 || nums.Any(n => n.AbstractNumId?.Val?.Value == abs)) num.Append(new W.LevelOverride(new W.StartOverrideNumberingValue { Val = number }) { LevelIndex = 0 });
			nums.Add(num);
			numIds.Add(id);
			lastPn = (key, id, number + 1);
			return (id, 0);
		}

		static int? ShownNumber(string? shown, PnDef pn) {
			if (string.IsNullOrEmpty(shown)) return null;
			string s = shown.Replace("\t", "").Trim();
			if (pn.Before.Length > 0 && s.StartsWith(pn.Before, StringComparison.Ordinal)) s = s[pn.Before.Length..];
			if (pn.After.Length > 0 && s.EndsWith(pn.After, StringComparison.Ordinal)) s = s[..^pn.After.Length];
			s = s.Trim();
			if (s.Length == 0) return null;
			switch (pn.Fmt) {
				case "dec": case "ord": return int.TryParse(Regex.Match(s, @"\d+").Value, out int d) ? d : null;
				case "ucltr": case "lcltr":
					if (!Regex.IsMatch(s, "^[A-Za-z]+$")) return null;
					return (char.ToLowerInvariant(s[0]) - 'a' + 1) + 26 * (s.Length - 1);
				case "ucrm": case "lcrm": {
					int total = 0, prev = 0;
					foreach (char ch in s.ToUpperInvariant().Reverse()) {
						int v = ch switch { 'I' => 1, 'V' => 5, 'X' => 10, 'L' => 50, 'C' => 100, 'D' => 500, 'M' => 1000, _ => -1 };
						if (v < 0) return null;
						total += v < prev ? -v : v;
						prev = Math.Max(prev, v);
					}
					return total;
				}
			}
			return null;
		}

		// ---- fields, bookmarks, pictures, notes, headers

		void Field(Grp g) {
			var inst = g.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "fldinst");
			var result = g.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "fldrslt");
			bool locked = g.Kids.OfType<Cw>().Any(k => k.Word == "fldlock");
			string instr = inst == null ? "" : PlainText(inst).Trim();
			var link = Regex.Match(instr, @"^HYPERLINK\s+(?<l>\\l\s+)?(?:""(?<t>[^""]*)""|(?<t>\S+))(?<rest>.*)$", RegexOptions.Singleline);
			if (link.Success && result != null && !Breaks(result)) {
				string target = link.Groups["t"].Value;
				var sub = Regex.Match(link.Groups["rest"].Value, @"\\l\s+""([^""]*)""");
				string? anchor = link.Groups["l"].Success ? target : target.StartsWith('#') ? target[1..] : sub.Success ? sub.Groups[1].Value : null;
				string? url = link.Groups["l"].Success || target.StartsWith('#') ? null : target;
				Mark(K.HlStart, i => { i.Url = url; i.Anchor = url == null ? anchor : sub.Success ? sub.Groups[1].Value : null; });
				Walk(result);
				Mark(K.HlEnd);
				return;
			}
			Mark(K.FldBegin, i => { i.Text = " " + instr + " "; i.Lock = locked; });
			Mark(K.FldSep);
			if (result != null) Walk(result);
			Mark(K.FldEnd);
		}

		static bool Breaks(Grp g) => g.Kids.Any(k => k is Cw { Word: "par" or "sect" or "cell" or "row" or "nestcell" or "nestrow" } || k is Grp sub && DestOf(sub) is not ("footnote" or "annotation" or "pntext" or "listtext") && Breaks(sub));

		void BookmarkStart(string name) {
			if (name.Length == 0 || openBookmarks.ContainsKey(name)) return;
			int id = nextBookmark++;
			openBookmarks[name] = id;
			Mark(K.BmStart, i => { i.Id = id; i.Text = name; });
		}

		void BookmarkEnd(string name) {
			if (!openBookmarks.Remove(name, out int id)) return;
			Mark(K.BmEnd, i => i.Id = id);
		}

		void Picture(Grp g) {
			if (ReadPicture(g) is { } pic) Mark(K.Pic, i => i.Pic = pic);
		}

		PicData? ReadPicture(Grp g) {
			var pic = new PicData();
			int picw = 0, pich = 0, goalW = 0, goalH = 0, scaleX = 100, scaleY = 100;
			var hex = new StringBuilder();
			byte[]? binary = null;
			foreach (var item in g.Kids) {
				switch (item) {
					case Cw { Word: "pngblip" }: pic.Type = "png"; break;
					case Cw { Word: "jpegblip" }: pic.Type = "jpeg"; break;
					case Cw { Word: "emfblip" }: pic.Type = "emf"; break;
					case Cw { Word: "wmetafile" }: pic.Type = "wmf"; break;
					case Cw { Word: "dibitmap" or "wbitmap" }: pic.Type = "dib"; break;
					case Cw { Word: "picw" } x: picw = x.N ?? 0; break;
					case Cw { Word: "pich" } x: pich = x.N ?? 0; break;
					case Cw { Word: "picwgoal" } x: goalW = x.N ?? 0; break;
					case Cw { Word: "pichgoal" } x: goalH = x.N ?? 0; break;
					case Cw { Word: "picscalex" } x: scaleX = x.N ?? 100; break;
					case Cw { Word: "picscaley" } x: scaleY = x.N ?? 100; break;
					case Txt t: hex.Append(t.S); break;
					case Bin b: binary = b.Data; break;
					case Grp sub when DestOf(sub) == "picprop":
						foreach (var sp in sub.Kids.OfType<Grp>().Where(x => DestOf(x) == "sp")) {
							var sn = sp.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "sn");
							var sv = sp.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "sv");
							if (sn != null && sv != null && PlainText(sn).Trim() == "wzDescription") pic.Alt = PlainText(sv);
						}
						break;
				}
			}
			if (pic.Type == "dib") return null;
			string digits = new string(hex.ToString().Where(Uri.IsHexDigit).ToArray());
			if (digits.Length % 2 == 1) digits = digits[..^1];
			try { pic.Data = binary ?? Convert.FromHexString(digits); }
			catch { return null; }
			if (pic.Data.Length == 0) return null;
			long twW = goalW > 0 ? goalW : picw * 1440L / 2540, twH = goalH > 0 ? goalH : pich * 1440L / 2540;
			twW = twW * scaleX / 100; twH = twH * scaleY / 100;
			if (twW <= 0 || twH <= 0) { twW = 1440; twH = 1440; }
			pic.Cx = twW * 635; pic.Cy = twH * 635;
			if (pic.Type == "wmf") pic.Data = PlaceableWmf(pic.Data, (int)twW, (int)twH);
			return pic;
		}

		// RTF keeps a metafile without the "placeable" header a .wmf file has
		static byte[] PlaceableWmf(byte[] data, int width, int height) {
			var header = new byte[22];
			BitConverter.GetBytes(0x9AC6CDD7u).CopyTo(header, 0);
			BitConverter.GetBytes((short)Math.Min(width, short.MaxValue)).CopyTo(header, 10);
			BitConverter.GetBytes((short)Math.Min(height, short.MaxValue)).CopyTo(header, 12);
			BitConverter.GetBytes((short)1440).CopyTo(header, 14);
			ushort sum = 0;
			for (int k = 0; k < 20; k += 2) sum ^= BitConverter.ToUInt16(header, k);
			BitConverter.GetBytes(sum).CopyTo(header, 20);
			return header.Concat(data).ToArray();
		}

		void Footnote(Grp g) {
			bool end = g.Kids.OfType<Cw>().Any(k => k.Word == "ftnalt");
			var note = pendingNote;
			pendingNote = null;
			if (note == null) {
				// (no \chftn: the note has its own mark, the text just before it, which the reference then carries)
				note = new Note();
				string mark = footnoteMark;
				if (mark.Length > 0 && story.Line.Count > 0 && story.Line[^1] is { Kind: K.Run } last && last.Pieces.Count > 0
					&& last.Pieces[^1] is ('t', var text) && text.EndsWith(mark, StringComparison.Ordinal)) {
					if (text.Length == mark.Length) last.Pieces.RemoveAt(last.Pieces.Count - 1); else last.Pieces[^1] = ('t', text[..^mark.Length]);
					if (last.Pieces.Count == 0) story.Line.RemoveAt(story.Line.Count - 1);
					var fmt = last.Fmt;
					story.Line.Add(new Inline { Kind = K.NoteRef, Fmt = fmt, Key = fmt.Key, Note = note, CustomMark = mark });
				} else Mark(K.NoteRef, i => i.Note = note);
			}
			note.End = end;
			OpenXmlPart part;
			if (end) {
				if (endnotes == null) { endnotes = main.AddNewPart<EndnotesPart>(); endnotes.Endnotes = new W.Endnotes(Separator<W.Endnote>(-1, true), Separator<W.Endnote>(0, false)); }
				note.Id = nextEndnote++;
				part = endnotes;
			} else {
				if (footnotes == null) { footnotes = main.AddNewPart<FootnotesPart>(); footnotes.Footnotes = new W.Footnotes(Separator<W.Footnote>(-1, true), Separator<W.Footnote>(0, false)); }
				note.Id = nextFootnote++;
				part = footnotes;
			}
			var saved = (story, lastPn);
			story = new Story { Part = part };
			WalkInside(g);
			FinishStory(story);
			var blocks = story.Blocks.Count > 0 ? story.Blocks : new List<OpenXmlElement> { new W.Paragraph() };
			if (end) endnotes!.Endnotes!.Append(new W.Endnote(blocks) { Id = note.Id });
			else footnotes!.Footnotes!.Append(new W.Footnote(blocks) { Id = note.Id });
			(story, lastPn) = saved;
		}

		// ---- comments: {\*\atrfstart id} ... {\*\atrfend id}{\*\atnid initials}{\*\atnauthor name}\chatn
		// {\*\annotation{\*\atnref id}{\*\atndate dttm}{\*\atnparent -n} the comment's paragraphs}

		Comment CommentFor(string rtfId) {
			if (rtfId.Length > 0 && commentsByRef.TryGetValue(rtfId, out var known)) return known;
			var comment = new Comment { Id = nextComment++ };
			if (rtfId.Length > 0) commentsByRef[rtfId] = comment;
			return comment;
		}

		void Annotation(Grp g) {
			string Sub(string dest) => g.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == dest) is { } s ? PlainText(s).Trim() : "";
			var comment = CommentFor(Sub("atnref"));
			comment.Author = pendingAuthor.Length > 0 ? pendingAuthor : pendingInitials;
			comment.Initials = pendingInitials;
			comment.Date = long.TryParse(Sub("atndate"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long dttm) ? Dttm(dttm) : null;
			comment.Index = commentList.Count;
			if (int.TryParse(Sub("atnparent"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int back) && back < 0 && comment.Index + back >= 0)
				comment.Parent = comment.Index + back;
			comment.Written = true;
			commentList.Add(comment);
			pendingAuthor = pendingInitials = "";
			// its place in the text: the \chatn just before, or here
			if (pendingCommentRef != null) { pendingCommentRef.Comment = comment; pendingCommentRef = null; }
			else Mark(K.CmRef, i => i.Comment = comment);
			if (comments == null) { comments = main.AddNewPart<WordprocessingCommentsPart>(); comments.Comments = new W.Comments(); }
			var saved = (story, lastPn);
			story = new Story { Part = comments };
			WalkInside(g);
			FinishStory(story);
			var blocks = story.Blocks.Count > 0 ? story.Blocks : new List<OpenXmlElement> { new W.Paragraph() };
			// (each paragraph a w14:paraId: the last one's names the comment in commentsExtended)
			foreach (var para in blocks.SelectMany(b => b is W.Paragraph p ? new[] { p } : b.Descendants<W.Paragraph>()))
				comment.ParaId = para.ParagraphId = (nextParaId++).ToString("X8", CultureInfo.InvariantCulture);
			var element = new W.Comment(blocks) { Id = comment.Id.ToString(CultureInfo.InvariantCulture), Author = comment.Author };
			if (comment.Initials.Length > 0) element.Initials = comment.Initials;
			if (comment.Date is { } date) element.Date = date;
			comments.Comments!.Append(element);
			(story, lastPn) = saved;
		}

		// Word's packed date and time (DTTM): minutes, hours, day, month, years since 1900
		static DateTime? Dttm(long n) {
			if (n <= 0) return null;
			int min = (int)(n & 0x3F), hour = (int)((n >> 6) & 0x1F), day = (int)((n >> 11) & 0x1F), month = (int)((n >> 16) & 0xF), year = 1900 + (int)((n >> 20) & 0x1FF);
			try { return new DateTime(year, month, day, hour, min, 0, DateTimeKind.Utc); }    // (written with a Z, as Word does, though local)
			catch (ArgumentOutOfRangeException) { return null; }
		}

		// The comments part, and the replies' threads (commentsExtended); the marks of comments that never came out.
		void WriteComments() {
			var written = new HashSet<string>(commentList.Select(x => x.Id.ToString(CultureInfo.InvariantCulture)));
			var roots = new List<OpenXmlPartRootElement?> { main.Document, footnotes?.Footnotes, endnotes?.Endnotes };
			roots.AddRange(main.HeaderParts.Select(h => (OpenXmlPartRootElement?)h.Header));
			roots.AddRange(main.FooterParts.Select(f => (OpenXmlPartRootElement?)f.Footer));
			foreach (var root in roots.OfType<OpenXmlPartRootElement>()) {
				var orphans = root.Descendants<W.CommentRangeStart>().Where(x => !written.Contains(x.Id?.Value ?? "")).Cast<OpenXmlElement>()
					.Concat(root.Descendants<W.CommentRangeEnd>().Where(x => !written.Contains(x.Id?.Value ?? "")))
					.Concat(root.Descendants<W.CommentReference>().Where(x => !written.Contains(x.Id?.Value ?? "")).Select(x => x.Parent!))
					.ToList();
				foreach (var orphan in orphans) orphan.Remove();
				if (orphans.Count > 0 && root is not W.Document) root.Save();
			}
			if (comments == null) return;
			const string W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
			comments.Comments!.AddNamespaceDeclaration("w14", W14);
			comments.Comments.AddNamespaceDeclaration("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006");
			comments.Comments.MCAttributes = new MarkupCompatibilityAttributes { Ignorable = "w14" };
			DeclareDrawingNamespaces(comments.Comments);
			comments.Comments.Save();
			// (a reply's thread: Word's commentsExtended, each comment by its last paragraph, a reply naming its parent's)
			if (!commentList.Any(x => x.Parent >= 0)) return;
			var ex = main.AddNewPart<WordprocessingCommentsExPart>();
			var list = new W15.CommentsEx();
			foreach (var x in commentList) {
				if (x.ParaId == null) continue;
				var entry = new W15.CommentEx { ParaId = x.ParaId, Done = false };
				if (x.Parent >= 0 && commentList[x.Parent].ParaId is { } parent) entry.ParaIdParent = parent;
				list.Append(entry);
			}
			ex.CommentsEx = list;
			ex.CommentsEx.Save();
		}

		// ---- tracked changes: {\revised ...}/{\deleted ...} runs (\mvf/\mvt moved), \par in them (the paragraph mark),
		// \crauth + {\*\oldcprops} (a character format change), \prauth + {\*\oldpprops} (a paragraph format change),
		// \revised/\deleted on a \row (the row)

		string RevAuthor(int index) => index >= 0 && index < revAuthors.Count && revAuthors[index].Length > 0 ? revAuthors[index] : "Unknown";

		static string MoveName(Grp g) => PlainTextStatic(g).Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";

		// (the text of a group's own Txt items: a move marker's name)
		static string PlainTextStatic(Grp g) => string.Concat(g.Kids.OfType<Txt>().Select(t => t.S));

		// The formatting before a tracked change, given on the group whose formatting it changed: the old character
		// formats over the current ones (Word gives only what differs), the old paragraph formats in full (\pard first).
		void OldProps(Grp g) {
			var savedBorder = border;
			border = null;
			if (DestOf(g) == "oldcprops") {
				var old = c.Clone();
				foreach (var w in g.Kids.OfType<Cw>()) if (w.Word is not ("crauth" or "crdate" or "*" or "oldcprops")) CharWord(old, w.Word, w.N);
				old.CrAuth = -1; old.OldC = null;
				c.OldC = old;
			} else {
				var old = new ParaFmt();
				foreach (var w in g.Kids.OfType<Cw>()) {
					if (w.Word == "pard") old = new ParaFmt();
					else if (w.Word is not ("prauth" or "prdate" or "*" or "oldpprops") && !ParaWord(old, w.Word, w.N)) BorderWord(w.Word, w.N);
				}
				old.PrAuth = -1; old.OldP = null;
				p.OldP = old;
			}
			border = savedBorder;
		}

		T Revision<T>(T element, int author, long date) where T : OpenXmlElement {
			element.SetAttribute(new OpenXmlAttribute("w", "id", W_NS, (nextRevision++).ToString(CultureInfo.InvariantCulture)));
			element.SetAttribute(new OpenXmlAttribute("w", "author", W_NS, RevAuthor(author)));
			if (Dttm(date) is { } at) element.SetAttribute(new OpenXmlAttribute("w", "date", W_NS, at.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)));
			return element;
		}
		const string W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

		// A run as its tracked changes have it: in a deletion (its text as deleted text) or move-from, in an insertion
		// or move-to; an inserted run deleted later sits in both.
		OpenXmlElement Tracked(W.Run run, CharFmt f) {
			OpenXmlElement result = run;
			if (f.Deleted) {
				// (deleted text is w:delText; text moved away keeps w:t, as Word writes it: delText there made Word refuse the file)
				if (!f.MoveFrom) {
					foreach (var t in run.Elements<W.Text>().ToList()) run.ReplaceChild(new W.DeletedText(t.Text) { Space = SpaceProcessingModeValues.Preserve }, t);
					foreach (var code in run.Elements<W.FieldCode>().ToList()) run.ReplaceChild(new W.DeletedFieldCode(code.Text) { Space = SpaceProcessingModeValues.Preserve }, code);
				}
				OpenXmlCompositeElement del = f.MoveFrom ? new W.MoveFromRun() : new W.DeletedRun();
				del.Append(result);
				result = Revision(del, f.DelAuth, f.DelDate);
			}
			if (f.Inserted) {
				OpenXmlCompositeElement ins = f.MoveTo && !f.Deleted ? new W.MoveToRun() : new W.InsertedRun();
				ins.Append(result);
				result = Revision(ins, f.InsAuth, f.InsDate);
			}
			return result;
		}

		// A paragraph mark's or a row's insertion and deletion (w:ins, w:del: in that order, as the schema has them).
		IEnumerable<OpenXmlElement> MarkRevisions(CharFmt f, bool row = false) {
			if (f.Inserted) yield return Revision(!row && f.MoveTo && !f.Deleted ? new W.MoveTo() : (OpenXmlElement)new W.Inserted(), f.InsAuth, f.InsDate);
			if (f.Deleted) yield return Revision(!row && f.MoveFrom ? new W.MoveFrom() : (OpenXmlElement)new W.Deleted(), f.DelAuth, f.DelDate);
		}

		// A move's range end or start, the two ends of one name sharing an id.
		OpenXmlElement MoveRange(Inline item) {
			bool from = item.Kind is K.MvFromStart or K.MvFromEnd;
			string key = (from ? "f:" : "t:") + item.Text;
			if (!moveRanges.TryGetValue(key, out int id)) moveRanges[key] = id = nextRevision++;
			string sid = id.ToString(CultureInfo.InvariantCulture);
			switch (item.Kind) {
				case K.MvFromStart: {
					var start = new W.MoveFromRangeStart { Id = sid, Name = item.Text, Author = RevAuthor(item.Fmt.DelAuth) };
					if (Dttm(item.Fmt.DelDate) is { } at) start.Date = at;
					return start;
				}
				case K.MvToStart: {
					var start = new W.MoveToRangeStart { Id = sid, Name = item.Text, Author = RevAuthor(item.Fmt.InsAuth) };
					if (Dttm(item.Fmt.InsDate) is { } at) start.Date = at;
					return start;
				}
				case K.MvFromEnd: return new W.MoveFromRangeEnd { Id = sid };
				default: return new W.MoveToRangeEnd { Id = sid };
			}
		}

		static T Separator<T>(long id, bool first) where T : OpenXmlCompositeElement, new() {
			var note = new T();
			note.Append(new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines { After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto }),
				new W.Run(first ? new W.SeparatorMark() : new W.ContinuationSeparatorMark())));
			if (note is W.Footnote f) { f.Id = id; f.Type = first ? W.FootnoteEndnoteValues.Separator : W.FootnoteEndnoteValues.ContinuationSeparator; }
			if (note is W.Endnote e) { e.Id = id; e.Type = first ? W.FootnoteEndnoteValues.Separator : W.FootnoteEndnoteValues.ContinuationSeparator; }
			return note;
		}

		// ---- floating shapes: {\shp{\*\shpinst \shpleft..\shpbottom \shpbx.. \shpby.. \shpwr.. {\sp{\sn name}{\sv value}}...
		// {\shptxt text box text}}{\shprslt the same drawn for older readers}}. A picture (pib), a text box and the simple
		// shapes become floating drawings; any other shape (a group, WordArt ...) gets its \shprslt, as before.

		void Shape(Grp g) {
			var inst = g.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "shpinst");
			var fallback = g.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "shprslt");
			void Fallback() { if (fallback != null) Walk(fallback); }
			if (inst == null) { Fallback(); return; }
			var shape = new ShapeData();
			Grp? text = null;
			foreach (var item in inst.Kids) {
				switch (item) {
					case Cw { Word: "shpleft" } x: shape.Left = x.N ?? 0; break;
					case Cw { Word: "shptop" } x: shape.Top = x.N ?? 0; break;
					case Cw { Word: "shpright" } x: shape.Right = x.N ?? 0; break;
					case Cw { Word: "shpbottom" } x: shape.Bottom = x.N ?? 0; break;
					case Cw { Word: "shpbxpage" }: shape.RelH = "page"; break;
					case Cw { Word: "shpbxmargin" }: shape.RelH = "margin"; break;
					case Cw { Word: "shpbxcolumn" }: shape.RelH = "column"; break;
					case Cw { Word: "shpbxignore" }: shape.RelH = ""; break;    // (then posrelh says)
					case Cw { Word: "shpbypage" }: shape.RelV = "page"; break;
					case Cw { Word: "shpbymargin" }: shape.RelV = "margin"; break;
					case Cw { Word: "shpbypara" }: shape.RelV = "paragraph"; break;
					case Cw { Word: "shpbyignore" }: shape.RelV = ""; break;    // (then posrelv says)
					case Cw { Word: "shpwr" } x: shape.Wrap = x.N ?? 3; break;
					case Cw { Word: "shpwrk" } x: shape.WrapSide = x.N ?? 0; break;
					case Cw { Word: "shpfblwtxt" } x: shape.Behind = x.N == 1; break;
					case Cw { Word: "shpz" } x: shape.Z = x.N ?? 0; break;
					case Grp sp when DestOf(sp) == "sp": {
						var sn = sp.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "sn");
						var sv = sp.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "sv");
						if (sn == null || sv == null) break;
						string name = PlainText(sn).Trim();
						if (name == "pib") { if (sv.Kids.OfType<Grp>().FirstOrDefault(x => DestOf(x) == "pict") is { } pict) shape.Pic = ReadPicture(pict); }
						else shape.Props[name] = PlainText(sv);
						break;
					}
					case Grp t when DestOf(t) == "shptxt": text = t; break;
				}
			}
			if (shape.Flag("fHidden", false)) return;
			int type = shape.Prop("shapeType", 1);
			bool drawn = shape.Pic != null || text != null || type is 1 or 2 or 3 or 20 or 202;
			if (!drawn || shape.Right == shape.Left && shape.Bottom == shape.Top) { Fallback(); return; }
			if (text != null) {
				// the text box's text: paragraphs (and tables) of their own, in the part the shape is in
				var saved = (story, lastPn, row, cell);
				story = new Story { Part = saved.story.Part };
				WalkInside(text);
				FinishStory(story);
				shape.Text = story.Blocks.Count > 0 ? story.Blocks.ToList() : new List<OpenXmlElement> { new W.Paragraph() };
				(story, lastPn, row, cell) = saved;
			}
			Mark(K.Shape, i => i.Shape = shape);
		}

		void HeaderFooter(Grp g, string word) {
			bool header = word.StartsWith("header", StringComparison.Ordinal);
			OpenXmlPart part = header ? main.AddNewPart<HeaderPart>() : main.AddNewPart<FooterPart>();
			var saved = (story, lastPn);
			story = new Story { Part = part };
			WalkInside(g);
			FinishStory(story);
			if (story.Blocks.Count == 0 || story.Blocks[^1] is W.Table) story.Blocks.Add(new W.Paragraph());
			if (part is HeaderPart hp) { hp.Header = new W.Header(story.Blocks); DeclareDrawingNamespaces(hp.Header); hp.Header.Save(); }
			else if (part is FooterPart fp) { fp.Footer = new W.Footer(story.Blocks); DeclareDrawingNamespaces(fp.Footer); fp.Footer.Save(); }
			string type = word[^1] switch { 'f' => "first", 'l' => "even", _ => "default" };
			sect.Refs.RemoveAll(r => r.Header == header && r.Type == type);
			sect.Refs.Add((header, type, main.GetIdOfPart(part)));
			(story, lastPn) = saved;
		}

		// ---- paragraphs, rows, tables

		// level: the table level the paragraph is in (0 the text, 1 a table, 2 a table nested in a cell, ...)
		void EndParagraph(bool section = false, bool cellEnd = false, int level = -1) {
			var st = story;
			if (level < 0) level = section ? 0 : p.Itap > 0 ? p.Itap : p.InTable ? 1 : 0;
			var para = BuildParagraph(st, p, c, section ? SectPr(sect) : null);
			st.Line.Clear();
			st.PnText = null;
			ToLevel(st, level);
			if (level > 0) {
				var lv = st.Levels[level - 1];
				lv.Cell.Add(para);
				if (cellEnd) { lv.Cells.Add(lv.Cell); lv.Cell = new(); }
			} else {
				st.Blocks.Add(para);
			}
			if (section) sect = sect.Clone();
		}

		// the tables deeper than the level end (each one goes into the cell it is nested in), and levels up to it open
		void ToLevel(Story st, int level) {
			while (st.Levels.Count > Math.Max(1, level)) {
				var inner = st.Levels[^1];
				st.Levels.RemoveAt(st.Levels.Count - 1);
				if (inner.Cell.Count > 0 || inner.Cells.Count > 0) EndRowOf(inner, new RowDef());
				if (BuildTable(inner) is { } nested) st.Levels[^1].Cell.Add(nested);
			}
			if (level == 0) { if (BuildTable(st.Levels[0]) is { } table) st.Blocks.Add(table); }
			while (st.Levels.Count < level) st.Levels.Add(new TableLevel());
		}

		void EndRow(int level) {
			var st = story;
			ToLevel(st, level);
			var def = row.Snapshot();
			if (c.Inserted || c.Deleted) def.Revision = c.Clone();    // (\revised or \deleted on the \row: an inserted or deleted row)
			EndRowOf(st.Levels[level - 1], def);
		}

		static void EndRowOf(TableLevel lv, RowDef def) {
			if (lv.Cell.Count > 0) { lv.Cells.Add(lv.Cell); lv.Cell = new(); }
			lv.Rows.Add((def, lv.Cells));
			lv.Cells = new();
		}

		void FinishStory(Story st) {
			if (st.Line.Count > 0) EndParagraph();
			ToLevel(st, 1);
			if (st.Levels[0].Cell.Count > 0 || st.Levels[0].Cells.Count > 0) EndRowOf(st.Levels[0], row.Snapshot());
			ToLevel(st, 0);
		}

		W.Table? BuildTable(TableLevel lv) {
			if (lv.Rows.Count == 0) return null;
			var rows = lv.Rows.ToList();
			lv.Rows.Clear();
			// every row's cells with their left and right edges; a row with more cells than definitions gets more
			var laid = new List<(RowDef Def, List<(int Left, int Right, CellDef Def, List<OpenXmlElement> Blocks)> Cells)>();
			foreach (var (def, cells) in rows) {
				var defs = def.Cells.ToList();
				while (defs.Count < cells.Count) defs.Add(new CellDef { Right = (defs.Count > 0 ? defs[^1].Right : def.Left) + 1440 });
				var list = new List<(int, int, CellDef, List<OpenXmlElement>)>();
				int left = def.Left;
				for (int k = 0; k < defs.Count; k++) {
					int right = Math.Max(defs[k].Right, left + 15);
					list.Add((left, right, defs[k], k < cells.Count ? cells[k] : new List<OpenXmlElement>()));
					left = right;
				}
				if (list.Count > 0) laid.Add((def, list));
			}
			var edges = laid.SelectMany(r => r.Cells.SelectMany(x => new[] { x.Left, x.Right })).Distinct().OrderBy(x => x).ToList();
			if (edges.Count < 2) return null;
			int tableLeft = edges[0], tableWidth = edges[^1] - edges[0];
			var first = laid[0].Def;
			var table = new W.Table();
			var tblPr = new W.TableProperties();
			// The table's style, as a style to come back to: the RTF gives every cell its borders and shading itself, so
			// where a cell has none the style's are turned off (Word's RTF reads the same way).
			var tableStyle = TableStyleOf(first.Style);
			if (tableStyle != null) tblPr.Append(new W.TableStyle { Val = tableStyle.Id });
			tblPr.Append(new W.TableWidth { Width = tableWidth.ToString(CultureInfo.InvariantCulture), Type = W.TableWidthUnitValues.Dxa });
			if (first.Align != 'l') tblPr.Append(new W.TableJustification { Val = first.Align == 'c' ? W.TableRowAlignmentValues.Center : W.TableRowAlignmentValues.Right });
			if (tableLeft != 0) tblPr.Append(new W.TableIndentation { Width = tableLeft, Type = W.TableWidthUnitValues.Dxa });
			// (a styled table's cell without a border of its own on a side: nil there, so the style's doesn't show; per
			// cell rather than in tblBorders, which the Docxodus engine lets win over the cells' own)
			bool nilSides = tableStyle != null && tableStyle.TableBorders.Any(x => x != null);
			tblPr.Append(new W.TableLayout { Type = W.TableLayoutValues.Fixed });
			short padL = (short)Math.Clamp(first.PadL ?? first.Gap, 0, 2000), padR = (short)Math.Clamp(first.PadR ?? first.Gap, 0, 2000);
			tblPr.Append(new W.TableCellMarginDefault(new W.TableCellLeftMargin { Width = padL, Type = W.TableWidthValues.Dxa }, new W.TableCellRightMargin { Width = padR, Type = W.TableWidthValues.Dxa }));
			tblPr.Append(new W.TableLook { Val = "0000", FirstRow = false, LastRow = false, FirstColumn = false, LastColumn = false, NoHorizontalBand = true, NoVerticalBand = true });
			table.Append(tblPr);
			var grid = new W.TableGrid();
			for (int k = 1; k < edges.Count; k++) grid.Append(new W.GridColumn { Width = (edges[k] - edges[k - 1]).ToString(CultureInfo.InvariantCulture) });
			table.Append(grid);
			foreach (var (def, cells) in laid) {
				var tr = new W.TableRow();
				var trPr = new W.TableRowProperties();
				int before = edges.IndexOf(cells[0].Left);
				if (before > 0) trPr.Append(new W.GridBefore { Val = before });
				if (def.Keep) trPr.Append(new W.CantSplit());
				if (def.Height != 0) trPr.Append(new W.TableRowHeight { Val = (uint)Math.Abs(def.Height), HeightType = def.Height > 0 ? W.HeightRuleValues.AtLeast : W.HeightRuleValues.Exact });
				if (def.Header) trPr.Append(new W.TableHeader());
				if (def.Revision is { } rowRev) foreach (var mark in MarkRevisions(rowRev, row: true)) trPr.Append(mark);
				if (trPr.HasChildren) tr.Append(trPr);
				W.TableCell? previous = null;
				foreach (var (left, right, cd, blocks) in cells) {
					if (cd.HMerge && previous != null) {
						// (the old horizontal merge: this cell's columns join the cell before)
						var span = previous.TableCellProperties!.GetFirstChild<W.GridSpan>();
						int had = span?.Val?.Value ?? 1;
						int more = Math.Max(1, edges.IndexOf(right) - edges.IndexOf(left));
						if (span == null) previous.TableCellProperties.InsertAfter(new W.GridSpan { Val = had + more }, previous.TableCellProperties.TableCellWidth);
						else span.Val = had + more;
						var width = previous.TableCellProperties.TableCellWidth!;
						width.Width = (int.Parse(width.Width!.Value!, CultureInfo.InvariantCulture) + right - left).ToString(CultureInfo.InvariantCulture);
						continue;
					}
					var tc = new W.TableCell();
					var tcPr = new W.TableCellProperties();
					tcPr.Append(new W.TableCellWidth { Width = (right - left).ToString(CultureInfo.InvariantCulture), Type = W.TableWidthUnitValues.Dxa });
					int spanCount = edges.IndexOf(right) - edges.IndexOf(left);
					if (spanCount > 1) tcPr.Append(new W.GridSpan { Val = spanCount });
					if (cd.VMerge != null) tcPr.Append(new W.VerticalMerge { Val = cd.VMerge == "restart" ? W.MergedCellValues.Restart : W.MergedCellValues.Continue });
					if (cd.Borders.Any(b => b != null) || nilSides) {
						var borders = new W.TableCellBorders();
						if (cd.Borders[0] is { } t) borders.Append(BorderOf<W.TopBorder>(t)); else if (nilSides) borders.Append(new W.TopBorder { Val = W.BorderValues.Nil });
						if (cd.Borders[1] is { } l) borders.Append(BorderOf<W.LeftBorder>(l)); else if (nilSides) borders.Append(new W.LeftBorder { Val = W.BorderValues.Nil });
						if (cd.Borders[2] is { } b) borders.Append(BorderOf<W.BottomBorder>(b)); else if (nilSides) borders.Append(new W.BottomBorder { Val = W.BorderValues.Nil });
						if (cd.Borders[3] is { } r) borders.Append(BorderOf<W.RightBorder>(r)); else if (nilSides) borders.Append(new W.RightBorder { Val = W.BorderValues.Nil });
						tcPr.Append(borders);
					}
					string? fill = CellFill(cd.CbPat, cd.CfPat, cd.Shading);
					if (fill != null || tableStyle?.HasCellLook == true) tcPr.Append(new W.Shading { Val = W.ShadingPatternValues.Clear, Color = "auto", Fill = fill ?? "auto" });
					if (cd.VAlign != 't' || (tableStyle != null && tableStyle.CellVAlign != 't'))
						tcPr.Append(new W.TableCellVerticalAlignment { Val = cd.VAlign switch { 'c' => W.TableVerticalAlignmentValues.Center, 'b' => W.TableVerticalAlignmentValues.Bottom, _ => W.TableVerticalAlignmentValues.Top } });
					tc.Append(tcPr);
					foreach (var block in blocks) tc.Append(block);
					if (!blocks.Any() || blocks[^1] is W.Table) tc.Append(new W.Paragraph());
					tr.Append(tc);
					previous = tc;
				}
				table.Append(tr);
			}
			return table;
		}

		static string Blend(string back, string fore, double amount) {
			int Channel(string hex, int k) => Convert.ToInt32(hex.Substring(k * 2, 2), 16);
			return string.Concat(Enumerable.Range(0, 3).Select(k => ((int)Math.Round(Channel(back, k) * (1 - amount) + Channel(fore, k) * amount)).ToString("X2")));
		}

		T BorderOf<T>(Border b) where T : W.BorderType, new() => new T {
			Val = b.Style switch {
				"none" => W.BorderValues.None, "double" => W.BorderValues.Double, "thick" => W.BorderValues.Thick, "dotted" => W.BorderValues.Dotted,
				"dashed" => W.BorderValues.Dashed, "dashSmallGap" => W.BorderValues.DashSmallGap, "dotDash" => W.BorderValues.DotDash, "dotDotDash" => W.BorderValues.DotDotDash,
				"triple" => W.BorderValues.Triple, "wave" => W.BorderValues.Wave, "inset" => W.BorderValues.Inset, "outset" => W.BorderValues.Outset, _ => W.BorderValues.Single },
			Size = (uint)Math.Clamp((int)Math.Round(b.Width * 0.4), 2, 96),
			Space = (uint)Math.Clamp(b.Space / 20, 0, 31),
			Color = ColorHex(b.Color) ?? "auto",
		};

		// ---- one paragraph

		W.Paragraph BuildParagraph(Story st, ParaFmt f, CharFmt mark, W.SectionProperties? sectPr) {
			var style = ParaStyleOf(f.Style) ?? ParaStyleOf(0);
			var basisP = style?.P ?? new ParaFmt();
			var basisC = style?.C ?? new CharFmt();
			// (in a table with a style, the text starts from the table style's formatting, the paragraph style's own over it)
			if ((f.InTable || f.Itap > 0) && TableStyleOf(row.Style) is { } ts) {
				basisP = basisP.Under(ts.P, new ParaFmt());
				basisC = basisC.Under(ts.C, new CharFmt());
			}
			var numbering = Numbering(f, st.PnText);
			if (f.Pn == null && f.Ls == 0 && st.Part == main) { /* (a paragraph between list items: the list goes on after it) */ }
			var pPr = new W.ParagraphProperties();
			if (style != null && style.Number != 0) pPr.Append(new W.ParagraphStyleId { Val = style.Id });
			var clear = numbering is { } nb && abstractOfNum.TryGetValue(nb.Id, out int ab) && levelTabs.TryGetValue((ab, nb.Level), out var lt) ? lt : null;
			ParaDiff(pPr, f, basisP, numbering, forceIndent: numbering != null, clearTabs: clear);
			var markProps = RunDiff(mark, basisC);
			markProps.InsertRange(0, MarkRevisions(mark));    // (an inserted or deleted paragraph mark)
			if (markProps.Count > 0) pPr.Append(new W.ParagraphMarkRunProperties(markProps));
			if (sectPr != null) pPr.Append(sectPr);
			if (f.PrAuth >= 0 && f.OldP is { } oldP) {
				// (a tracked paragraph-format change: the formats before it, as this paragraph's own would be written)
				var oldPPr = new W.ParagraphPropertiesExtended();
				if (oldP.Style != f.Style && ParaStyleOf(oldP.Style) is { Number: not 0 } oldStyle) oldPPr.Append(new W.ParagraphStyleId { Val = oldStyle.Id });
				ParaDiff(oldPPr, oldP, ParaStyleOf(oldP.Style)?.P ?? basisP, null, forceIndent: false);
				pPr.Append(Revision(new W.ParagraphPropertiesChange(oldPPr), f.PrAuth, f.PrDate));
			}
			var para = new W.Paragraph();
			if (pPr.HasChildren) para.Append(pPr);
			OpenXmlCompositeElement container = para;
			foreach (var item in st.Line) {
				switch (item.Kind) {
					case K.Run: {
						var run = NewRun(item.Fmt, basisC);
						foreach (var (type, text) in item.Pieces) {
							run.Append(type switch {
								't' => new W.Text(text) { Space = SpaceProcessingModeValues.Preserve },
								'T' => new W.TabChar(),
								'b' => new W.Break(),
								'p' => new W.Break { Type = W.BreakValues.Page },
								'c' => new W.Break { Type = W.BreakValues.Column },
								'h' => new W.NoBreakHyphen(),
								_ => new W.SoftHyphen(),
							});
						}
						container.Append(Tracked(run, item.Fmt));
						break;
					}
					case K.FldBegin: {
						var begin = new W.FieldChar { FieldCharType = W.FieldCharValues.Begin };
						if (item.Lock) begin.FieldLock = true;
						container.Append(Tracked(NewRun(item.Fmt, basisC, begin), item.Fmt));
						container.Append(Tracked(NewRun(item.Fmt, basisC, new W.FieldCode(item.Text) { Space = SpaceProcessingModeValues.Preserve }), item.Fmt));
						break;
					}
					case K.FldSep: container.Append(Tracked(NewRun(item.Fmt, basisC, new W.FieldChar { FieldCharType = W.FieldCharValues.Separate }), item.Fmt)); break;
					case K.FldEnd: container.Append(Tracked(NewRun(item.Fmt, basisC, new W.FieldChar { FieldCharType = W.FieldCharValues.End }), item.Fmt)); break;
					case K.BmStart: container.Append(new W.BookmarkStart { Id = item.Id.ToString(CultureInfo.InvariantCulture), Name = item.Text }); break;
					case K.BmEnd: container.Append(new W.BookmarkEnd { Id = item.Id.ToString(CultureInfo.InvariantCulture) }); break;
					case K.HlStart: {
						var link = new W.Hyperlink { History = true };
						if (item.Url != null) {
							try { link.Id = st.Part.AddHyperlinkRelationship(new Uri(item.Url, UriKind.RelativeOrAbsolute), true).Id; }
							catch { link.Anchor = item.Anchor ?? ""; }
						}
						if (item.Anchor != null) link.Anchor = item.Anchor;
						para.Append(link);
						container = link;
						break;
					}
					case K.HlEnd: container = para; break;
					case K.NoteRef:
						if (item.Note is { Id: > 0 } n) {
							OpenXmlElement reference = n.End ? new W.EndnoteReference { Id = n.Id } : new W.FootnoteReference { Id = n.Id };
							if (item.CustomMark == null) container.Append(Tracked(NewRun(item.Fmt, basisC, reference), item.Fmt));
							else {
								// (a note's own mark: the reference says the mark follows it, in the same run)
								if (reference is W.FootnoteReference fr) fr.CustomMarkFollows = true; else ((W.EndnoteReference)reference).CustomMarkFollows = true;
								container.Append(Tracked(NewRun(item.Fmt, basisC, reference, new W.Text(item.CustomMark) { Space = SpaceProcessingModeValues.Preserve }), item.Fmt));
							}
						}
						break;
					// (a range can start paragraphs before its comment's text comes: the marks of a comment that never
					// came are taken out in WriteComments)
					case K.CmStart:
						if (item.Comment is { } cs) container.Append(new W.CommentRangeStart { Id = cs.Id.ToString(CultureInfo.InvariantCulture) });
						break;
					case K.CmEnd:
						if (item.Comment is { } ce) container.Append(new W.CommentRangeEnd { Id = ce.Id.ToString(CultureInfo.InvariantCulture) });
						break;
					case K.CmRef:
						if (item.Comment is { } cr) container.Append(Tracked(NewRun(item.Fmt, basisC, new W.CommentReference { Id = cr.Id.ToString(CultureInfo.InvariantCulture) }), item.Fmt));
						break;
					case K.CmMark:
						container.Append(Tracked(NewRun(item.Fmt, basisC, new W.AnnotationReferenceMark()), item.Fmt));
						break;
					case K.MvFromStart: case K.MvFromEnd: case K.MvToStart: case K.MvToEnd:
						container.Append(MoveRange(item));
						break;
					case K.NoteMark:
						container.Append(Tracked(NewRun(item.Fmt, basisC, st.Part is EndnotesPart ? new W.EndnoteReferenceMark() : new W.FootnoteReferenceMark()), item.Fmt));
						break;
					case K.Pic:
						if (item.Pic is { } pic && Drawing(st.Part, pic) is { } drawing) container.Append(Tracked(NewRun(item.Fmt, basisC, drawing), item.Fmt));
						break;
					case K.Shape:
						if (item.Shape is { } shape && ShapeRun(st.Part, shape) is { } shapeRun) container.Append(shapeRun);
						break;
				}
			}
			return para;
		}

		W.Run NewRun(CharFmt f, CharFmt basis, params OpenXmlElement[] content) {
			var run = new W.Run();
			// (a character style: the run names it, and only what differs from the style is the run's own)
			var charStyle = CharStyleOf(f.Style);
			var props = RunDiff(f, charStyle != null ? CharStyleFmt(basis, charStyle) : basis);
			if (charStyle != null) props.Insert(0, new W.RunStyle { Val = charStyle.Id });
			if (f.CrAuth >= 0 && f.OldC is { } old) {
				// (a tracked format change: the run's formats before it, last in its properties)
				var oldStyle = CharStyleOf(old.Style);
				var oldProps = RunDiff(old, oldStyle != null ? CharStyleFmt(basis, oldStyle) : basis);
				if (oldStyle != null) oldProps.Insert(0, new W.RunStyle { Val = oldStyle.Id });
				props.Add(Revision(new W.RunPropertiesChange(new W.PreviousRunProperties(oldProps)), f.CrAuth, f.CrDate));
			}
			if (props.Count > 0) run.Append(new W.RunProperties(props));
			foreach (var e in content) run.Append(e);
			return run;
		}

		// the picture as an image part of the part it is in; its relationship ID
		static string ImageRelationship(OpenXmlPart part, PicData pic) {
			var type = pic.Type switch { "jpeg" => ImagePartType.Jpeg, "emf" => ImagePartType.Emf, "wmf" => ImagePartType.Wmf, _ => ImagePartType.Png };
			ImagePart image = part switch {
				MainDocumentPart m => m.AddImagePart(type), HeaderPart h => h.AddImagePart(type), FooterPart f => f.AddImagePart(type),
				FootnotesPart fn => fn.AddImagePart(type), EndnotesPart en => en.AddImagePart(type), WordprocessingCommentsPart cm => cm.AddImagePart(type),
				_ => throw new InvalidOperationException() };
			using (var stream = new MemoryStream(pic.Data)) image.FeedData(stream);
			return part.GetIdOfPart(image);
		}

		W.Drawing? Drawing(OpenXmlPart part, PicData pic) {
			string rel = ImageRelationship(part, pic);
			uint id = nextPicture++;
			string name = "Picture " + id;
			return new W.Drawing(new DW.Inline(
				new DW.Extent { Cx = pic.Cx, Cy = pic.Cy },
				new DW.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
				new DW.DocProperties { Id = id, Name = name, Description = pic.Alt },
				new DW.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
				new A.Graphic(new A.GraphicData(
					new PIC.Picture(
						new PIC.NonVisualPictureProperties(new PIC.NonVisualDrawingProperties { Id = 0U, Name = name, Description = pic.Alt }, new PIC.NonVisualPictureDrawingProperties()),
						new PIC.BlipFill(new A.Blip { Embed = rel }, new A.Stretch(new A.FillRectangle())),
						new PIC.ShapeProperties(new A.Transform2D(new A.Offset { X = 0L, Y = 0L }, new A.Extents { Cx = pic.Cx, Cy = pic.Cy }),
							new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }))
				) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" })
			) { DistanceFromTop = 0U, DistanceFromBottom = 0U, DistanceFromLeft = 0U, DistanceFromRight = 0U });
		}

		// The prefixes floating shapes use, on the part's root as Word has them: mc:Choice Requires="wps" names a prefix,
		// and a reader that rebuilds the runs (the dAHKxodus engine does) loses the declarations on the run itself.
		static void DeclareDrawingNamespaces(OpenXmlPartRootElement root) {
			foreach (var (prefix, uri) in new[] {
				("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
				("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
				("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
				("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"),
				("wps", "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"),
				("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006") }) {
				if (root.LookupNamespace(prefix) == null) root.AddNamespaceDeclaration(prefix, uri);
			}
		}

		// A floating shape as Word writes it: a w:drawing with a wp:anchor, holding a picture or a DrawingML shape (a
		// shape inside mc:AlternateContent, Choice Requires="wps", which readers without Word 2010 shapes skip).
		W.Run? ShapeRun(OpenXmlPart part, ShapeData s) {
			static long Emu(long twips) => twips * 635;
			static string X(string text) => System.Security.SecurityElement.Escape(text) ?? "";
			static string? Rgb(ShapeData s, string name) {
				// (BGR; a value with a high byte names a system or scheme color, which has no RGB here)
				if (!s.Props.ContainsKey(name)) return null;
				int v = s.Prop(name, -1);
				return v < 0 || (v >> 24) != 0 ? null : $"{v & 0xFF:X2}{(v >> 8) & 0xFF:X2}{(v >> 16) & 0xFF:X2}";
			}
			long cx = Emu(Math.Abs(s.Right - s.Left)), cy = Emu(Math.Abs(s.Bottom - s.Top));
			uint id = nextPicture++;
			int type = s.Prop("shapeType", 1);
			string name = s.Props.TryGetValue("wzName", out var n) && n.Trim().Length > 0 ? n.Trim() : (s.Pic != null ? "Picture " : type == 202 ? "Text Box " : "Shape ") + id;
			string descr = s.Props.TryGetValue("wzDescription", out var d) ? d : s.Pic?.Alt ?? "";

			string relH = s.RelH != "" ? s.RelH : s.Prop("posrelh", 2) switch { 0 => "margin", 1 => "page", 3 => "character", _ => "column" };
			string relV = s.RelV != "" ? s.RelV : s.Prop("posrelv", 2) switch { 0 => "margin", 1 => "page", 3 => "line", _ => "paragraph" };
			string posH = s.Prop("posh", 0) switch {
				1 => "<wp:align>left</wp:align>", 2 => "<wp:align>center</wp:align>", 3 => "<wp:align>right</wp:align>",
				4 => "<wp:align>inside</wp:align>", 5 => "<wp:align>outside</wp:align>",
				_ => $"<wp:posOffset>{Emu(Math.Min(s.Left, s.Right))}</wp:posOffset>" };
			string posV = s.Prop("posv", 0) switch {
				1 => "<wp:align>top</wp:align>", 2 => "<wp:align>center</wp:align>", 3 => "<wp:align>bottom</wp:align>",
				4 => "<wp:align>inside</wp:align>", 5 => "<wp:align>outside</wp:align>",
				_ => $"<wp:posOffset>{Emu(Math.Min(s.Top, s.Bottom))}</wp:posOffset>" };
			string side = s.WrapSide switch { 1 => "left", 2 => "right", 3 => "largest", _ => "bothSides" };
			// (tight and through wrapping need the shape's outline; square is the nearest)
			string wrap = s.Wrap switch { 1 => "<wp:wrapTopAndBottom/>", 2 or 4 or 5 => $"<wp:wrapSquare wrapText=\"{side}\"/>", _ => "<wp:wrapNone/>" };
			bool behind = s.Behind || s.Flag("fBehindDocument", false);
			long height = Math.Max(0, s.Props.ContainsKey("dhgt") ? s.Prop("dhgt", 0) : s.Z);

			string graphic;
			if (s.Pic is { } pic) {
				string rel = ImageRelationship(part, pic);
				graphic = "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic>"
					+ $"<pic:nvPicPr><pic:cNvPr id=\"0\" name=\"{X(name)}\" descr=\"{X(descr)}\"/><pic:cNvPicPr/></pic:nvPicPr>"
					+ $"<pic:blipFill><a:blip r:embed=\"{rel}\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"
					+ $"<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr>"
					+ "</pic:pic></a:graphicData>";
			} else {
				bool line = type == 20;
				string geometry = type switch { 2 => "roundRect", 3 => "ellipse", 20 => "line", _ => "rect" };
				string flip = (s.Flag("fFlipH", false) ? " flipH=\"1\"" : "") + (s.Flag("fFlipV", false) ? " flipV=\"1\"" : "");
				int rotation = s.Prop("rotation", 0);    // (16.16 fixed degrees)
				if (rotation != 0) flip += $" rot=\"{(long)Math.Round(rotation / 65536.0 * 60000)}\"";
				string fill = !line && s.Flag("fFilled", true) ? $"<a:solidFill><a:srgbClr val=\"{Rgb(s, "fillColor") ?? "FFFFFF"}\"/></a:solidFill>" : "<a:noFill/>";
				string outline = s.Flag("fLine", true)
					? $"<a:ln w=\"{Math.Max(0, s.Prop("lineWidth", 9525))}\"><a:solidFill><a:srgbClr val=\"{Rgb(s, "lineColor") ?? "000000"}\"/></a:solidFill></a:ln>"
					: "<a:ln><a:noFill/></a:ln>";
				string body = "";
				if (s.Text != null) {
					string anchorText = s.Prop("anchorText", 0) switch { 1 or 4 => "ctr", 2 or 5 => "b", _ => "t" };
					string fit = s.Flag("fFitShapeToText", false) ? "<a:spAutoFit/>" : "<a:noAutofit/>";
					// the text's direction: 1 and 3 top to bottom, 2 bottom to top, 5 stacked
					string vert = s.Prop("txflTextFlow", 0) switch { 1 or 3 => "vert", 2 => "vert270", 5 => "eaVert", _ => "horz" };
					body = "<wps:txbx><w:txbxContent>" + string.Concat(s.Text.Select(b => b.OuterXml)) + "</w:txbxContent></wps:txbx>"
						+ $"<wps:bodyPr rot=\"0\" vert=\"{vert}\" wrap=\"square\" lIns=\"{s.Prop("dxTextLeft", 91440)}\" tIns=\"{s.Prop("dyTextTop", 45720)}\" rIns=\"{s.Prop("dxTextRight", 91440)}\" bIns=\"{s.Prop("dyTextBottom", 45720)}\" anchor=\"{anchorText}\" anchorCtr=\"0\">{fit}</wps:bodyPr>";
				} else body = "<wps:bodyPr/>";
				graphic = "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp>"
					+ (s.Text != null ? "<wps:cNvSpPr txBox=\"1\"/>" : "<wps:cNvSpPr/>")
					+ $"<wps:spPr><a:xfrm{flip}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{cx}\" cy=\"{cy}\"/></a:xfrm><a:prstGeom prst=\"{geometry}\"><a:avLst/></a:prstGeom>{fill}{outline}</wps:spPr>"
					+ body + "</wps:wsp></a:graphicData>";
			}
			string anchor = $"<wp:anchor distT=\"{s.Prop("dyWrapDistTop", 0)}\" distB=\"{s.Prop("dyWrapDistBottom", 0)}\" distL=\"{s.Prop("dxWrapDistLeft", 114300)}\" distR=\"{s.Prop("dxWrapDistRight", 114300)}\""
				+ $" simplePos=\"0\" relativeHeight=\"{height}\" behindDoc=\"{(behind ? 1 : 0)}\" locked=\"0\" layoutInCell=\"{(s.Flag("fLayoutInCell", true) ? 1 : 0)}\" allowOverlap=\"1\">"
				+ "<wp:simplePos x=\"0\" y=\"0\"/>"
				+ $"<wp:positionH relativeFrom=\"{relH}\">{posH}</wp:positionH><wp:positionV relativeFrom=\"{relV}\">{posV}</wp:positionV>"
				+ $"<wp:extent cx=\"{cx}\" cy=\"{cy}\"/><wp:effectExtent l=\"0\" t=\"0\" r=\"0\" b=\"0\"/>{wrap}"
				+ $"<wp:docPr id=\"{id}\" name=\"{X(name)}\" descr=\"{X(descr)}\"/><wp:cNvGraphicFramePr/>"
				+ $"<a:graphic>{graphic}</a:graphic></wp:anchor>";
			string drawing = "<w:drawing>" + anchor + "</w:drawing>";
			string content = s.Pic != null ? drawing : "<mc:AlternateContent><mc:Choice Requires=\"wps\">" + drawing + "</mc:Choice></mc:AlternateContent>";
			const string ns = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\""
				+ " xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\""
				+ " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\""
				+ " xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\""
				+ " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
				+ " xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\""
				+ " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"";
			try { return new W.Run($"<w:r {ns}>{content}</w:r>"); }
			catch { return null; }
		}

		// ---- properties: what differs from the basis (the style, or the defaults)

		static OnOffValue? Off(bool on) => on ? null : new OnOffValue(false);

		static string Tw(int v) => v.ToString(CultureInfo.InvariantCulture);

		static W.Indentation Indent(int left, int right, int first) {
			var ind = new W.Indentation { Left = Tw(left), Right = Tw(right) };
			if (first >= 0) ind.FirstLine = Tw(first); else ind.Hanging = Tw(-first);
			return ind;
		}

		static (string Line, W.LineSpacingRuleValues Rule) LineOf(ParaFmt f) =>
			f.Sl == 0 ? ("240", W.LineSpacingRuleValues.Auto)
			: f.SlMult ? (Tw(Math.Abs(f.Sl)), W.LineSpacingRuleValues.Auto)
			: f.Sl > 0 ? (Tw(f.Sl), W.LineSpacingRuleValues.AtLeast) : (Tw(-f.Sl), W.LineSpacingRuleValues.Exact);

		void ParaDiff(OpenXmlCompositeElement pPr, ParaFmt f, ParaFmt b, (int Id, int Level)? numbering, bool forceIndent, List<int>? clearTabs = null) {
			if (f.KeepNext != b.KeepNext) pPr.Append(new W.KeepNext { Val = f.KeepNext });
			if (f.Keep != b.Keep) pPr.Append(new W.KeepLines { Val = f.Keep });
			if (f.PageBefore != b.PageBefore) pPr.Append(new W.PageBreakBefore { Val = f.PageBefore });
			if (f.Framed && f.FrameKey != b.FrameKey) pPr.Append(FrameOf(f));
			if (f.Widow != b.Widow) pPr.Append(new W.WidowControl { Val = f.Widow });
			if (numbering is { } num) pPr.Append(new W.NumberingProperties(new W.NumberingLevelReference { Val = num.Level }, new W.NumberingId { Val = num.Id }));
			string BordersKey(ParaFmt x) => string.Join(";", x.Borders.Select(y => y?.Key ?? "-"));
			if (BordersKey(f) != BordersKey(b) && f.Borders.Any(x => x != null)) {
				var borders = new W.ParagraphBorders();
				if (f.Borders[0] is { } t) borders.Append(BorderOf<W.TopBorder>(t));
				if (f.Borders[1] is { } l) borders.Append(BorderOf<W.LeftBorder>(l));
				if (f.Borders[2] is { } bo) borders.Append(BorderOf<W.BottomBorder>(bo));
				if (f.Borders[3] is { } r) borders.Append(BorderOf<W.RightBorder>(r));
				pPr.Append(borders);
			}
			if (f.Shading != b.Shading && ColorHex(f.Shading) is { } shade) pPr.Append(new W.Shading { Val = W.ShadingPatternValues.Clear, Color = "auto", Fill = shade });
			var mine = f.Tabs.Select(t => t.Key).ToHashSet();
			var theirs = b.Tabs.Select(t => t.Key).ToHashSet();
			var levelOnly = (clearTabs ?? new List<int>()).Where(pos => !f.Tabs.Any(x => x.Pos == pos) && !b.Tabs.Any(x => x.Pos == pos)).Distinct().ToList();
			if (!mine.SetEquals(theirs) || levelOnly.Count > 0) {
				var tabs = new List<(int Pos, W.TabStop Stop)>();
				foreach (var t in f.Tabs.Where(t => !theirs.Contains(t.Key))) tabs.Add((t.Pos, TabOf(t)));
				foreach (var t in b.Tabs.Where(t => !mine.Contains(t.Key) && !f.Tabs.Any(x => x.Pos == t.Pos))) tabs.Add((t.Pos, new W.TabStop { Val = W.TabStopValues.Clear, Position = t.Pos }));
				foreach (int pos in levelOnly) tabs.Add((pos, new W.TabStop { Val = W.TabStopValues.Clear, Position = pos }));
				if (tabs.Count > 0) pPr.Append(new W.Tabs(tabs.OrderBy(t => t.Pos).Select(t => t.Stop)));
			}
			var spacing = new W.SpacingBetweenLines();
			if (f.Before != b.Before) spacing.Before = Tw(f.Before);
			if (f.After != b.After) spacing.After = Tw(f.After);
			var (line, rule) = LineOf(f);
			var (bline, brule) = LineOf(b);
			if (line != bline || rule != brule) { spacing.Line = line; spacing.LineRule = rule; }
			if (spacing.HasAttributes) pPr.Append(spacing);
			if (forceIndent || f.Left != b.Left || f.Right != b.Right || f.First != b.First) pPr.Append(Indent(f.Left, f.Right, f.First));
			if (f.Contextual != b.Contextual) pPr.Append(new W.ContextualSpacing { Val = f.Contextual });
			if (f.Align != b.Align) pPr.Append(new W.Justification { Val = f.Align switch {
				'c' => W.JustificationValues.Center, 'r' => W.JustificationValues.Right, 'j' => W.JustificationValues.Both, 'd' => W.JustificationValues.Distribute, _ => W.JustificationValues.Left } });
			if (f.Outline != b.Outline && f.Outline is >= 0 and <= 9) pPr.Append(new W.OutlineLevel { Val = f.Outline });
		}

		// a positioned frame: \absw/\absh (a negative height exact, positive at least), \ph../\pv.. what it is placed
		// from, \posx../\posy.. where (twips, or an alignment), \wrap.. how text goes around it, \dropcapt a drop cap
		static W.FrameProperties FrameOf(ParaFmt f) {
			var frame = new W.FrameProperties();
			if (f.FrDrop != null) { frame.DropCap = f.FrDrop == "margin" ? W.DropCapLocationValues.Margin : W.DropCapLocationValues.Drop; if (f.FrDropLines > 0) frame.Lines = f.FrDropLines; }
			if (f.FrW > 0) frame.Width = Tw(f.FrW);
			if (f.FrH != 0) { frame.Height = (uint)Math.Abs(f.FrH); frame.HeightType = f.FrH < 0 ? W.HeightRuleValues.Exact : W.HeightRuleValues.AtLeast; }
			if (f.FrVSpace > 0) frame.VerticalSpace = Tw(f.FrVSpace);
			if (f.FrHSpace > 0) frame.HorizontalSpace = Tw(f.FrHSpace);
			if (f.FrWrap != null) frame.Wrap = f.FrWrap switch { "around" => W.TextWrappingValues.Around, "tight" => W.TextWrappingValues.Tight, "through" => W.TextWrappingValues.Through, _ => W.TextWrappingValues.NotBeside };
			frame.HorizontalPosition = f.FrHAnchor switch { "margin" => W.HorizontalAnchorValues.Margin, "page" => W.HorizontalAnchorValues.Page, _ => W.HorizontalAnchorValues.Text };
			frame.VerticalPosition = f.FrVAnchor switch { "margin" => W.VerticalAnchorValues.Margin, "page" => W.VerticalAnchorValues.Page, _ => W.VerticalAnchorValues.Text };
			if (f.FrXAlign != null) frame.XAlign = f.FrXAlign switch { "center" => W.HorizontalAlignmentValues.Center, "right" => W.HorizontalAlignmentValues.Right, "inside" => W.HorizontalAlignmentValues.Inside, "outside" => W.HorizontalAlignmentValues.Outside, _ => W.HorizontalAlignmentValues.Left };
			else if (f.FrX != 0) frame.X = Tw(f.FrX);
			if (f.FrYAlign != null) frame.YAlign = f.FrYAlign switch { "center" => W.VerticalAlignmentValues.Center, "bottom" => W.VerticalAlignmentValues.Bottom, "inside" => W.VerticalAlignmentValues.Inside, "outside" => W.VerticalAlignmentValues.Outside, "inline" => W.VerticalAlignmentValues.Inline, _ => W.VerticalAlignmentValues.Top };
			else frame.Y = Tw(f.FrY);
			if (f.FrLock) frame.AnchorLock = true;
			return frame;
		}

		static W.TabStop TabOf(TabStop t) => new W.TabStop {
			Val = t.Kind switch { 'c' => W.TabStopValues.Center, 'r' => W.TabStopValues.Right, 'd' => W.TabStopValues.Decimal, 'b' => W.TabStopValues.Bar, _ => W.TabStopValues.Left },
			Leader = t.Leader switch { 'd' => W.TabStopLeaderCharValues.Dot, 'h' => W.TabStopLeaderCharValues.Hyphen, 'u' => W.TabStopLeaderCharValues.Underscore, 't' => W.TabStopLeaderCharValues.Heavy, 'm' => W.TabStopLeaderCharValues.MiddleDot, _ => W.TabStopLeaderCharValues.None },
			Position = t.Pos,
		};

		static readonly (string Hex, string Name)[] Highlights = {
			("FFFF00", "yellow"), ("00FF00", "green"), ("00FFFF", "cyan"), ("FF00FF", "magenta"), ("0000FF", "blue"), ("FF0000", "red"), ("000080", "darkBlue"), ("008080", "darkCyan"),
			("008000", "darkGreen"), ("800080", "darkMagenta"), ("800000", "darkRed"), ("808000", "darkYellow"), ("808080", "darkGray"), ("C0C0C0", "lightGray"), ("000000", "black"), ("FFFFFF", "white") };

		List<OpenXmlElement> RunDiff(CharFmt f, CharFmt b) {
			var list = new List<OpenXmlElement>();
			string name = FontName(f.Font);
			if (!string.Equals(name, FontName(b.Font), StringComparison.OrdinalIgnoreCase) && name.Length > 0)
				list.Add(new W.RunFonts { Ascii = name, HighAnsi = name, ComplexScript = name, EastAsia = name });
			if (f.B != b.B) { list.Add(new W.Bold { Val = Off(f.B) }); list.Add(new W.BoldComplexScript { Val = Off(f.B) }); }
			if (f.I != b.I) { list.Add(new W.Italic { Val = Off(f.I) }); list.Add(new W.ItalicComplexScript { Val = Off(f.I) }); }
			if (f.Caps != b.Caps) list.Add(new W.Caps { Val = Off(f.Caps) });
			if (f.SCaps != b.SCaps) list.Add(new W.SmallCaps { Val = Off(f.SCaps) });
			if (f.Strike != b.Strike) list.Add(new W.Strike { Val = Off(f.Strike) });
			if (f.DStrike != b.DStrike) list.Add(new W.DoubleStrike { Val = Off(f.DStrike) });
			if (f.Outline != b.Outline) list.Add(new W.Outline { Val = Off(f.Outline) });
			if (f.Shadow != b.Shadow) list.Add(new W.Shadow { Val = Off(f.Shadow) });
			if (f.Emboss != b.Emboss) list.Add(new W.Emboss { Val = Off(f.Emboss) });
			if (f.Imprint != b.Imprint) list.Add(new W.Imprint { Val = Off(f.Imprint) });
			if (f.Hidden != b.Hidden) list.Add(new W.Vanish { Val = Off(f.Hidden) });
			if (ColorHex(f.Color) != ColorHex(b.Color)) list.Add(new W.Color { Val = ColorHex(f.Color) ?? "auto" });
			if (f.Spacing != b.Spacing) list.Add(new W.Spacing { Val = f.Spacing });
			if (f.Scale != b.Scale) list.Add(new W.CharacterScale { Val = f.Scale });
			if (f.Position != b.Position) list.Add(new W.Position { Val = Tw(f.Position) });
			if (f.Size != b.Size) { list.Add(new W.FontSize { Val = Tw(f.Size) }); list.Add(new W.FontSizeComplexScript { Val = Tw(f.Size) }); }
			string? light = ColorHex(f.Highlight), blight = ColorHex(b.Highlight);
			string? namedLight = light == null ? null : Highlights.FirstOrDefault(h => h.Hex == light).Name;
			if (light != blight && light != null && namedLight != null) list.Add(new W.Highlight { Val = new W.HighlightColorValues(namedLight) });
			else if (light != blight && light == null) list.Add(new W.Highlight { Val = W.HighlightColorValues.None });
			if (f.Ul != b.Ul) list.Add(new W.Underline { Val = f.Ul == "" ? W.UnderlineValues.None : new W.UnderlineValues(f.Ul) });
			string? back = ColorHex(f.Back) ?? (light != null && namedLight == null ? light : null);
			string? bback = ColorHex(b.Back);
			if (back != bback) list.Add(new W.Shading { Val = W.ShadingPatternValues.Clear, Color = "auto", Fill = back ?? "auto" });
			if (f.Vert != b.Vert) list.Add(new W.VerticalTextAlignment { Val = f.Vert == 1 ? W.VerticalPositionValues.Superscript : f.Vert == 2 ? W.VerticalPositionValues.Subscript : W.VerticalPositionValues.Baseline });
			return list;
		}

		// ---- sections

		W.SectionProperties SectPr(SectFmt s) {
			var sp = new W.SectionProperties();
			foreach (var (header, type, id) in s.Refs) {
				var t = type switch { "first" => W.HeaderFooterValues.First, "even" => W.HeaderFooterValues.Even, _ => W.HeaderFooterValues.Default };
				sp.Append(header ? new W.HeaderReference { Type = t, Id = id } : new W.FooterReference { Type = t, Id = id });
			}
			sp.Append(new W.SectionType { Val = s.Break switch {
				"continuous" => W.SectionMarkValues.Continuous, "column" => W.SectionMarkValues.NextColumn, "even" => W.SectionMarkValues.EvenPage, "odd" => W.SectionMarkValues.OddPage, _ => W.SectionMarkValues.NextPage } });
			var size = new W.PageSize { Width = (uint)s.PgW, Height = (uint)s.PgH };
			if (s.Landscape) size.Orient = W.PageOrientationValues.Landscape;
			sp.Append(size);
			sp.Append(new W.PageMargin { Top = s.MT, Right = (uint)Math.Max(0, s.MR), Bottom = s.MB, Left = (uint)Math.Max(0, s.ML), Header = (uint)Math.Max(0, s.HeaderY), Footer = (uint)Math.Max(0, s.FooterY), Gutter = (uint)Math.Max(0, s.Gutter) });
			if (s.LineMod > 0) {
				var ln = new W.LineNumberType { CountBy = (short)s.LineMod };
				if (s.LineStart != 1) ln.Start = (short)(s.LineStart - 1);
				if (s.LineX > 0) ln.Distance = Tw(s.LineX);
				ln.Restart = s.LineRestart switch { "continuous" => W.LineNumberRestartValues.Continuous, "newSection" => W.LineNumberRestartValues.NewSection, _ => W.LineNumberRestartValues.NewPage };
				sp.Append(ln);
			}
			if (s.PgnRestart || s.PgnFmt != null) {
				var pg = new W.PageNumberType();
				if (s.PgnFmt != null) pg.Format = new W.NumberFormatValues(s.PgnFmt);
				if (s.PgnRestart) pg.Start = s.PgnStart;
				sp.Append(pg);
			}
			var cols = new W.Columns { Space = Tw(s.ColSpace) };
			if (s.Cols > 1) cols.ColumnCount = (short)s.Cols;
			if (s.ColLine) cols.Separator = true;
			sp.Append(cols);
			if (s.VAlign != null) sp.Append(new W.VerticalTextAlignmentOnPage { Val = new W.VerticalJustificationValues(s.VAlign) });
			if (s.TitlePg) sp.Append(new W.TitlePage());
			return sp;
		}

		// ---- the other parts

		void WriteStyles() {
			var part = main.AddNewPart<StyleDefinitionsPart>();
			var root = new W.Styles();
			var defC = new CharFmt();
			var defP = new ParaFmt();
			string font = FontName(-1);
			var runDefaults = new W.RunPropertiesBaseStyle();
			if (font.Length > 0) runDefaults.Append(new W.RunFonts { Ascii = font, HighAnsi = font, ComplexScript = font, EastAsia = font });
			runDefaults.Append(new W.FontSize { Val = "24" }, new W.FontSizeComplexScript { Val = "24" }, new W.Languages { Val = "en-US" });
			root.Append(new W.DocDefaults(
				new W.RunPropertiesDefault(runDefaults),
				new W.ParagraphPropertiesDefault(new W.ParagraphPropertiesBaseStyle(new W.WidowControl { Val = false }, new W.SpacingBetweenLines { Before = "0", After = "0", Line = "240", LineRule = W.LineSpacingRuleValues.Auto }))));
			if (!styles.ContainsKey(0)) styles[0] = new StyleDef { Number = 0, Name = "Normal", Id = "Normal" };
			foreach (var def in styles.Values.OrderBy(d => d.Number)) {
				if (def.Kind != 'p' && def.Id is "DefaultParagraphFont" or "TableNormal") continue;    // (written below, as Word has them)
				var basedOn = def.BasedOn >= 0 && def.BasedOn != def.Number && StyleOf(def.BasedOn) is { } b && b.Kind == def.Kind ? b : null;
				var style = new W.Style {
					Type = def.Kind switch { 'c' => W.StyleValues.Character, 't' => W.StyleValues.Table, _ => W.StyleValues.Paragraph },
					StyleId = def.Id,
				};
				if (def.Number == 0) style.Default = true;
				style.Append(new W.StyleName { Val = def.Name });
				if (basedOn != null) style.Append(new W.BasedOn { Val = basedOn.Id });
				if (def.Kind == 'p' && def.Next >= 0 && def.Next != def.Number && StyleOf(def.Next) is { Kind: 'p' } next) style.Append(new W.NextParagraphStyle { Val = next.Id });
				if (def.Link >= 0 && StyleOf(def.Link) is { } link && link.Kind != def.Kind && link.Kind != 't') style.Append(new W.LinkedStyle { Val = link.Id });
				if (def.AutoUpdate) style.Append(new W.AutoRedefine());
				if (def.Hidden) style.Append(new W.StyleHidden());
				if (def.Priority > 0) style.Append(new W.UIPriority { Val = def.Priority });
				if (def.SemiHidden) style.Append(new W.SemiHidden());
				if (def.UnhideWhenUsed) style.Append(new W.UnhideWhenUsed());
				if (styleFlags ? def.QFormat : def.Kind == 'p') style.Append(new W.PrimaryStyle());
				if (def.Locked) style.Append(new W.Locked());
				switch (def.Kind) {
					case 'p': {
						var pPr = new W.StyleParagraphProperties();
						var basisP = basedOn?.P ?? defP;
						ParaDiff(pPr, def.P, basisP, null, forceIndent: false);
						var heading = Regex.Match(def.Name, @"^heading ([1-9])$", RegexOptions.IgnoreCase);
						if (heading.Success && def.P.Outline < 0 && !pPr.Elements<W.OutlineLevel>().Any()) pPr.Append(new W.OutlineLevel { Val = int.Parse(heading.Groups[1].Value) - 1 });
						if (pPr.HasChildren) style.Append(pPr);
						var rPr = RunDiff(def.C, basedOn?.C ?? defC);
						if (rPr.Count > 0) style.Append(new W.StyleRunProperties(rPr));
						break;
					}
					case 'c': {
						var basis = basedOn != null ? CharStyleFmt(defC, basedOn) : defC;
						var rPr = RunDiff(CharStyleFmt(defC, def), basis);
						if (rPr.Count > 0) style.Append(new W.StyleRunProperties(rPr));
						break;
					}
					default:
						TableStyleParts(style, def);
						break;
				}
				root.Append(style);
			}
			// (the notes' reference and text styles Word expects, when there are notes)
			if (footnotes != null || endnotes != null) {
				foreach (var (id, name) in new[] { ("FootnoteReference", "footnote reference"), ("EndnoteReference", "endnote reference") }) {
					if (root.Elements<W.Style>().Any(s => s.StyleId == id)) continue;
					root.Append(new W.Style(new W.StyleName { Val = name }, new W.UIPriority { Val = 99 }, new W.UnhideWhenUsed(),
						new W.StyleRunProperties(new W.VerticalTextAlignment { Val = W.VerticalPositionValues.Superscript })) { Type = W.StyleValues.Character, StyleId = id });
				}
			}
			// (the default character, table and list styles every Word document has: Word adds what is missing, and the
			// document then counts as changed)
			root.Append(new W.Style(new W.StyleName { Val = "Default Paragraph Font" }, new W.UIPriority { Val = 1 }, new W.SemiHidden(), new W.UnhideWhenUsed())
				{ Type = W.StyleValues.Character, StyleId = "DefaultParagraphFont", Default = true });
			bool Has(string id) => root.Elements<W.Style>().Any(s => s.StyleId == id);
			root.Append(new W.Style(new W.StyleName { Val = "Normal Table" }, new W.UIPriority { Val = 99 }, new W.SemiHidden(), new W.UnhideWhenUsed(),
				new W.StyleTableProperties(new W.TableIndentation { Width = 0, Type = W.TableWidthUnitValues.Dxa },
					new W.TableCellMarginDefault(new W.TopMargin { Width = "0", Type = W.TableWidthUnitValues.Dxa }, new W.TableCellLeftMargin { Width = 108, Type = W.TableWidthValues.Dxa },
						new W.BottomMargin { Width = "0", Type = W.TableWidthUnitValues.Dxa }, new W.TableCellRightMargin { Width = 108, Type = W.TableWidthValues.Dxa })))
				{ Type = W.StyleValues.Table, StyleId = "TableNormal", Default = true });
			root.Append(new W.Style(new W.StyleName { Val = "No List" }, new W.UIPriority { Val = 99 }, new W.SemiHidden(), new W.UnhideWhenUsed())
				{ Type = W.StyleValues.Numbering, StyleId = "NoList", Default = true });
			if (!Has("Hyperlink"))
				root.Append(new W.Style(new W.StyleName { Val = "Hyperlink" }, new W.UIPriority { Val = 99 }, new W.UnhideWhenUsed(),
					new W.StyleRunProperties(new W.Color { Val = "0563C1" }, new W.Underline { Val = W.UnderlineValues.Single })) { Type = W.StyleValues.Character, StyleId = "Hyperlink" });
			part.Styles = root;
			part.Styles.Save();
		}

		void WriteNumbering() {
			if (nums.Count == 0) return;
			var part = main.AddNewPart<NumberingDefinitionsPart>();
			var numbering = new W.Numbering();
			foreach (var a in abstracts) numbering.Append(a);
			foreach (var n in nums) numbering.Append(n);
			part.Numbering = numbering;
			part.Numbering.Save();
		}

		void WriteSettings() {
			var part = main.AddNewPart<DocumentSettingsPart>();
			var settings = new W.Settings();
			settings.Append(new W.Zoom { Percent = "100" });
			if (trackRevisions) settings.Append(new W.TrackRevisions());
			settings.Append(new W.DefaultTabStop { Val = (short)Math.Clamp(defTab, 1, short.MaxValue) });
			if (facing) settings.Append(new W.EvenAndOddHeaders());
			settings.Append(new W.CharacterSpacingControl { Val = W.CharacterSpacingValues.DoNotCompress });
			if (wordCompatibility) {
				// As Word opens the RTF: the layout options the RTF's words give, in compatibility mode 11 (Word 2003) for an
				// RTF without \nouicompat, otherwise 12 (Word's RTF has no newer mode)
				const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
				string mode = docWords.Contains("nouicompat") ? "12" : "11";
				string options = string.Concat(CompatOptions.Where(o => docWords.Contains(o.Rtf) == o.On).Select(o => $"<w:{o.Element}/>"));
				settings.Append(new W.Compatibility($"<w:compat xmlns:w=\"{w}\">{options}<w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"{mode}\"/></w:compat>"));
			} else {
				settings.Append(new W.Compatibility(new W.CompatibilitySetting { Name = W.CompatSettingNameValues.CompatibilityMode, Uri = "http://schemas.microsoft.com/office/word", Val = "15" }));
			}
			part.Settings = settings;
			part.Settings.Save();
		}
	}
}
