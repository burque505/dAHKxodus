// Text widths for the engine (Docxodus's MetricsGetter.TextWidthProvider), from the fonts Windows has. The engine
// measures text to place tab stops, list numbers and line ends; without SkiaSharp (14 MB, not shipped) it estimated
// 0.6 em a character, and a line whose text ended near a stop had its tab land a stop late (4b-103.doc's
// "No. ____" wrapped). GDI measures at 2048 pixels an em, where hinting rounds nothing that matters, then scales to
// the run's size: the unrounded advances Word sets text with.
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;

static class TextMetrics {
    const int Em = 2048;
    static readonly object gate = new();
    static IntPtr dc;
    static readonly Dictionary<(string, bool, bool), IntPtr> fonts = new();

    /// Hands the engine this measurement (once, before the first document opens).
    public static void Install() {
        Docxodus.MetricsGetter.TextWidthProvider = WidthPixels;
        // (the fonts it measures: any other font is estimated, as one that isn't installed must be)
        Docxodus.MetricsGetter.FontFamiliesProvider = Families;
    }

    /// The font families Windows has installed.
    static IEnumerable<string> Families() {
        using var installed = new System.Drawing.Text.InstalledFontCollection();
        return installed.Families.Select(f => f.Name).ToList();
    }

    /// The width of <paramref name="text"/> in <paramref name="font"/> at half-point size <paramref name="sz"/>, in
    /// 96-DPI pixels (the engine's unit); 0 when it can't be measured (the engine then estimates).
    public static int WidthPixels(string font, bool bold, bool italic, decimal sz, string text) {
        if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(font) || sz <= 0) return 0;
        lock (gate) {
            if (dc == IntPtr.Zero) {
                dc = CreateCompatibleDC(IntPtr.Zero);
                if (dc == IntPtr.Zero) return 0;
            }
            if (!fonts.TryGetValue((font, bold, italic), out var handle)) {
                // (a face name is at most 31 characters; DEFAULT_CHARSET, OUT_TT_PRECIS, PROOF_QUALITY)
                handle = CreateFontW(-Em, 0, 0, 0, bold ? 700 : 400, italic ? 1u : 0u, 0, 0, 1, 4, 0, 2, 0,
                    font.Length > 31 ? font[..31] : font);
                fonts[(font, bold, italic)] = handle;
            }
            if (handle == IntPtr.Zero) return 0;
            var old = SelectObject(dc, handle);
            try {
                if (!GetTextExtentPoint32W(dc, text, text.Length, out var size)) return 0;
                var px = (float)sz / 2f * 96f / 72f;
                return (int)(size.cx * px / Em);
            } finally { SelectObject(dc, old); }
        }
    }

    [StructLayout(LayoutKind.Sequential)] struct SIZE { public int cx, cy; }
    [DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr hdc);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr CreateFontW(int height, int width, int escapement, int orientation, int weight, uint italic,
        uint underline, uint strikeOut, uint charSet, uint outPrecision, uint clipPrecision, uint quality,
        uint pitchAndFamily, string faceName);
    [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
    static extern bool GetTextExtentPoint32W(IntPtr hdc, string text, int length, out SIZE size);
}
