// View > Theme (settings.ini [View] Theme): the window's colors, as AhkWord's themes (rte_theme.cs), with its names and
// colors. The page (web\index.html, applyTheme) colors the ribbon, the panes and the desk from a theme's background and
// highlight; here the title bar takes them too, and the WebView2's own background, so that a dark theme doesn't flash
// white while a window opens. The document's paper stays white, with black text, as it prints, in every theme.
//
// The host's own dialogs (Settings, Compare, Mail Merge, Macros...) take the theme as each opens (Dress). Under them,
// for the scroll bars, check boxes and drop-down arrows, a darker theme turns on WinForms' dark color mode: that holds
// for the whole process and is set once, before the first window, so those parts follow from the next start.

using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

sealed record AppTheme(string Name, bool Dark, Color Background, Color Highlight)
{
    static Color Rgb(int rgb) => Color.FromArgb(rgb >> 16, (rgb >> 8) & 255, rgb & 255);
    static AppTheme Hue(string name, int background, int highlight) => new(name, true, Rgb(background), Rgb(highlight));

    // (AhkWord's colors: rte_theme.cs)
    public static readonly AppTheme[] All = {
        new("Light", false, Rgb(0xF0F0F0), Color.White),
        Hue("Dark", 0x303030, 0x505050),
        Hue("Teal", 0x0F5C5C, 0x1A7A7A),
        Hue("Navy", 0x1B3A6B, 0x2F5FA8),
        Hue("Forest", 0x1F5A33, 0x2F8A50),
        Hue("Plum", 0x4F2A6B, 0x7A45A0),
        Hue("Burgundy", 0x6B1F2E, 0xA03348),
        Hue("Bronze", 0x6B4A1A, 0xA07328),
    };

    public static AppTheme Named(string? name) =>
        All.FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase)) ?? All[0];

    /// The theme in the settings (Light when none, or one this version doesn't know).
    public static AppTheme Current => Named(Settings.Get("View", "Theme"));

    /// The theme's name in the user's language (View > Theme); settings.ini and the page use Name.
    public string Label => Lang.T("theme." + Name.ToLowerInvariant());

    static Color Shade(Color color, double by) => Color.FromArgb((int)(color.R * by), (int)(color.G * by), (int)(color.B * by));

    /// Around the page (the page's --dxr-desk, applyTheme's shade 0.5 of the background); Light: the ribbon's own desk.
    public Color Desk => Dark ? Shade(Background, 0.5) : Rgb(0xEEF2F6);

    /// The darker themes darken WinForms' dialogs: on the UI thread, before any control is made (AhkWord found that
    /// later it could hang the start: a control's system-events window must not exist yet).
    public void SetColorMode() {
        if (!Dark) return;
        DarkMode = true;
#pragma warning disable WFO5001
        Application.SetColorMode(SystemColorMode.Dark);
#pragma warning restore WFO5001
    }

    /// The process started in a darker theme: WinForms' dark color mode is on (for good).
    public static bool DarkMode { get; private set; }

    static Color Tint(Color color, double by) =>
        Color.FromArgb(color.R + (int)((255 - color.R) * by), color.G + (int)((255 - color.G) * by), color.B + (int)((255 - color.B) * by));

    // The dialogs' colors, as the ribbon's (web\index.html, themeCss): the background, the input boxes a shade darker,
    // light text, a lighter rule for the edges, the highlight under the pointer.
    Color Field => Shade(Background, 0.65);
    Color Ink => Rgb(0xF1F5F9);
    Color Muted => Rgb(0xCBD5E1);
    Color Edge => Tint(Background, 0.28);

    /// A host dialog in the current theme, when it loads (so a change of theme shows in the next dialog opened). Its
    /// background and text are the form's, which its labels, panels and check boxes take from it; input boxes, lists,
    /// grids and buttons are colored each. A gray hint stays a hint, in the theme's muted color.
    /// Light: Windows' own look, unless the process started in a darker theme (its dark mode can't be undone): then
    /// a light look of the same kind.
    public static void Dress(Form form) => form.Load += (s, e) => Current.Paint(form);

    void Paint(Form form) {
        if (!Dark && !DarkMode) return;
        var (back, field, ink, muted, edge, hover) = Dark
            ? (Background, Field, Ink, Muted, Edge, Highlight)
            : (Rgb(0xF3F3F3), Color.White, Color.Black, Rgb(0x6B7280), Rgb(0xC8C8C8), Rgb(0xE5F1FB));
        var gray = SystemColors.GrayText;
        form.BackColor = back;
        form.ForeColor = ink;
        PaintTitleBar(form.Handle);
        // (a control added later, a row of a list the dialog rebuilds, is dressed as it comes)
        void Walk(Control parent) {
            parent.ControlAdded += (s, e) => { if (e.Control is { } added) { One(added); Walk(added); } };
            foreach (Control c in parent.Controls) { One(c); Walk(c); }
        }
        void One(Control c) {
            if (c.ForeColor == gray) c.ForeColor = muted;
            switch (c) {
                case Button b:
                    b.FlatStyle = FlatStyle.Flat;
                    b.BackColor = back;
                    b.ForeColor = ink;
                    b.FlatAppearance.BorderColor = form.AcceptButton == b ? hover : edge;
                    b.FlatAppearance.MouseOverBackColor = Dark ? Shade(hover, 0.85) : hover;
                    b.FlatAppearance.MouseDownBackColor = Dark ? hover : Shade(hover, 0.9);
                    break;
                case ComboBox box:
                    box.FlatStyle = FlatStyle.Flat;    // (a drop-down list honors BackColor only flat)
                    box.BackColor = field; box.ForeColor = ink;
                    break;
                case TextBoxBase or ListBox or ListView or TreeView or NumericUpDown:
                    c.BackColor = field; c.ForeColor = ink;
                    break;
                case DataGridView grid:
                    grid.EnableHeadersVisualStyles = false;
                    grid.BackgroundColor = field;
                    grid.GridColor = edge;
                    grid.DefaultCellStyle.BackColor = field;
                    grid.DefaultCellStyle.ForeColor = ink;
                    grid.DefaultCellStyle.SelectionBackColor = Dark ? hover : Rgb(0xCCE4F7);
                    grid.DefaultCellStyle.SelectionForeColor = ink;
                    grid.ColumnHeadersDefaultCellStyle.BackColor = back;
                    grid.ColumnHeadersDefaultCellStyle.ForeColor = ink;
                    grid.RowHeadersDefaultCellStyle.BackColor = back;
                    grid.RowHeadersDefaultCellStyle.ForeColor = ink;
                    break;
                case LinkLabel link:
                    link.LinkColor = link.ActiveLinkColor = link.VisitedLinkColor = Dark ? Rgb(0x8AB4F8) : Rgb(0x0066CC);
                    break;
            }
        }
        Walk(form);
    }

    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);
    const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20, DWMWA_CAPTION_COLOR = 35, DWMWA_TEXT_COLOR = 36;    // (35, 36: Windows 11)
    const int DWMWA_COLOR_DEFAULT = unchecked((int)0xFFFFFFFF);

    /// The title bar in the theme's background with white text and light buttons; Light: Windows' own.
    public void PaintTitleBar(IntPtr window) {
        int dark = Dark ? 1 : 0;
        int caption = Dark ? ColorTranslator.ToWin32(Background) : DWMWA_COLOR_DEFAULT;
        int text = Dark ? ColorTranslator.ToWin32(Color.White) : DWMWA_COLOR_DEFAULT;
        DwmSetWindowAttribute(window, DWMWA_USE_IMMERSIVE_DARK_MODE, ref dark, sizeof(int));
        DwmSetWindowAttribute(window, DWMWA_CAPTION_COLOR, ref caption, sizeof(int));
        DwmSetWindowAttribute(window, DWMWA_TEXT_COLOR, ref text, sizeof(int));
    }
}
