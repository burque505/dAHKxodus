// View > Theme (settings.ini [View] Theme): the window's colors, as AhkWord's themes (rte_theme.cs), with its names and
// colors. The page (web\index.html, applyTheme) colors the ribbon, the panes and the desk from a theme's background and
// highlight; here the title bar takes them too, and the WebView2's own background, so that a dark theme doesn't flash
// white while a window opens. The document's paper stays white, with black text, as it prints, in every theme.
//
// The darker themes also darken the host's own dialogs (Settings, Compare, Mail Merge, Macros...), through WinForms'
// dark color mode. That holds for the whole process and is set once, before the first window, so it follows a change of
// theme from the next start of dAHKxodus (as in AhkWord).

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
#pragma warning disable WFO5001
        Application.SetColorMode(SystemColorMode.Dark);
#pragma warning restore WFO5001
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
