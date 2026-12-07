# Windows and themes

## Several windows

Each document has a window of its own, as in Word.

- **New** (Ctrl+N) and **Open** (Ctrl+O, Recent, a file dropped on the window) open a new window, unless the window holds only a new document nobody has typed in yet: then it takes the document.
- A document that is open already comes to the front instead of opening twice.
- A .docx double-clicked while dAHKxodus is running opens in a new window of the same dAHKxodus.

All windows share one program: closing one closes only it, and dAHKxodus ends with the last. **File > Close Document** (Ctrl+W) closes the document and keeps the window, with a new blank one.

The **Arrange windows** macro (Macros tab) puts the open windows side by side on the screen of the active one (up to three in columns, more in a grid), each in page view with its page fitted to the width. Give it a hotkey or a ribbon button to have it at hand.

dAHKxodus remembers the window's place and size, and starts there next time.

## Themes

**View > Theme** colors the window: **Light** (the default), **Dark**, **Teal**, **Navy**, **Forest**, **Plum**, **Burgundy** or **Bronze**.

![dAHKxodus in the Navy theme: the ribbon, title bar and desk navy, the page white with black text](../assets/theme-navy.png)

- The ribbon, the panes, the menus, the comment cards, the title bar and the desk around the page change at once, in every open window.
- dAHKxodus's own dialogs (Settings, Compare, Mail Merge, the Macros tab's dialogs, templates, snippets) take the theme as each one opens. Their scroll bars and check boxes go dark from the next start in a darker theme, and stay dark until a restart after switching back to Light.
- **The page stays white with black text in every theme**, as it prints. So do the ruler's strip, the header and footer areas, the previews in the dialogs, and the tracked-change balloons of page view. Windows' own message boxes and Open and Save dialogs follow Windows, not the theme.

The theme is kept in settings.ini (`[View] Theme`). The command palette (Alt+Q) lists the themes as "Theme: Navy" and so on. Scripts: `Doc.Theme` is the theme's name, `Doc.SetTheme("Navy")` changes it.

## Language

**File > Settings > Language**: English or Spanish, or **Automatic** (Windows's display language), for the ribbon and dAHKxodus's own dialogs and messages. See [Settings and folders](../reference/settings.md).
