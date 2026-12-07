# Pictures and text boxes

## Pictures

**Insert > Picture** puts a picture from a file at the caret, in line with the text: PNG, JPEG, GIF, BMP, TIFF or WebP. Pictures are stored in the document where Word stores them.

Click a picture to select it; the **Picture Format** tab appears:

- **Wrap Text:** in line with text, square, tight, through, top and bottom, behind text or in front of text;
- **Size:** height and width, the aspect ratio locked or not; **Reset size** gives it its own size again;
- **Position…** and **Size and Position…:** Word's Layout dialog, with the position relative to the column, margin, page, character or line, and the distance from the text;
- **Alt Text…:** a description for screen readers;
- **Change Picture…** and **Delete Picture.**

In page view, a floating picture can be dragged to a new place, and its handles size it.

## Text boxes

**Insert > Text Box** puts a text box at the caret; it floats, with square wrap, and the caret goes into it. Type in it as anywhere else: Enter and Backspace work inside it.

- **Esc** in a text box selects the box itself; **Delete** then removes it.
- In page view, its border drags it, and its handles size it.

The **Shape Format** tab, with a box selected or the caret in it: fill, outline color and weight, wrap, the inner margins, the text's alignment, the size, and resizing the box to fit its text.

Scripts insert and format text boxes with `Doc.TextBox` and `Doc.TextBoxFormat` (see the [API reference](../automation/api.md#text-boxes)).
